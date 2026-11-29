// SVG construction helpers. Every attribute value goes through `setAttribute` and every text
// through `textContent`: no markup is ever parsed from a string (AGENTS.md "Security").

export const SVG_NS = 'http://www.w3.org/2000/svg';

/** Attribute values: numbers are rounded to keep the DOM compact and deterministic. */
export type AttrValue = string | number | undefined | null | false;

const round = (v: number): string => {
  if (!Number.isFinite(v)) return '0';
  const r = Math.round(v * 100) / 100;
  return Object.is(r, -0) ? '0' : String(r);
};

/** Format a number for an SVG attribute. */
export function num(v: number): string {
  return round(v);
}

/**
 * The largest coordinate magnitude, in user units, that a GPU rasterizer places correctly in
 * some SVG forms: 2^24. Measured with Chromium's GPU rasterizer at 2× scale, past it:
 *
 * - a `rect` or an `image` paints only up to 2^24, or moves back to 2^24, when its box reaches
 *   past it (a black slide background 18,288,000 EMU wide left its right 8 % unpainted);
 * - a `circle` or an `ellipse` moves its center back to 2^24;
 * - a `translate()` offset past it moves the content back to 2^24.
 *
 * A `path`, a `line`, or a `polygon` with the same coordinates, and a `matrix()` with the same
 * offset, paint in place. Two `translate()` steps that each stay within it, in one list or in
 * nested groups, paint in place too: the rule is per number. A software rasterizer, such as a
 * print to PDF, shows none of these faults. Slide sizes reach
 * 51,206,400 EMU (ECMA-376 Part 1, 19.2.1.39 `sldSz`, `CT_SlideSize`; 19.7.17
 * `ST_SlideSizeCoordinate`). Shape offsets and extents reach further (20.1.7.4 `off`,
 * `CT_Point2D`, 20.1.10.16 `ST_Coordinate`; 20.1.7.3 `ext`, `CT_PositiveSize2D`, 20.1.10.42
 * `ST_PositiveCoordinate`). So `svg` writes these forms another way past the limit
 * (`rangeSafeShape`, `rangeSafeTransform`).
 * @internal
 */
export const RASTER_RANGE = 2 ** 24;

/** EMU per point: an `image` past `RASTER_RANGE` is drawn in points, as text is. */
const EMU_PER_POINT = 12700;

/** An attribute as a number: 0 when absent, NaN when it is not a plain number (`10%`). */
const attrNumber = (v: AttrValue): number =>
  typeof v === 'number' ? v : v == null || v === false ? 0 : v.trim() === '' ? 0 : Number(v);

/** The geometry attributes that `rangeSafeShape` reads. */
const GEOMETRY = ['x', 'y', 'width', 'height', 'rx', 'ry', 'cx', 'cy', 'r'] as const;

/** A 2-D affine matrix `[a, b, c, d, e, f]`, as SVG's `matrix()`. */
type Affine = [number, number, number, number, number, number];

const multiply = (m: Affine, n: Affine): Affine => [
  m[0] * n[0] + m[2] * n[1],
  m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3],
  m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4],
  m[1] * n[4] + m[3] * n[5] + m[5],
];

/** The product of an SVG transform list, or null when the list does not parse. */
function transformMatrix(list: string): Affine | null {
  const fn = /\s*(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)\s*,?/gy;
  let m: Affine = [1, 0, 0, 1, 0, 0];
  let at = 0;
  for (let hit = fn.exec(list); hit; hit = fn.exec(list)) {
    at = fn.lastIndex;
    const v = hit[2]!
      .trim()
      .split(/[\s,]+/)
      .filter(Boolean)
      .map(Number);
    if (v.some((n) => !Number.isFinite(n))) return null;
    const rad = ((v[0] ?? 0) * Math.PI) / 180;
    const [p = 0, q = 0, r = 0] = v;
    let t: Affine;
    switch (hit[1]) {
      case 'matrix':
        if (v.length !== 6) return null;
        t = v as Affine;
        break;
      case 'translate':
        t = [1, 0, 0, 1, p, v.length > 1 ? q : 0];
        break;
      case 'scale':
        t = [p, 0, 0, v.length > 1 ? q : p, 0, 0];
        break;
      case 'rotate': {
        const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
        // About (cx, cy): translate(cx cy) rotate(a) translate(-cx -cy).
        t = [cos, sin, -sin, cos, q - cos * q + sin * r, r - sin * q - cos * r];
        break;
      }
      case 'skewX':
        t = [1, 0, Math.tan(rad), 1, 0, 0];
        break;
      default:
        t = [1, Math.tan(rad), 0, 1, 0, 0];
    }
    m = multiply(m, t);
  }
  return at === list.length && at > 0 ? m : null;
}

/** A matrix coefficient to 10 significant digits: `scale(1/12700)` keeps its precision. */
const coefficient10 = (v: number): string => {
  const r = Number(v.toPrecision(10));
  return Object.is(r, -0) ? '0' : String(r);
};

/**
 * A transform list that places content as written past `RASTER_RANGE`: a list with a
 * `translate()` or a `rotate()` about a point, and a number past the limit, becomes one
 * `matrix()`. Any other list is returned as is. @internal
 */
export function rangeSafeTransform(list: string): string {
  if (!/translate|rotate/.test(list)) return list;
  const numbers = list.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? [];
  if (!numbers.some((n) => Math.abs(Number(n)) > RASTER_RANGE)) return list;
  const m = transformMatrix(list);
  return m ? `matrix(${m.map(coefficient10).join(' ')})` : list;
}

/**
 * The outline of a `rect` as path data, clockwise from the top-left corner as SVG draws a
 * rectangle, so dashes start in the same place. Corner radii follow the SVG rules: a missing
 * radius takes the other one, and each is at most half the side.
 */
function rectData(x: number, y: number, w: number, h: number, rxv: AttrValue, ryv: AttrValue) {
  const given = (v: AttrValue): number | null =>
    v == null || v === false || v === 'auto' ? null : Math.max(0, attrNumber(v));
  const rx = Math.min(given(rxv) ?? given(ryv) ?? 0, w / 2);
  const ry = Math.min(given(ryv) ?? given(rxv) ?? 0, h / 2);
  const r = round;
  if (rx <= 0 || ry <= 0) return `M${r(x)} ${r(y)}H${r(x + w)}V${r(y + h)}H${r(x)}Z`;
  const arc = (ex: number, ey: number): string => `A${r(rx)} ${r(ry)} 0 0 1 ${r(ex)} ${r(ey)}`;
  return (
    `M${r(x + rx)} ${r(y)}H${r(x + w - rx)}${arc(x + w, y + ry)}` +
    `V${r(y + h - ry)}${arc(x + w - rx, y + h)}H${r(x + rx)}${arc(x, y + h - ry)}` +
    `V${r(y + ry)}${arc(x + rx, y)}Z`
  );
}

/** The elements that `rangeSafeShape` rewrites. */
const SHAPES = new Set(['rect', 'image', 'circle', 'ellipse']);

/**
 * A `rect`, an `image`, a `circle`, or an `ellipse` that reaches past `RASTER_RANGE`, in a form
 * that paints in place, or null for one within it or one that SVG does not draw (no area). A
 * `circle` or an `ellipse` counts as past the range when any point of it is, which covers the
 * measured fault (a center past it) and more: a path paints in place either way. A
 * `rect`, a `circle`, and an `ellipse` become a `path` in the same user space, so a
 * `userSpaceOnUse` fill or stroke still lines up, and dashes start where SVG starts them. An
 * `image` is drawn in points and placed by a `matrix()`; its transform, clip path, mask, filter,
 * and opacity move to a group around it, in the user space that they were written for.
 */
function rangeSafeShape(
  doc: Document,
  tag: string,
  attrs: Record<string, AttrValue>
): SVGElement | null {
  // A size in another unit (`10%`) is the browser's to resolve: keep the element. A radius of
  // `auto` takes the other radius, as below.
  const unresolved = (k: (typeof GEOMETRY)[number]): boolean =>
    attrs[k] != null && attrs[k] !== 'auto' && !Number.isFinite(attrNumber(attrs[k]));
  if (GEOMETRY.some(unresolved)) return null;
  if (tag === 'circle' || tag === 'ellipse') {
    const cx = attrNumber(attrs.cx);
    const cy = attrNumber(attrs.cy);
    const radius = (v: AttrValue): number | null =>
      v == null || v === false || v === 'auto' ? null : attrNumber(v);
    const rx = tag === 'circle' ? attrNumber(attrs.r) : (radius(attrs.rx) ?? radius(attrs.ry) ?? 0);
    const ry = tag === 'circle' ? rx : (radius(attrs.ry) ?? radius(attrs.rx) ?? 0);
    if (!(rx > 0 && ry > 0)) return null;
    if (Math.max(Math.abs(cx) + rx, Math.abs(cy) + ry) <= RASTER_RANGE) return null;
    const { cx: _cx, cy: _cy, r: _r, rx: _rx, ry: _ry, ...rest } = attrs;
    const r = round;
    // Two half arcs from the right end, clockwise, as SVG draws an ellipse.
    const arc = (ex: number): string => `A${r(rx)} ${r(ry)} 0 1 1 ${r(ex)} ${r(cy)}`;
    return svg(doc, 'path', {
      ...rest,
      d: `M${r(cx + rx)} ${r(cy)}${arc(cx - rx)}${arc(cx + rx)}Z`,
    });
  }
  const x0 = attrNumber(attrs.x);
  const y0 = attrNumber(attrs.y);
  const w = attrNumber(attrs.width);
  const h = attrNumber(attrs.height);
  // SVG draws no `rect` or `image` without area; neither may its replacement.
  if (!(w > 0 && h > 0)) return null;
  if (
    Math.max(Math.abs(x0), Math.abs(y0), Math.abs(x0 + w), Math.abs(y0 + h), w, h) <= RASTER_RANGE
  )
    return null;
  const { x: _x, y: _y, width: _w, height: _h, ...rest } = attrs;
  if (tag === 'rect') {
    const { rx, ry, ...plain } = rest;
    return svg(doc, 'path', { ...plain, d: rectData(x0, y0, w, h, rx, ry) });
  }
  const { transform, 'clip-path': clipPath, mask, filter, opacity, ...own } = rest;
  const image = svg(doc, 'image', {
    ...own,
    transform: `matrix(${EMU_PER_POINT} 0 0 ${EMU_PER_POINT} ${round(x0)} ${round(y0)})`,
    // To 10 significant digits: a size rounded to 0.01 pt could lose a small picture.
    width: coefficient10(w / EMU_PER_POINT),
    height: coefficient10(h / EMU_PER_POINT),
  });
  const outer = { transform, 'clip-path': clipPath, mask, filter, opacity };
  return Object.values(outer).some((v) => v != null && v !== false)
    ? svg(doc, 'g', outer, [image])
    : image;
}

/** The transform attributes that `svg` writes with `rangeSafeTransform`. */
const TRANSFORMS = new Set(['transform', 'patternTransform', 'gradientTransform']);

/**
 * Apply the `RASTER_RANGE` rules of `svg` to elements built in another way (the editor's
 * overlay and its mark layers): each element in `parts` and their descendants that reaches past
 * the limit is replaced in place (`rangeSafeShape`), and each transform is made range safe.
 * Returns a new array of the parts, with each replaced top-level part in its place. @internal
 */
export function keepInRasterRange(parts: readonly Element[]): Element[] {
  const fit = (el: Element): Element => {
    for (const name of TRANSFORMS) {
      const value = el.getAttribute(name);
      if (value !== null) {
        const safe = rangeSafeTransform(value);
        if (safe !== value) el.setAttribute(name, safe);
      }
    }
    const tag = el.localName;
    if (!SHAPES.has(tag) || el.firstElementChild) return el;
    const attrs: Record<string, AttrValue> = {};
    for (const a of Array.from(el.attributes)) attrs[a.name] = a.value;
    const large = rangeSafeShape(el.ownerDocument, tag, attrs);
    if (!large) return el;
    el.parentNode?.replaceChild(large, el);
    return large;
  };
  return parts.map((part) => {
    for (const el of Array.from(part.querySelectorAll('*'))) fit(el);
    return fit(part);
  });
}

/** Create an SVG element with attributes. */
export function svg(
  doc: Document,
  tag: string,
  attrs: Record<string, AttrValue> = {},
  children: readonly (Element | null | undefined)[] = []
): SVGElement {
  if (SHAPES.has(tag) && children.length === 0) {
    const large = rangeSafeShape(doc, tag, attrs);
    if (large) return large;
  }
  const el = doc.createElementNS(SVG_NS, tag) as SVGElement;
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === null || v === false) continue;
    const value = typeof v === 'number' ? round(v) : v;
    el.setAttribute(k, TRANSFORMS.has(k) ? rangeSafeTransform(value) : value);
  }
  for (const c of children) if (c) el.appendChild(c);
  return el;
}

/** A `<defs>` registry that hands out unique ids within one painted slide. */
export class Defs {
  readonly element: SVGElement;
  #next = 0;
  #captured: SVGElement[] | null = null;
  constructor(
    readonly doc: Document,
    readonly prefix: string
  ) {
    this.element = svg(doc, 'defs');
  }

  /** A fresh id. */
  id(kind: string): string {
    this.#next += 1;
    return `${this.prefix}-${kind}${this.#next}`;
  }

  /** The definition a `url(#id)` paint refers to, if this registry holds it. */
  find(url: string): SVGElement | undefined {
    const id = /^url\(#(.+)\)$/.exec(url)?.[1];
    for (const c of this.element.children) if (c.getAttribute('id') === id) return c as SVGElement;
    return undefined;
  }

  /** Add a definition and return `url(#id)`. */
  add(el: SVGElement): string {
    this.element.appendChild(el);
    this.#captured?.push(el);
    return `url(#${el.getAttribute('id')})`;
  }

  /** Run `paint`, and return what it painted with the definitions it added. */
  capture<T>(paint: () => T): { readonly value: T; readonly defs: readonly SVGElement[] } {
    const outer = this.#captured;
    const defs: SVGElement[] = [];
    this.#captured = defs;
    try {
      return { value: paint(), defs };
    } finally {
      this.#captured = outer;
      outer?.push(...defs);
    }
  }
}

/** A linear coefficient of a matrix, to 1e-6: it scales coordinates of up to 10^8 EMU. */
const coefficient = (v: number): string => {
  if (!Number.isFinite(v)) return '0';
  const r = Math.round(v * 1e6) / 1e6;
  return Object.is(r, -0) ? '0' : String(r);
};

/**
 * Format a matrix for `transform`: the linear part to 1e-6, the offset to 0.01. A coefficient
 * rounded to 0.01 would move a point at 10^7 EMU by up to 50,000 EMU.
 * @internal
 */
export function matrixAttr(m: readonly number[]): string {
  return `matrix(${matrixParts(m).join(' ')})`;
}

/** The entries of a matrix as `matrixAttr` writes them. */
export function matrixParts(m: readonly number[]): string[] {
  return m.map((v, i) => (i < 4 ? coefficient(v) : round(v)));
}
