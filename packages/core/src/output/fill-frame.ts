// The frame of a fill that does not turn with its shape (`rotWithShape="0"`). ECMA-376 Part 1,
// 20.1.8.33 gradFill (CT_GradientFillProperties): `rotWithShape` "specifies if a fill rotates
// along with a shape when the shape is rotated". 19.3.1.4 blipFill (CT_BlipFillProperties, also
// the type of 20.1.8.14 blipFill): "when the shape ... is transformed with a rotation then the
// fill is transformed with the same rotation". A fill that does not turn draws square to the slide,
// over the bounding box of the shape's geometry on the slide. It does not mirror with a flip either
// (`a:xfrm/@flipH`, `@flipV`), the shape's own or a group's: reference PDFs show the fill of a
// flipped shape unmirrored (`fixtures/fill-rotation.pdf`, slides 1 and 8). The SVG paint and the
// PDF export draw the fill in this frame and map it into the box with `toBox`; both read this
// copy.

import type { ResolvedFill } from '../cascade/index.ts';
import { apply, invert, multiply, type GeometryPath, type Matrix } from '../layout/index.ts';

/**
 * A fill's own frame: a `w` × `h` box at its origin that `toBox` maps into the shape's local box.
 * @internal
 */
export interface FillFrame {
  /** The frame's width, EMU: the width of the geometry's bounds on the slide. */
  readonly w: number;
  /** The frame's height, EMU: the height of the geometry's bounds on the slide. */
  readonly h: number;
  /** Fill frame → the shape's local box. */
  readonly toBox: Matrix;
}

/** Below this, a matrix entry counts as zero: the box is not turned. */
const EPS = 1e-9;

/** Whether a fill can keep square to the slide: a gradient or a picture with `rotWithShape="0"`. */
export function keepsUnturned(fill: ResolvedFill | undefined): boolean {
  return (
    !!fill &&
    (fill.type === 'linear' || fill.type === 'path' || fill.type === 'picture') &&
    !fill.rotWithShape
  );
}

/**
 * Where a shape's box is: `matrix` maps the box to the slide, with every turn and flip of the
 * shape and its groups; `paths` is the box's geometry, whose bounds on the slide the frame takes.
 * @internal
 */
export interface FillBox {
  /** Box → slide (EMU). */
  readonly matrix: Matrix;
  /** The geometry in the box. Without paths, the frame takes the bounds of the box itself. */
  readonly paths?: readonly GeometryPath[];
}

/** The extremes of a 1-D Bezier with control values `p` (2, 3, or 4 of them) on 0 < t < 1. */
function bezierExtremes(p: readonly number[]): number[] {
  const out: number[] = [];
  const inside = (t: number): boolean => t > 0 && t < 1;
  if (p.length === 3) {
    // Quadratic: B'(t) = 0 at t = (p0 − p1) / (p0 − 2 p1 + p2).
    const den = p[0]! - 2 * p[1]! + p[2]!;
    if (Math.abs(den) > 1e-12) {
      const t = (p[0]! - p[1]!) / den;
      if (inside(t)) out.push((1 - t) ** 2 * p[0]! + 2 * t * (1 - t) * p[1]! + t * t * p[2]!);
    }
  } else if (p.length === 4) {
    // Cubic: B'(t) / 3 = a t² + b t + c.
    const [p0, p1, p2, p3] = p as [number, number, number, number];
    const a = -p0 + 3 * p1 - 3 * p2 + p3;
    const b = 2 * (p0 - 2 * p1 + p2);
    const c = p1 - p0;
    const roots: number[] = [];
    if (Math.abs(a) < 1e-12) {
      if (Math.abs(b) > 1e-12) roots.push(-c / b);
    } else {
      const disc = b * b - 4 * a * c;
      if (disc >= 0) {
        // The stable form: no cancellation when `a` is small against `b`.
        const q = -(b + Math.sign(b || 1) * Math.sqrt(disc)) / 2;
        roots.push(q / a);
        if (q !== 0) roots.push(c / q);
      }
    }
    for (const t of roots.filter(inside)) {
      const u = 1 - t;
      out.push(u ** 3 * p0 + 3 * u * u * t * p1 + 3 * u * t * t * p2 + t ** 3 * p3);
    }
  }
  return out;
}

/**
 * The bounds on the slide of `paths` under `m`: the end points and the extremes of each curve (an
 * affine map keeps a Bezier a Bezier). Accumulate the bounds of each a:path (CT_Path2D,
 * ECMA-376 Part 1, 20.1.9.15) as it is read. Undefined when the paths have no point.
 */
function slideBounds(
  paths: readonly GeometryPath[],
  m: Matrix
): { x0: number; y0: number; x1: number; y1: number } | undefined {
  let x0 = Infinity;
  let y0 = Infinity;
  let x1 = -Infinity;
  let y1 = -Infinity;
  for (const path of paths) {
    let at = { x: 0, y: 0 };
    let start = at;
    for (const cmd of path.commands) {
      if (cmd.op === 'Z') {
        at = start;
        continue;
      }
      const end = apply(m, cmd.x, cmd.y);
      if (cmd.op === 'C' || cmd.op === 'Q') {
        const ctrl =
          cmd.op === 'C'
            ? [apply(m, cmd.x1, cmd.y1), apply(m, cmd.x2, cmd.y2)]
            : [apply(m, cmd.x1, cmd.y1)];
        const pts = [at, ...ctrl, end];
        for (const x of bezierExtremes(pts.map((q) => q.x))) {
          x0 = Math.min(x0, x);
          x1 = Math.max(x1, x);
        }
        for (const y of bezierExtremes(pts.map((q) => q.y))) {
          y0 = Math.min(y0, y);
          y1 = Math.max(y1, y);
        }
      }
      x0 = Math.min(x0, end.x);
      x1 = Math.max(x1, end.x);
      y0 = Math.min(y0, end.y);
      y1 = Math.max(y1, end.y);
      at = end;
      if (cmd.op === 'M') start = end;
    }
  }
  return x0 === Infinity ? undefined : { x0, y0, x1, y1 };
}

/**
 * The frame that a fill with `rotWithShape="0"` draws in, for a `w` × `h` box at `box`. Every
 * turn and flip counts, the shape's own and its groups' (the box matrix holds them all). The frame
 * is the bounding box on the slide of the box's filled geometry (of the box itself without one),
 * square to the slide and not mirrored, as reference PDFs show (`fixtures/fill-rotation.pdf`: the
 * focus of a path gradient on a turned triangle sits at the triangle's own corner). Undefined
 * when the fill turns with the shape, or when the box matrix neither turns nor flips the box (a
 * scale and a move keep the box's own frame).
 * @internal
 */
export function unturnedFillFrame(
  fill: ResolvedFill | undefined,
  box: FillBox,
  w: number,
  h: number
): FillFrame | undefined {
  if (!keepsUnturned(fill) || !(w > 0) || !(h > 0)) return undefined;
  const m = box.matrix;
  const [a, b, c, d] = m;
  if (Math.abs(b) < EPS && Math.abs(c) < EPS && a > 0 && d > 0) return undefined;
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < EPS) return undefined;
  const filled = box.paths?.filter((p) => p.fill !== 'none') ?? [];
  const rect: GeometryPath = {
    fill: 'norm',
    stroke: false,
    commands: [
      { op: 'M', x: 0, y: 0 },
      { op: 'L', x: w, y: 0 },
      { op: 'L', x: w, y: h },
      { op: 'L', x: 0, y: h },
      { op: 'Z' },
    ],
  } as GeometryPath;
  // Geometry with no area (a lone point, a line) falls back to the box.
  const own = slideBounds(filled, m);
  const bounds = own && own.x1 > own.x0 && own.y1 > own.y0 ? own : slideBounds([rect], m)!;
  const fw = bounds.x1 - bounds.x0;
  const fh = bounds.y1 - bounds.y0;
  if (!(fw > 0) || !(fh > 0)) return undefined;
  return { w: fw, h: fh, toBox: multiply(invert(m), [1, 0, 0, 1, bounds.x0, bounds.y0]) };
}
