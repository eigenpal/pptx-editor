import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { buildPptx, shape } from '../../../../../scripts/fixtures/builder.ts';
import { resolveSlide } from '../../cascade/index.ts';
import { createFixedMeasurer, layoutSlide } from '../../layout/index.ts';
import { readPptx } from '../../store/index.ts';
import type { PathCommand } from '../../layout/index.ts';
import {
  compoundBandLines,
  compoundBands,
  compoundPlan,
  insetCenterLine,
  MAX_OFFSET_BAND_POINTS,
} from '../compound-lines.ts';
import { paintSlide } from '../index.ts';
import {
  PATTERN_PIXEL,
  PRESET_PATTERNS,
  patternBitmap,
  patternDensity,
} from '../preset-patterns.ts';

const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

const PATTERN = (prst: string): string =>
  `<a:pattFill prst="${prst}"><a:fgClr><a:srgbClr val="2F5597"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>`;

/** The painted SVG of a one-slide deck with `shapes`. */
function paintShapes(shapes: string): Element {
  const r = readPptx(buildPptx({ slides: [{ shapes, layout: 'blank' }] }));
  if (!r.ok) throw new Error('open failed');
  const layout = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer());
  return paintSlide(doc, layout, { images: () => undefined, idPrefix: 't' });
}

/** The `<pattern>` element that paints the one pattern-filled shape of a slide. */
function patternOf(shapes: string): Element {
  return [...paintShapes(shapes).querySelectorAll('pattern')].find((p) => p.id.includes('patt'))!;
}

const parseMatrix = (t: string): number[] =>
  t
    .replace(/^matrix\(|\)$/g, '')
    .split(' ')
    .map(Number);

describe('preset patterns', () => {
  test('all 54 ST_PresetPatternVal names have a bitmap', () => {
    expect(PRESET_PATTERNS.length).toBe(54);
    for (const p of PRESET_PATTERNS) expect(patternBitmap(p)?.length).toBe(8);
    expect(patternBitmap('nope')).toBeUndefined();
    expect(patternBitmap('__proto__')).toBeUndefined();
    expect(patternBitmap('constructor')).toBeUndefined();
  });

  test('the bitmaps are the ones of the reference PDF', () => {
    // fixtures/follow-ups.pdf, slide 2: the percentage presets do not have their named density.
    expect(patternDensity('pct5')).toBe(2 / 64);
    expect(patternDensity('pct25')).toBe(16 / 64);
    expect(patternDensity('pct75')).toBe(56 / 64);
    expect(patternDensity('pct90')).toBe(62 / 64);
    expect(patternBitmap('dnDiag')![0]).toEqual([1, 0.5, 0, 0, 0, 0, 0, 0.5]);
    expect(patternBitmap('cross')).toEqual(patternBitmap('lgGrid'));
    expect(patternBitmap('horz')![0].every((v) => v === 1)).toBe(true);
    expect(
      patternBitmap('horz')!
        .slice(1)
        .flat()
        .every((v) => v === 0)
    ).toBe(true);
    expect(patternBitmap('narVert')!.map((row) => row.join(''))).toEqual(Array(8).fill('01010101'));
  });

  test('a pattern pixel is 1 pt, and tiles sit on the slide grid', () => {
    expect(PATTERN_PIXEL).toBe(12700);
    // A box at (36 pt, 216 pt): the pattern space is the slide's, so its origin is the slide's.
    const p = patternOf(
      shape({ id: 2, x: 457_200, y: 2_743_200, cx: 1_280_160, cy: 822_960, fill: PATTERN('cross') })
    );
    expect(Number(p.getAttribute('width'))).toBe(8 * 12700);
    expect(parseMatrix(p.getAttribute('patternTransform')!)).toEqual([
      1, 0, 0, 1, -457_200, -2_743_200,
    ]);
  });

  test('a rotated and flipped box fills in slide space, so its tiles stay square', () => {
    // fixtures/follow-ups.pdf, slide 3: turned and flipped shapes show unturned tiles.
    const root = paintShapes(
      shape({
        id: 2,
        x: 457_200,
        y: 2_743_200,
        cx: 1_280_160,
        cy: 822_960,
        rot: 1_800_000,
        flipH: true,
        fill: PATTERN('horz'),
      })
    );
    const pattern = [...root.querySelectorAll('pattern')].find((p) => p.id.includes('patt'))!;
    expect(pattern.getAttribute('patternTransform')).toBeNull();
    const filled = [...root.querySelectorAll('path')].find(
      (p) => p.getAttribute('fill') === `url(#${pattern.id})`
    )!;
    const wrap = filled.parentElement!;
    // The wrapper undoes the body's matrix: the two compose to the identity.
    const [a, b, c, d, e, f] = parseMatrix(wrap.parentElement!.getAttribute('transform')!);
    const [A, B, C, D, E, F] = parseMatrix(wrap.getAttribute('transform')!);
    const product = [
      a * A + c * B,
      b * A + d * B,
      a * C + c * D,
      b * C + d * D,
      a * E + c * F + e,
      b * E + d * F + f,
    ];
    product.forEach((v, i) => expect(v).toBeCloseTo([1, 0, 0, 1, 0, 0][i], 3));
    // The fill path is in slide space: its first point is a corner of the turned box.
    expect(filled.getAttribute('d')!.startsWith('M')).toBe(true);
  });

  test('darken and lighten path fills change both pattern colors', () => {
    // `cube` paints its top lighter and its side darker than its face.
    const root = paintShapes(
      shape({
        id: 2,
        x: 0,
        y: 0,
        cx: 914_400,
        cy: 914_400,
        prst: 'cube',
        fill: PATTERN('horz').replace('FFFFFF', '808080'),
      })
    );
    const backgrounds = [...root.querySelectorAll('pattern')]
      .filter((p) => p.id.includes('patt'))
      .map((p) => p.querySelector('rect')!.getAttribute('fill'));
    expect(new Set(backgrounds).size).toBe(3);
  });

  test('a half-tone pixel draws the foreground at half opacity', () => {
    const p = patternOf(
      shape({ id: 2, x: 0, y: 0, cx: 914_400, cy: 914_400, fill: PATTERN('dnDiag') })
    );
    const half = [...p.querySelectorAll('rect')].filter(
      (r) => r.getAttribute('fill-opacity') === '0.5'
    );
    expect(half.length).toBe(16);
  });
});

describe('compound line bands', () => {
  const w = 60;
  test('dbl: one band on each side', () => {
    const b = compoundBands('dbl', w)!;
    for (const side of [b.outer, b.inner]) {
      expect(side).toHaveLength(1);
      expect(side[0].a).toBeCloseTo(10);
      expect(side[0].b).toBeCloseTo(30);
    }
  });

  test('thickThin: the thick band outside, the thin band inside', () => {
    const b = compoundBands('thickThin', w)!;
    expect(b.outer).toHaveLength(1);
    expect(b.outer[0].b).toBeCloseTo(30);
    expect(b.outer[0].a).toBe(0);
    // The thick band crosses the center line by 0.1 × width.
    expect(b.inner[0].b).toBeCloseTo(6);
    expect(b.inner[1]).toMatchObject({ a: expect.closeTo(18), b: expect.closeTo(30) });
  });

  test('single lines and unknown types are not compound', () => {
    expect(compoundBands('sng', w)).toBeNull();
    expect(compoundBands('__proto__', w)).toBeNull();
  });

  test('tri: the middle band straddles the center line', () => {
    const b = compoundBands('tri', w)!;
    expect(b.outer.map((x) => [Math.round(x.a), Math.round(x.b)])).toEqual([
      [20, 30],
      [0, 10],
    ]);
  });
});

describe('compound line plan (shared with pptx-to-pdf)', () => {
  const square: PathCommand[] = [
    { op: 'M', x: 0, y: 0 },
    { op: 'L', x: 100, y: 0 },
    { op: 'L', x: 100, y: 100 },
    { op: 'L', x: 0, y: 100 },
    { op: 'Z' },
  ];
  const open: PathCommand[] = [
    { op: 'M', x: 0, y: 0 },
    { op: 'L', x: 100, y: 0 },
  ];

  test('a solid line draws offset bands', () => {
    const plan = compoundPlan('tri', 12, true, false, 'miter', 4, square)!;
    expect(plan.kind).toBe('offset');
    if (plan.kind === 'offset') expect(plan.bands).toHaveLength(3);
  });

  test('a dashed closed line draws masked bands from its closing segment', () => {
    const plan = compoundPlan('tri', 12, true, true, 'miter', 4, square)!;
    expect(plan.kind).toBe('masked');
    if (plan.kind !== 'masked') return;
    expect(plan.closed).toBe(true);
    expect(plan.commands?.slice(0, 2)).toEqual([
      { op: 'M', x: 0, y: 100 },
      { op: 'L', x: 0, y: 0 },
    ]);
    // The middle band straddles the center line: one part on each side.
    expect(plan.outer).toHaveLength(2);
    expect(plan.inner).toHaveLength(2);
  });

  test('a dashed open line: asymmetric types offset, symmetric types mask both sides', () => {
    expect(compoundPlan('thickThin', 12, false, true, 'miter', 4, open)!.kind).toBe('offset');
    const dbl = compoundPlan('dbl', 12, false, true, 'miter', 4, open)!;
    expect(dbl).toMatchObject({ kind: 'masked', closed: false, inner: [] });
    if (dbl.kind === 'masked')
      for (const band of dbl.outer)
        expect(band).toEqual({ a: expect.closeTo(2), b: expect.closeTo(6) });
  });

  test('a single line, an unknown type, or no width has no plan', () => {
    expect(compoundPlan('sng', 12, true, false, 'miter', 4, square)).toBeNull();
    expect(compoundPlan('__proto__', 12, true, false, 'miter', 4, square)).toBeNull();
    expect(compoundPlan('dbl', 0, true, false, 'miter', 4, square)).toBeNull();
  });
});

/** The band elements of the one compound outline of a slide. */
function bandsOf(shapes: string): Element[] {
  return [...paintShapes(shapes).querySelector('[data-compound]')!.children];
}

const LINE = (cmpd: string, extra = ''): string =>
  `<a:ln w="76200" cmpd="${cmpd}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>${extra}</a:ln>`;

describe('compound line paint', () => {
  test('thickThin on an open path: the thick band on the left of the direction', () => {
    // fixtures/fills-lines.pdf, slide 2: a left-to-right line has its thick band above.
    const bands = bandsOf(
      shape({ id: 2, x: 0, y: 914_400, cx: 914_400, cy: 0, prst: 'line', line: LINE('thickThin') })
    );
    expect(bands.map((b) => [b.getAttribute('d'), Number(b.getAttribute('stroke-width'))])).toEqual(
      [
        ['M0 -15240L914400 -15240', 45720],
        ['M0 30480L914400 30480', 15240],
      ]
    );
  });

  test('a solid line on a closed path: bands offset outward and inward', () => {
    const bands = bandsOf(
      shape({
        id: 2,
        x: 0,
        y: 0,
        cx: 914_400,
        cy: 914_400,
        line: LINE('thinThick', '<a:miter lim="800000"/>'),
      })
    );
    // The thin outer band is centered 30480 EMU outside the rectangle, the thick one 15240 inside.
    expect(bands.map((b) => b.getAttribute('d'))).toEqual([
      'M-30480 -30480L944880 -30480L944880 944880L-30480 944880Z',
      'M15240 15240L899160 15240L899160 899160L15240 899160Z',
    ]);
  });

  test('a round join rounds the outer corners of the outer bands', () => {
    const bands = bandsOf(
      shape({ id: 2, x: 0, y: 0, cx: 914_400, cy: 914_400, line: LINE('dbl', '<a:round/>') })
    );
    // An arc of 9 points about each corner on the outside, a sharp corner on the inside.
    expect(bands[0].getAttribute('d')!.split('L').length).toBe(4 * 10);
    expect(bands[1].getAttribute('d')!.split('L').length).toBe(4);
  });

  test('a dashed line on a closed path masks the bands, dashed from the closing segment', () => {
    // fixtures/fills-lines.pdf, slide 2: the dashes of a `tri` roundRect start where it closes.
    const root = paintShapes(
      shape({
        id: 2,
        x: 0,
        y: 0,
        cx: 914_400,
        cy: 914_400,
        line: LINE('tri', '<a:prstDash val="dash"/>'),
      })
    );
    const masked = [...root.querySelectorAll('mask path[stroke-dasharray]')];
    expect(masked.length).toBeGreaterThan(0);
    for (const p of masked) expect(p.getAttribute('d')).toMatch(/^M0 914400L0 0/);
  });
});

describe('offset band limits', () => {
  /** An open zigzag of `n` points with sharp corners. */
  const zigzag = (n: number): PathCommand[] =>
    Array.from({ length: n }, (_, i) => ({
      op: i === 0 ? 'M' : 'L',
      x: i * 1000,
      y: i % 2 ? 1000 : 0,
    }));

  test('round corners count toward the point limit of the bands', () => {
    // 4,000 input points pass the input limit, but each sharp round corner adds an arc.
    expect(compoundBandLines(zigzag(4000), 'tri', 60_000, 'round', 4)).toBeNull();
    const small = compoundBandLines(zigzag(100), 'tri', 60_000, 'round', 4)!;
    const points = small.flatMap((b) => b.lines).reduce((n, l) => n + l.points.length, 0);
    expect(points).toBeGreaterThan(300);
    expect(points).toBeLessThanOrEqual(MAX_OFFSET_BAND_POINTS);
  });
});

// ECMA-376 Part 1, 20.1.2.2.24 ln (CT_LineProperties) `algn`, 20.1.10.39 ST_PenAlignment: an
// inset pen lies on the inside of the edge of the path. The PDF export draws the same strokes.
describe('inset line paint', () => {
  const W = 228_600;
  const inset = (inner = '', attrs = ''): string =>
    `<a:ln w="${W}" algn="in"${attrs}><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>${inner}</a:ln>`;
  const box = (prst: string, line: string): string =>
    shape({
      id: 2,
      x: 0,
      y: 0,
      cx: 914_400,
      cy: 914_400,
      prst,
      fill: '<a:solidFill><a:srgbClr val="F2E3B8"/></a:solidFill>',
      line,
    });
  const stroked = (root: Element): Element[] =>
    [...root.querySelectorAll('path[stroke]')].filter(
      (p) => p.getAttribute('stroke') !== 'none' && !p.closest('mask')
    );

  test('a closed path draws its fill, then a doubled stroke masked to the inside', () => {
    for (const prst of ['rect', 'ellipse', 'star5']) {
      const root = paintShapes(box(prst, inset('<a:miter lim="800000"/>')));
      const [line] = stroked(root);
      expect(Number(line.getAttribute('stroke-width'))).toBe(2 * W);
      expect(line.getAttribute('fill')).toBe('none');
      const mask = root.querySelector(`mask#${line.getAttribute('mask')!.slice(5, -1)}`)!;
      const keep = mask.querySelector('path')!;
      expect(keep.getAttribute('d')).toBe(line.getAttribute('d'));
      expect(keep.getAttribute('fill-rule')).toBe('evenodd');
      // The fill is its own path, under the stroke.
      const fill = root.querySelector('path[fill="#f2e3b8"]')!;
      expect(fill.getAttribute('stroke')).toBe('none');
    }
  });

  test('a centered line keeps one path with its own width and no mask', () => {
    const root = paintShapes(box('rect', inset().replace('algn="in"', 'algn="ctr"')));
    const [line] = stroked(root);
    expect(Number(line.getAttribute('stroke-width'))).toBe(W);
    expect(line.hasAttribute('mask')).toBe(false);
  });

  test('an open path strokes at its width, moved half a width to the right', () => {
    // fixtures/line-alignment.pdf, slide 3: an inset arc, line, and freeform keep their width and
    // move half a width to the right of their direction.
    const root = paintShapes(
      shape({
        id: 2,
        x: 0,
        y: 0,
        cx: 914_400,
        cy: 914_400,
        prst: 'arc',
        line: inset(),
      })
    );
    const lines = stroked(root);
    expect(Number(lines[0].getAttribute('stroke-width'))).toBe(W);
    expect(lines[0].hasAttribute('mask')).toBe(false);
    // The arc starts at the top center, heading right: its right is down.
    const [x, y] = lines[0]
      .getAttribute('d')!
      .match(/-?[\d.]+/g)!
      .map(Number);
    // The curve is flattened, so the first chord's normal leans a little.
    expect(Math.abs(x - 457_200)).toBeLessThan(0.05 * W);
    expect(Math.abs(y - W / 2)).toBeLessThan(0.05 * W);
  });

  test('round-capped dots draw at their own width on the path moved half a width inward', () => {
    for (const dash of ['sysDot', 'dash']) {
      const root = paintShapes(box('rect', inset(`<a:prstDash val="${dash}"/>`, ' cap="rnd"')));
      const [line] = stroked(root);
      expect(Number(line.getAttribute('stroke-width'))).toBe(W);
      expect(line.hasAttribute('mask')).toBe(false);
      // The centered pattern: a dot is a dot one width wide, with a gap of one width.
      const ctr = inset(`<a:prstDash val="${dash}"/>`, ' cap="rnd"').replace('"in"', '"ctr"');
      const [centered] = stroked(paintShapes(box('rect', ctr)));
      expect(line.getAttribute('stroke-dasharray')).toBe(centered.getAttribute('stroke-dasharray'));
      // The rectangle moved W/2 inward: its corners at W/2 and 914400 - W/2.
      const xs = line
        .getAttribute('d')!
        .match(/-?[\d.]+/g)!
        .map(Number);
      expect(Math.min(...xs)).toBeCloseTo(W / 2, 0);
      expect(Math.max(...xs)).toBeCloseTo(914_400 - W / 2, 0);
    }
  });

  test('a flat-capped dash also strokes the path moved inward, from its inner corner', () => {
    // fixtures/line-alignment.pdf, slide 2: the dashes of an inset rectangle start at its inner
    // top-left corner, at the line's width.
    const root = paintShapes(box('rect', inset('<a:prstDash val="dash"/>')));
    const [line] = stroked(root);
    expect(Number(line.getAttribute('stroke-width'))).toBe(W);
    expect(line.hasAttribute('mask')).toBe(false);
    expect(line.getAttribute('stroke-dasharray')).toBe(`${4 * W} ${3 * W}`);
    expect(line.getAttribute('d')).toMatch(new RegExp(`^M${W / 2} ${W / 2}L`));
  });

  test('the inset center line moves inward for both windings, for a hole, and in any units', () => {
    const square = (x0: number, x1: number, cw: boolean): PathCommand[] => {
      const pts = [
        [x0, x0],
        [x1, x0],
        [x1, x1],
        [x0, x1],
      ];
      if (!cw) pts.reverse();
      return [
        ...pts.map(([x, y], i) => ({ op: i ? ('L' as const) : ('M' as const), x, y })),
        { op: 'Z' as const },
      ];
    };
    const bounds = (c: PathCommand[]): number[] => {
      const xs = c.flatMap((k) => (k.op === 'Z' ? [] : [k.x]));
      return [Math.min(...xs), Math.max(...xs)];
    };
    for (const cw of [true, false]) {
      expect(bounds(insetCenterLine(square(0, 100, cw), 10, 'miter', 8)!)).toEqual([5, 95]);
      // The same square at a group's half scale: half the width moves it half as far.
      expect(bounds(insetCenterLine(square(0, 50, cw), 5, 'miter', 8)!)).toEqual([2.5, 47.5]);
    }
    // A frame: the outer square clockwise, the hole counterclockwise. Both move into the ring.
    const frame = insetCenterLine(
      [...square(0, 100, true), ...square(30, 70, false)],
      10,
      'miter',
      8
    )!;
    const split = frame.findIndex((c, i) => i > 0 && c.op === 'M');
    expect(bounds(frame.slice(0, split))).toEqual([5, 95]);
    expect(bounds(frame.slice(split))).toEqual([25, 75]);
  });

  test('a compound line draws every band inside the path, the outer band on the edge', () => {
    const root = paintShapes(box('rect', inset('<a:miter lim="800000"/>', ' cmpd="dbl"')));
    const group = root.querySelector('[data-compound="dbl"]')!;
    const painted = group.querySelector('path[stroke-width]')!;
    expect(Number(painted.getAttribute('stroke-width'))).toBe(2 * W);
    // Two drawn bands, 0–W/3 and 2W/3–W from the path: white strokes 2W/3 and 2W wide, each
    // less a black stroke 0 and 4W/3 wide.
    const widths = [...root.querySelectorAll('mask path[stroke="#ffffff"]')].map((p) =>
      Math.round(Number(p.getAttribute('stroke-width')))
    );
    expect(widths).toEqual([2 * W, Math.round((2 * W) / 3)]);
    const cuts = [...root.querySelectorAll('mask path[stroke="#000000"]')].map((p) =>
      Math.round(Number(p.getAttribute('stroke-width')))
    );
    expect(cuts).toEqual([Math.round((4 * W) / 3)]);
    // No band lies outside the path.
    expect(root.querySelector('mask path[fill="#000000"]')).toBeNull();
  });

  test('the band masks of a dashed compound line start their dashes with the painted stroke', () => {
    const root = paintShapes(
      box('rect', inset('<a:prstDash val="dash"/>', ' cmpd="dbl" cap="rnd"'))
    );
    const painted = root.querySelector('[data-compound="dbl"] path[stroke-dasharray]')!;
    const offset = painted.getAttribute('stroke-dashoffset');
    expect(offset).not.toBeNull();
    const masks = [...root.querySelectorAll('mask path[stroke-dasharray]')];
    expect(masks.length).toBeGreaterThan(0);
    for (const m of masks) {
      expect(m.getAttribute('stroke-dashoffset')).toBe(offset);
      expect(m.getAttribute('stroke-dasharray')).toBe(painted.getAttribute('stroke-dasharray'));
    }
  });
});
