import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { buildPptx, group, shape } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide, type ResolvedFill } from '../../cascade/index.ts';
import {
  apply,
  boxMatrix,
  createFixedMeasurer,
  layoutSlide,
  multiply,
  type Matrix,
} from '../../layout/index.ts';
import { paintSlide } from '../index.ts';
import { unturnedFillFrame, type FillBox } from '../fill-frame.ts';

// `rotWithShape="0"` (ECMA-376 Part 1, 20.1.8.33 gradFill, CT_GradientFillProperties; 19.3.1.4
// and 20.1.8.14 blipFill, CT_BlipFillProperties): the fill does not turn with its shape. It draws
// square to the slide, over the shape's bounding box on the slide (`unturnedFillFrame`).

const IN = 914_400;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const STOPS = [
  { pos: 0, color: { r: 255, g: 0, b: 0, a: 1 } },
  { pos: 0.5, color: { r: 0, g: 255, b: 0, a: 1 } },
  { pos: 1, color: { r: 0, g: 0, b: 255, a: 1 } },
];
const linear = (rotWithShape: boolean): ResolvedFill => ({
  type: 'linear',
  stops: STOPS,
  angle: 0,
  scaled: false,
  rotWithShape,
});
const xfrm = (rot: number, flipH = false, flipV = false) => ({
  x: 1000,
  y: 2000,
  cx: 3000,
  cy: 1000,
  rot,
  flipH,
  flipV,
});

/** `toBox` maps the frame into the box, so the box's matrix after it is a plain move. */
function expectMove(m: Matrix, toBox: Matrix): { x: number; y: number } {
  const r = multiply(m, toBox);
  expect(r[0]).toBeCloseTo(1, 9);
  expect(r[1]).toBeCloseTo(0, 9);
  expect(r[2]).toBeCloseTo(0, 9);
  expect(r[3]).toBeCloseTo(1, 9);
  return { x: r[4], y: r[5] };
}

/** The box of `x` on the slide, with its own flips. */
const at = (x: ReturnType<typeof xfrm>, outer?: Matrix): FillBox => ({
  matrix: outer ? multiply(outer, boxMatrix(x)) : boxMatrix(x),
  flipH: x.flipH,
  flipV: x.flipV,
});

const CORNERS = [
  [0, 0],
  [3000, 0],
  [0, 1000],
  [3000, 1000],
] as const;

describe('the frame of a fill that does not turn', () => {
  test('a fill that turns, a box that does not turn, and other fills have none', () => {
    const turned = at(xfrm(30));
    expect(unturnedFillFrame(linear(true), turned, 3000, 1000)).toBeUndefined();
    expect(unturnedFillFrame(linear(false), at(xfrm(0)), 3000, 1000)).toBeUndefined();
    const solid: ResolvedFill = { type: 'solid', color: { r: 0, g: 0, b: 0, a: 1 } };
    expect(unturnedFillFrame(solid, turned, 3000, 1000)).toBeUndefined();
    expect(unturnedFillFrame(undefined, turned, 3000, 1000)).toBeUndefined();
    // A box with no area has no frame.
    expect(unturnedFillFrame(linear(false), turned, 0, 1000)).toBeUndefined();
  });

  test("a shape's own flips alone keep the box's frame: the fill mirrors with them", () => {
    for (const [h, v] of [
      [true, false],
      [false, true],
      [true, true],
    ] as const)
      expect(unturnedFillFrame(linear(false), at(xfrm(0, h, v)), 3000, 1000)).toBeUndefined();
  });

  test('a quarter turn swaps the sides; the frame is the bounding box on the slide', () => {
    const box = at(xfrm(90));
    const f = unturnedFillFrame(linear(false), box, 3000, 1000)!;
    expect(f.w).toBeCloseTo(1000, 6);
    expect(f.h).toBeCloseTo(3000, 6);
    // The box center (2500, 2500) is the frame's center.
    const moved = expectMove(box.matrix, f.toBox);
    expect(moved.x).toBeCloseTo(2500 - 500, 6);
    expect(moved.y).toBeCloseTo(2500 - 1500, 6);
  });

  test('30° and 135°: the frame holds every corner of the turned box', () => {
    for (const x of [xfrm(30), xfrm(135)]) {
      const box = at(x);
      const f = unturnedFillFrame(linear(false), box, 3000, 1000)!;
      const r = (x.rot * Math.PI) / 180;
      const c = Math.abs(Math.cos(r));
      const s = Math.abs(Math.sin(r));
      expect(f.w).toBeCloseTo(3000 * c + 1000 * s, 6);
      expect(f.h).toBeCloseTo(3000 * s + 1000 * c, 6);
      const moved = expectMove(box.matrix, f.toBox);
      for (const [px, py] of CORNERS) {
        const q = apply(box.matrix, px, py);
        expect(q.x - moved.x).toBeGreaterThan(-1e-6);
        expect(q.x - moved.x).toBeLessThan(f.w + 1e-6);
        expect(q.y - moved.y).toBeGreaterThan(-1e-6);
        expect(q.y - moved.y).toBeLessThan(f.h + 1e-6);
      }
    }
  });

  test('a turned and flipped box: the frame is square to the slide and mirrored', () => {
    for (const [h, v] of [
      [true, false],
      [false, true],
    ] as const) {
      const box = at(xfrm(30, h, v));
      const f = unturnedFillFrame(linear(false), box, 3000, 1000)!;
      // Frame → slide is the mirror of the frame about its center, then a move.
      const r = multiply(box.matrix, f.toBox);
      expect(r[0]).toBeCloseTo(h ? -1 : 1, 9);
      expect(r[1]).toBeCloseTo(0, 9);
      expect(r[2]).toBeCloseTo(0, 9);
      expect(r[3]).toBeCloseTo(v ? -1 : 1, 9);
      // The frame's corners are the bounding box's corners.
      const xs = CORNERS.map(([px, py]) => apply(box.matrix, px, py).x);
      const lo = apply(r, h ? f.w : 0, 0).x;
      expect(lo).toBeCloseTo(Math.min(...xs), 6);
    }
  });

  test("a group's flip alone keeps the box's frame; a half turn does not", () => {
    const flip = (h: boolean, v: boolean): Matrix =>
      boxMatrix({ x: 0, y: 0, cx: 6000, cy: 4000, rot: 0, flipH: h, flipV: v });
    expect(
      unturnedFillFrame(linear(false), at(xfrm(0), flip(true, false)), 3000, 1000)
    ).toBeUndefined();
    expect(
      unturnedFillFrame(linear(false), at(xfrm(0), flip(false, true)), 3000, 1000)
    ).toBeUndefined();
    // A half turn reverses both axes: the fill stays upright.
    const half = unturnedFillFrame(linear(false), at(xfrm(180)), 3000, 1000)!;
    expect(half.w).toBeCloseTo(3000, 6);
    expect(half.h).toBeCloseTo(1000, 6);
    expectMove(boxMatrix(xfrm(180)), half.toBox);
  });

  test("a group's turn counts with the shape's own", () => {
    const groupTurn = boxMatrix({
      x: 0,
      y: 0,
      cx: 6000,
      cy: 4000,
      rot: 30,
      flipH: false,
      flipV: false,
    });
    const box = at(xfrm(30), groupTurn);
    const f = unturnedFillFrame(linear(false), box, 3000, 1000)!;
    const c = Math.cos(Math.PI / 3);
    const s = Math.sin(Math.PI / 3);
    expect(f.w).toBeCloseTo(3000 * c + 1000 * s, 6);
    expect(f.h).toBeCloseTo(3000 * s + 1000 * c, 6);
    expectMove(box.matrix, f.toBox);
    // A group turn alone turns the box too.
    expect(unturnedFillFrame(linear(false), at(xfrm(0), groupTurn), 3000, 1000)).toBeDefined();
  });
});

const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

const GRAD = (on: boolean, shade = '<a:lin ang="0" scaled="0"/>'): string =>
  `<a:gradFill rotWithShape="${on ? 1 : 0}"><a:gsLst><a:gs pos="0"><a:srgbClr val="C00000"/></a:gs>` +
  '<a:gs pos="50000"><a:srgbClr val="FFC000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0070C0"/></a:gs>' +
  `</a:gsLst>${shade}</a:gradFill>`;
const PICTURE = (on: boolean, mode = '<a:stretch><a:fillRect/></a:stretch>'): string =>
  `<a:blipFill rotWithShape="${on ? 1 : 0}"><a:blip r:embed="rIdImg"/>${mode}</a:blipFill>`;

function paint(shapes: string): SVGSVGElement {
  const r = readPptx(
    buildPptx({
      slides: [{ layout: 'blank', rels: [['rIdImg', R_IMAGE, '../media/image1.png']], shapes }],
      media: [
        { name: 'image1.png', bytes: new Uint8Array([137, 80, 78, 71]), contentType: 'image/png' },
      ],
    })
  );
  if (!r.ok) throw new Error('open failed');
  const layout = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer());
  return paintSlide(doc, layout, {
    images: () => 'blob:test',
    imageSize: () => ({ cx: IN, cy: IN }),
    idPrefix: 't',
  });
}

const box = (fill: string, rot = 30, prst = 'rect') =>
  shape({ id: 2, x: IN, y: IN, cx: 2 * IN, cy: IN, rot: rot * 60000, fill, prst });

/** The `a,b,c,d` of a `matrix(…)` attribute. */
function linearPart(attr: string | null): number[] {
  return (attr ?? '')
    .replace(/^matrix\(|\)$/g, '')
    .split(' ')
    .slice(0, 4)
    .map(Number);
}

describe('paint of a fill that does not turn', () => {
  test('a linear gradient maps its frame into the turned box; one that turns does not', () => {
    const fixed = paint(box(GRAD(false))).querySelector('linearGradient')!;
    // The inverse of a 30° turn: cos 30°, −sin 30°, sin 30°, cos 30°.
    const [a, b, c, d] = linearPart(fixed.getAttribute('gradientTransform'));
    expect(a).toBeCloseTo(Math.cos(Math.PI / 6), 4);
    expect(b).toBeCloseTo(-0.5, 4);
    expect(c).toBeCloseTo(0.5, 4);
    expect(d).toBeCloseTo(Math.cos(Math.PI / 6), 4);
    // The gradient runs across the frame: wider than the 2 in box.
    expect(Number(fixed.getAttribute('x2')) - Number(fixed.getAttribute('x1'))).toBeGreaterThan(
      2 * IN
    );
    const turning = paint(box(GRAD(true))).querySelector('linearGradient')!;
    expect(turning.getAttribute('gradientTransform')).toBeNull();
    // A box that is not turned draws as before.
    expect(
      paint(box(GRAD(false), 0))
        .querySelector('linearGradient')!
        .getAttribute('gradientTransform')
    ).toBeNull();
  });

  test('circle, rectangle, and shape path gradients map their frame too', () => {
    const circle = paint(box(GRAD(false, '<a:path path="circle"/>')));
    expect(circle.querySelector('radialGradient')!.getAttribute('gradientTransform')).toMatch(
      /^matrix\(/
    );
    const rect = paint(box(GRAD(false, '<a:path path="rect"/>')));
    expect(rect.querySelector('pattern')!.getAttribute('patternTransform')).toMatch(/^matrix\(/);
    const tri = paint(box(GRAD(false, '<a:path path="shape"/>'), 30, 'triangle'));
    const pattern = tri.querySelector('pattern')!;
    expect(pattern.getAttribute('patternTransform')).toMatch(/^matrix\(/);
    // The outline that the bands copy maps back into the frame.
    const outline = [...tri.querySelectorAll('path[id]')].find((p) => p.id.includes('fillpath'))!;
    expect(outline.getAttribute('transform')).toMatch(/^matrix\(/);
  });

  test('a stretched and a tiled picture fill draw over the frame', () => {
    const stretched = paint(box(PICTURE(false)));
    const pattern = [...stretched.querySelectorAll('pattern')].find((p) =>
      p.querySelector('image')
    )!;
    expect(pattern.getAttribute('patternTransform')).toMatch(/^matrix\(/);
    expect(Number(pattern.getAttribute('width'))).toBeGreaterThan(2 * IN);
    expect(
      [...paint(box(PICTURE(true))).querySelectorAll('pattern')].every(
        (p) => !p.getAttribute('patternTransform')
      )
    ).toBe(true);
    const tile = '<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="none" algn="tl"/>';
    const tiled = paint(box(PICTURE(false, tile)));
    const images = tiled.querySelector('image')!.parentElement!.parentElement!;
    expect(images.getAttribute('transform')).toMatch(/^matrix\(/);
  });

  test('a picture with rotWithShape="0" on p:blipFill draws over the frame, clipped', () => {
    const pic = (on: boolean): string =>
      '<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      `<p:blipFill rotWithShape="${on ? 1 : 0}"><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm rot="1800000"><a:off x="${IN}" y="${IN}"/><a:ext cx="${2 * IN}" cy="${IN}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
    const fixed = paint(pic(false)).querySelector('image')!;
    expect(fixed.parentElement!.getAttribute('transform')).toMatch(/^matrix\(/);
    expect(Number(fixed.getAttribute('width'))).toBeGreaterThan(2 * IN);
    // The frame is larger than the picture, so a mask keeps it inside.
    expect(fixed.parentElement!.parentElement!.getAttribute('mask')).toMatch(/^url\(/);
    const turning = paint(pic(true)).querySelector('image')!;
    expect(Number(turning.getAttribute('width'))).toBeCloseTo(2 * IN, 0);
  });

  test("a group's turn makes a child's fill keep its frame", () => {
    const g = group(
      { id: 5, x: IN, y: IN, cx: 2 * IN, cy: IN, rot: 30 * 60000 },
      box(GRAD(false), 0)
    );
    expect(paint(g).querySelector('linearGradient')!.getAttribute('gradientTransform')).toMatch(
      /^matrix\(/
    );
  });

  test('a group fill, a fill overlay, and a picture shape fill keep their frame too', () => {
    // `a:grpFill` (20.1.8.35): the group's own fill with `rotWithShape="0"`, in a turned child.
    const g = group(
      { id: 5, x: IN, y: IN, cx: 2 * IN, cy: IN, fill: GRAD(false) },
      box('<a:grpFill/>')
    );
    expect(paint(g).querySelector('linearGradient')!.getAttribute('gradientTransform')).toMatch(
      /^matrix\(/
    );
    const overlay = shape({
      id: 2,
      x: IN,
      y: IN,
      cx: 2 * IN,
      cy: IN,
      rot: 30 * 60000,
      fill: '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
      effects: `<a:effectLst><a:fillOverlay blend="mult">${GRAD(false)}</a:fillOverlay></a:effectLst>`,
    });
    expect(
      paint(overlay).querySelector('linearGradient')!.getAttribute('gradientTransform')
    ).toMatch(/^matrix\(/);
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr><a:xfrm rot="1800000"><a:off x="${IN}" y="${IN}"/><a:ext cx="${2 * IN}" cy="${IN}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${GRAD(false)}</p:spPr></p:pic>`;
    expect(paint(pic).querySelector('linearGradient')!.getAttribute('gradientTransform')).toMatch(
      /^matrix\(/
    );
  });

  test("an outline's gradient stays in the box; a flip alone keeps the box's frame", () => {
    const outlined = shape({
      id: 2,
      x: IN,
      y: IN,
      cx: 2 * IN,
      cy: IN,
      rot: 30 * 60000,
      fill: '<a:noFill/>',
      line: `<a:ln w="38100">${GRAD(false)}</a:ln>`,
    });
    expect(
      paint(outlined).querySelector('linearGradient')!.getAttribute('gradientTransform')
    ).toBeNull();
    const flipped = shape({
      id: 2,
      x: IN,
      y: IN,
      cx: 2 * IN,
      cy: IN,
      flipH: true,
      fill: GRAD(false),
    });
    expect(
      paint(flipped).querySelector('linearGradient')!.getAttribute('gradientTransform')
    ).toBeNull();
  });
});
