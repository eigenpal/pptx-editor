// Coordinates past 2^24 user units (svg.ts `RASTER_RANGE`). A GPU rasterizer paints a `rect` or an
// `image` whose box reaches past 2^24 only up to it, and moves a `circle`, an `ellipse`, or a
// `translate()` offset past 2^24 back to it. A slide 18,288,000 EMU wide (1920 × 1080 px, ECMA-376 Part 1, 19.2.1.39 `sldSz`)
// showed an empty band along its right edge and misplaced pictures. The paint and the editor
// overlay write such boxes and ellipses as paths, such images in points, and such transforms as
// `matrix()`.

import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { PNG } from 'pngjs';
import { buildPptx, para, run, shape } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide } from '../../cascade/index.ts';
import { createFixedMeasurer, layoutSlide } from '../../layout/index.ts';
import {
  createDocumentRefresh,
  createPptxEditor,
  type EditorModule,
  type PptxEditorInstance,
} from '../../editor/index.ts';
import { paintSlide } from '../index.ts';
import { RASTER_RANGE, keepInRasterRange, rangeSafeTransform, svg } from '../svg.ts';

const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

const NS = 'http://www.w3.org/2000/svg';
const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const WIDE = { width: 18_288_000, height: 10_287_000 };

const numbers = (s: string): number[] => (s.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? []).map(Number);

/**
 * Every form in `root` that a GPU rasterizer misplaces: a `rect` or an `image` whose box reaches
 * past the range, a `circle` or an `ellipse` that reaches past it, and a `translate()` or a
 * `rotate()` with a number past it. None may be left.
 */
function outOfRange(root: Element): string[] {
  const out: string[] = [];
  for (const el of [root, ...root.querySelectorAll('*')]) {
    if (el.localName === 'circle' || el.localName === 'ellipse') {
      const [cx, cy, r, rx, ry] = ['cx', 'cy', 'r', 'rx', 'ry'].map((a) =>
        Number(el.getAttribute(a) ?? 0)
      );
      const [ex, ey] = el.localName === 'circle' ? [r!, r!] : [rx!, ry!];
      if (Math.max(Math.abs(cx!) + ex!, Math.abs(cy!) + ey!) > RASTER_RANGE)
        out.push(el.outerHTML.slice(0, 120));
    }
    if (el.localName === 'rect' || el.localName === 'image') {
      const [x, y, w, h] = ['x', 'y', 'width', 'height'].map((a) =>
        Number(el.getAttribute(a) ?? 0)
      );
      if (Math.max(...[x!, y!, x! + w!, y! + h!, w!, h!].map(Math.abs)) > RASTER_RANGE)
        out.push(el.outerHTML.slice(0, 120));
    }
    for (const name of ['transform', 'patternTransform', 'gradientTransform']) {
      const t = el.getAttribute(name);
      if (t && /translate|rotate/.test(t) && numbers(t).some((n) => Math.abs(n) > RASTER_RANGE))
        out.push(`${el.localName} ${name}="${t}"`);
    }
  }
  return out;
}

/** The point that an SVG transform list maps (x, y) to, read from its `matrix()` form. */
function apply(list: string, x: number, y: number): [number, number] {
  const [a, b, c, d, e, f] = numbers(/matrix\(([^)]*)\)/.exec(list)![1]!);
  return [a! * x + c! * y + e!, b! * x + d! * y + f!];
}

/** A picture-filled freeform larger than the range and turned 90°, as on a 1920 × 1080 px title slide. */
const bigPicture =
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Freeform 2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>` +
  `<a:xfrm rot="5400000"><a:off x="2738184" y="-5638509"/><a:ext cx="17012157" cy="17259226"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId9"/>` +
  `<a:stretch><a:fillRect l="-8569" t="-430" r="0" b="-430"/></a:stretch></a:blipFill></p:spPr></p:sp>`;

/** A picture far larger than its box, as a decorative glow along a slide's top edge. */
const glow =
  `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Freeform 3"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>` +
  `<a:xfrm><a:off x="-228600" y="-275658"/><a:ext cx="16686973" cy="4814229"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId9"/>` +
  `<a:stretch><a:fillRect l="-41790" t="-420121" r="-20502" b="-10069"/></a:stretch></a:blipFill></p:spPr></p:sp>`;

const bg = (fill: string): string => `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`;

const deck = (): Uint8Array =>
  buildPptx({
    ...WIDE,
    slides: [
      {
        layout: 'blank',
        background: bg('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'),
        shapes: bigPicture,
        rels: [['rId9', IMAGE_REL, '../media/image1.png']],
      },
      {
        layout: 'blank',
        background: bg('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'),
        shapes: glow,
        rels: [['rId9', IMAGE_REL, '../media/image1.png']],
      },
      {
        // Tiles 16,256,000 EMU wide, mirrored: the second tile starts past the range.
        layout: 'blank',
        background: bg(
          '<a:blipFill><a:blip r:embed="rId9"/><a:tile tx="0" ty="0" sx="2000000" sy="2000000" flip="xy" algn="tl"/></a:blipFill>'
        ),
        shapes: '',
        rels: [['rId9', IMAGE_REL, '../media/image1.png']],
      },
    ],
  });

function paintAll(): SVGSVGElement[] {
  const r = readPptx(deck());
  if (!r.ok) throw new Error('open failed');
  return [0, 1, 2].map((i) =>
    paintSlide(doc, layoutSlide(resolveSlide(r.pkg, i)!, createFixedMeasurer()), {
      images: () => 'blob:test',
      // 64 px square: a 2000 % tile is 1280 px, 12,192,000 EMU.
      imageSize: () => ({ cx: 812_800, cy: 812_800 }),
      idPrefix: `t${i}`,
    })
  );
}

describe('svg: a rect or an image that reaches past the range', () => {
  test('a rect within the range stays a rect', () => {
    const el = svg(doc, 'rect', { width: 12_192_000, height: 6_858_000, fill: '#000' });
    expect(el.localName).toBe('rect');
    expect(el.getAttribute('width')).toBe('12192000');
  });

  test('a rect wider than the range is a path of the same box, with its other attributes', () => {
    const el = svg(doc, 'rect', {
      x: -10,
      width: WIDE.width,
      height: WIDE.height,
      fill: 'url(#bg)',
      'data-kind': 'background',
    });
    expect(el.localName).toBe('path');
    expect(el.getAttribute('d')).toBe('M-10 0H18287990V10287000H-10Z');
    expect(el.getAttribute('fill')).toBe('url(#bg)');
    expect(el.getAttribute('data-kind')).toBe('background');
    expect(el.hasAttribute('width')).toBe(false);
  });

  test('a small rect that starts past the range is a path too', () => {
    const el = svg(doc, 'rect', { x: 17_000_000, width: 100, height: 100 });
    expect(el.getAttribute('d')).toBe('M17000000 0H17000100V100H17000000Z');
  });

  test('a rounded rect keeps its corners, clockwise from the top edge', () => {
    const el = svg(doc, 'rect', { width: 20_000_000, height: 100, rx: 10 });
    // `ry` takes `rx`; the path starts where SVG starts a rounded rectangle.
    expect(el.getAttribute('d')).toBe(
      'M10 0H19999990A10 10 0 0 1 20000000 10V90A10 10 0 0 1 19999990 100H10A10 10 0 0 1 0 90V10A10 10 0 0 1 10 0Z'
    );
    expect(el.hasAttribute('rx')).toBe(false);
  });

  test('an image is drawn in points; its clip, opacity, and transform stay in its user space', () => {
    const el = svg(doc, 'image', {
      href: 'blob:x',
      x: -1_457_771.73,
      y: 0,
      width: 18_469_928.73,
      height: 127_000,
      transform: 'rotate(90)',
      'clip-path': 'url(#c)',
      opacity: 0.5,
      preserveAspectRatio: 'none',
    });
    expect(el.localName).toBe('g');
    expect(el.getAttribute('transform')).toBe('rotate(90)');
    expect(el.getAttribute('clip-path')).toBe('url(#c)');
    expect(el.getAttribute('opacity')).toBe('0.5');
    const image = el.firstElementChild!;
    expect(image.localName).toBe('image');
    expect(image.getAttribute('transform')).toBe('matrix(12700 0 0 12700 -1457771.73 0)');
    // Points to 0.01: within half of 127 EMU, under 0.01 px at 100 % zoom.
    const width = Number(image.getAttribute('width')) * 12_700;
    expect(Math.abs(width - 18_469_928.73)).toBeLessThanOrEqual(63.5);
    expect(image.getAttribute('height')).toBe('10');
    expect(image.getAttribute('href')).toBe('blob:x');
    expect(image.getAttribute('preserveAspectRatio')).toBe('none');
    expect(image.hasAttribute('clip-path')).toBe(false);
  });

  test('an image with nothing to keep outside is one element', () => {
    const el = svg(doc, 'image', { href: 'blob:x', x: 17_000_000, width: 1_270, height: 10 });
    expect(el.localName).toBe('image');
    expect(el.getAttribute('transform')).toBe('matrix(12700 0 0 12700 17000000 0)');
    expect(el.getAttribute('width')).toBe('0.1');
  });
});

describe('svg: a circle or an ellipse that reaches past the range', () => {
  test('a circle within the range stays a circle', () => {
    expect(svg(doc, 'circle', { cx: 100, cy: 100, r: 50 }).localName).toBe('circle');
  });

  test('a circle past the range is a path of the same ellipse, from its right end', () => {
    const el = svg(doc, 'circle', { cx: 20_000_000, cy: 100, r: 50, fill: '#00f' });
    expect(el.localName).toBe('path');
    expect(el.getAttribute('d')).toBe(
      'M20000050 100A50 50 0 1 1 19999950 100A50 50 0 1 1 20000050 100Z'
    );
    expect(el.getAttribute('fill')).toBe('#00f');
    expect(el.hasAttribute('cx')).toBe(false);
  });

  test('an ellipse past the range keeps both radii; a missing one takes the other', () => {
    expect(svg(doc, 'ellipse', { cx: 0, cy: 0, rx: 17_000_000, ry: 10 }).getAttribute('d')).toBe(
      'M17000000 0A17000000 10 0 1 1 -17000000 0A17000000 10 0 1 1 17000000 0Z'
    );
    expect(svg(doc, 'ellipse', { cx: 17_000_000, rx: 10 }).getAttribute('d')).toBe(
      'M17000010 0A10 10 0 1 1 16999990 0A10 10 0 1 1 17000010 0Z'
    );
  });
});

describe('svg: shapes that SVG does not draw stay as they are', () => {
  test('a rect, an image, or a circle without area is not made visible', () => {
    // SVG draws no `rect` of zero height; a stroked path of the same box would show a line.
    const flat = svg(doc, 'rect', { width: 20_000_000, height: 0, stroke: '#000' });
    expect(flat.localName).toBe('rect');
    expect(svg(doc, 'rect', { width: -20_000_000, height: 10 }).localName).toBe('rect');
    expect(svg(doc, 'image', { href: 'blob:x', width: 20_000_000, height: 0 }).localName).toBe(
      'image'
    );
    expect(svg(doc, 'circle', { cx: 20_000_000, r: 0 }).localName).toBe('circle');
  });

  test('a size in another unit is left to the browser', () => {
    const el = svg(doc, 'rect', { x: '10%', width: 20_000_000, height: 10 });
    expect(el.localName).toBe('rect');
    // A radius of `auto` takes the other radius.
    const auto = svg(doc, 'ellipse', { cx: 20_000_000, rx: 'auto', ry: 10 });
    expect(auto.getAttribute('d')).toBe(
      'M20000010 0A10 10 0 1 1 19999990 0A10 10 0 1 1 20000010 0Z'
    );
  });

  test('a small image past the range keeps its size', () => {
    const el = svg(doc, 'image', { href: 'blob:x', x: 17_000_000, width: 50, height: 1000 });
    expect(Number(el.getAttribute('width')) * 12_700).toBeCloseTo(50, 6);
    expect(Number(el.getAttribute('height')) * 12_700).toBeCloseTo(1000, 6);
  });
});

describe('rangeSafeTransform', () => {
  test('keeps a list within the range, and a matrix() past it', () => {
    expect(rangeSafeTransform('translate(100 200) scale(2)')).toBe('translate(100 200) scale(2)');
    expect(rangeSafeTransform('matrix(1 0 0 1 32512000 0)')).toBe('matrix(1 0 0 1 32512000 0)');
  });

  test('writes a translate() past the range as one matrix() of the same mapping', () => {
    const list = 'translate(32512000 0) scale(-1 1)';
    const safe = rangeSafeTransform(list);
    expect(safe).toBe('matrix(-1 0 0 1 32512000 0)');
    expect(apply(safe, 16_256_000, 5)).toEqual([16_256_000, 5]);
  });

  test('keeps the precision of a small scale and of a rotation about a point', () => {
    const safe = rangeSafeTransform('translate(20000000 0) rotate(90 100 0) scale(0.0000787402)');
    const [x, y] = apply(safe, 12_700, 0);
    // scale: 1 pt; rotate 90° about (100, 0): (1, 0) → (100, -99); then translate.
    expect(x).toBeCloseTo(20_000_100, 3);
    expect(y).toBeCloseTo(-99, 3);
  });

  test('keeps two translate() steps that each stay within the range: the rule is per number', () => {
    expect(rangeSafeTransform('translate(10000000 0) translate(7000000 0)')).toBe(
      'translate(10000000 0) translate(7000000 0)'
    );
  });

  test('reads skews, one-argument scales, and commas between functions', () => {
    const safe = rangeSafeTransform('translate(20000000,0), scale(2), skewX(45)');
    // (1, 1) → skewX 45°: (2, 1) → scale 2: (4, 2) → translate.
    const [x, y] = apply(safe, 1, 1);
    expect(x).toBeCloseTo(20_000_004, 6);
    expect(y).toBeCloseTo(2, 6);
    const [, sy] = apply(rangeSafeTransform('translate(20000000 0) skewY(45)'), 1, 0);
    expect(sy).toBeCloseTo(1, 6);
  });

  test('keeps a list that does not parse', () => {
    expect(rangeSafeTransform('translate(20000000 0) perspective(1)')).toBe(
      'translate(20000000 0) perspective(1)'
    );
  });
});

describe('keepInRasterRange: forms the overlay builds itself', () => {
  test('replaces boxes and transforms at the top level and inside groups, and keeps the rest', () => {
    const outline = doc.createElementNS(NS, 'rect');
    outline.setAttribute('class', 'pptx-surface__outline');
    outline.setAttribute('width', '17259226');
    outline.setAttribute('height', '17012157');
    const g = doc.createElementNS(NS, 'g');
    g.setAttribute('transform', 'translate(17500000 100) scale(9525)');
    const inner = outline.cloneNode() as Element;
    const small = doc.createElementNS(NS, 'rect');
    small.setAttribute('width', '100');
    g.append(inner, small);
    const [top, group] = keepInRasterRange([outline, g]);
    expect(top!.localName).toBe('path');
    expect(top!.getAttribute('class')).toBe('pptx-surface__outline');
    expect(group).toBe(g);
    expect(g.getAttribute('transform')).toBe('matrix(9525 0 0 9525 17500000 100)');
    expect(g.firstElementChild!.localName).toBe('path');
    expect(g.lastElementChild).toBe(small);
  });
});

describe('a 1920 × 1080 px slide', () => {
  test('paints nothing out of range, and its background covers the whole slide', () => {
    const [title, glowSlide, tiles] = paintAll();
    for (const root of [title!, glowSlide!, tiles!]) expect(outOfRange(root)).toEqual([]);
    const bg = title!.querySelector('[data-kind="background"]')!;
    expect(bg.localName).toBe('path');
    expect(bg.getAttribute('d')).toBe('M0 0H18288000V10287000H0Z');
    expect(bg.getAttribute('fill')).toBe('#000000');
  });

  test('a picture larger than its box keeps its place: the box shows its bottom rows', () => {
    const [, glowSlide] = paintAll();
    const image = glowSlide!.querySelector('pattern image')!;
    const t = image.getAttribute('transform')!;
    // fillRect t = -420.121 %: the picture's top edge is 4.2 boxes above the box.
    const [, top] = apply(t, 0, 0);
    expect(top).toBeCloseTo(-4.20121 * 4_814_229, -2);
    const [, bottom] = apply(t, 0, Number(image.getAttribute('height')));
    expect(bottom).toBeCloseTo((1 + 0.10069) * 4_814_229, -3);
  });

  test('a mirrored tile past the range is placed by a matrix()', () => {
    const [, , tiles] = paintAll();
    const mirrored = [...tiles!.querySelectorAll('[data-kind="background"] image')].filter((i) =>
      (i.getAttribute('transform') ?? '').startsWith('matrix(-1')
    );
    expect(mirrored.length).toBeGreaterThan(0);
    // The mirror of the first tile: its far edge at twice the tile width.
    expect(apply(mirrored[0]!.getAttribute('transform')!, 0, 0)[0]).toBe(2 * 16_256_000);
  });

  test('the editor overlay outlines the selected large picture without an out-of-range form', async () => {
    const g = globalThis as { ResizeObserver?: unknown };
    g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
    const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
    expect((await e.load(deck())).ok).toBe(true);
    const host = doc.createElement('div') as unknown as HTMLElement;
    doc.body.append(host as unknown as Node);
    e.attach(host);
    const [shape] = e.snapshot().shapes!;
    e.setSelection({ kind: 'shapes', nodeIds: [shape!.nodeId] });
    const overlay = host.querySelector('.pptx-surface__overlay')!;
    const outline = overlay.querySelector('.pptx-surface__outline:not(.pptx-surface__halo)')!;
    expect(outline.localName).toBe('path');
    expect(overlay.querySelector('.pptx-surface__halo')!.localName).toBe('path');
    expect(outOfRange(overlay)).toEqual([]);
    expect(outOfRange(host.querySelector('.pptx-surface__slide')!)).toEqual([]);
    e.destroy();
  });
});

describe('comment bands on a text box wider than the range', () => {
  test('draw nothing out of range in their own layers', async () => {
    const review: EditorModule = {
      id: 'review',
      review: { displayModes: ['final', 'markup'], collectReviewItems: () => [] },
    };
    const g = globalThis as { ResizeObserver?: unknown };
    g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
    const e = createPptxEditor({
      fixedMeasurer: true,
      substitutes: false,
      modules: [review],
      author: 'Ada',
    });
    // A full-width box: its right-aligned text ends past 2^24 in the box's own units.
    const wideText = shape({
      id: 2,
      name: 'Wide',
      x: 0,
      y: 914_400,
      cx: WIDE.width,
      cy: 914_400,
      text: para(run('the right end'), '<a:pPr algn="r"/>'),
    });
    expect(
      (await e.load(buildPptx({ ...WIDE, slides: [{ layout: 'blank', shapes: wideText }] }))).ok
    ).toBe(true);
    const host = doc.createElement('div') as unknown as HTMLElement;
    doc.body.append(host as unknown as Node);
    e.attach(host);
    const nodeId = e.snapshot().shapes![0]!.nodeId;
    e.setSelection({
      kind: 'text',
      nodeId,
      anchor: { paragraph: 0, offset: 4 },
      focus: { paragraph: 0, offset: 13 },
    });
    const date = '2026-11-08T10:00:00.000';
    expect(e.exec({ type: 'addComment', text: 'Check', date, author: 'Grace' }).ok).toBe(true);
    const layers = [...host.querySelectorAll('.pptx-surface__comment-bands')];
    expect(layers.length).toBeGreaterThan(0);
    const band = host.querySelector('.pptx-surface__comment-band')!;
    // The band is a path now: it reached past the range in the box's units.
    expect(band.localName).toBe('path');
    for (const layer of layers) expect(outOfRange(layer)).toEqual([]);
    e.destroy();
  });
});

/** A 4 × 3 px gray PNG. */
function png(): Uint8Array {
  const img = new PNG({ width: 4, height: 3 });
  img.data.fill(120);
  return new Uint8Array(PNG.sync.write(img));
}

/** An editor in a host, on a deck, as the adapters attach it. */
async function attached(bytes: Uint8Array): Promise<{ e: PptxEditorInstance; host: HTMLElement }> {
  const g = globalThis as { ResizeObserver?: unknown };
  g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  const host = doc.createElement('div') as unknown as HTMLElement;
  doc.body.append(host as unknown as Node);
  e.attach(host);
  expect((await e.load(bytes)).ok).toBe(true);
  return { e, host };
}

const wideBox = (text: string): string =>
  shape({ id: 2, x: 0, y: 914_400, cx: WIDE.width, cy: 914_400, text: para(run(text)) });

describe('the refresh layer on a slide wider than the range', () => {
  test('marks a changed full-width shape without an out-of-range form', async () => {
    const deckOf = (text: string) =>
      buildPptx({ ...WIDE, slides: [{ layout: 'blank', shapes: wideBox(text) }] });
    const { e, host } = await attached(deckOf('Before'));
    const refresh = createDocumentRefresh(e);
    const submission = await refresh.capture();
    const result = await refresh.applyUpdate({
      submission,
      sequence: 1,
      bytes: deckOf('After'),
      changes: [{ id: 'box', location: { slideIndex: 0, shapeId: 2 } }],
    });
    expect(result.ok).toBe(true);
    expect(refresh.highlightChanges({ animation: false })).toBe(1);
    const layer = host.querySelector('.pptx-surface__refresh')!;
    // The mark around the box reached past the range: it is a path now.
    expect(layer.querySelector('path')).not.toBeNull();
    expect(outOfRange(layer)).toEqual([]);
    e.destroy();
  });
});

describe('crop mode on a picture larger than the range', () => {
  test('shows the whole picture in points, clipped in its own user space', async () => {
    const big =
      `<p:pic><p:nvPicPr><p:cNvPr id="2" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
      '<p:blipFill><a:blip r:embed="rId9"/><a:srcRect l="10000" r="10000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${WIDE.width}" cy="${WIDE.height}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
    const bytes = buildPptx({
      ...WIDE,
      slides: [
        { layout: 'blank', shapes: big, rels: [['rId9', IMAGE_REL, '../media/image1.png']] },
      ],
      media: [{ name: 'image1.png', bytes: png(), contentType: 'image/png' }],
    });
    const { e, host } = await attached(bytes);
    e.setSelection({ kind: 'shapes', nodeIds: [e.snapshot().shapes![0]!.nodeId] });
    expect(e.exec({ type: 'toggleCrop' }).ok).toBe(true);
    const overlay = host.querySelector('.pptx-surface__overlay')!;
    expect(outOfRange(overlay)).toEqual([]);
    // The crop extent, 125 % of a slide wide, is a path.
    expect(overlay.querySelector('.pptx-surface__crop-extent')!.localName).toBe('path');
    // The whole picture, in points; its clip stays on a group in the picture's user space.
    const image = overlay.querySelector('.pptx-surface__crop-image')!;
    expect(image.getAttribute('transform')).toContain('matrix(12700 0 0 12700');
    expect(image.hasAttribute('clip-path')).toBe(false);
    expect(image.parentElement!.getAttribute('clip-path')).toMatch(/^url\(#/);
    e.destroy();
  });
});
