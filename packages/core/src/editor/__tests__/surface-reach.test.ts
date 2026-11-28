// The work area around the slide: shapes that lie past the slide edge (ECMA-376 Part 1,
// 19.2.1.39 `sldSz`; a signed `off`, 20.1.7.4) widen it, so their parts and their handles
// scroll into view. The slide keeps its size: the fit zoom leaves that room out.

import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { buildPptx, shape } from '../../../../../scripts/fixtures/builder.ts';
import { createPptxEditor, type PptxEditorInstance } from '../index.ts';
import { fitZoom, reachRoom, slideReach, WorkArea } from '../surface-view.ts';
import { surfaceView } from '../surface-paint.ts';

const IN = 914_400;
const SLIDE = { width: 12_192_000, height: 6_858_000 };
const PAD = { x: 48, y: 48 };
/** CSS pixels per EMU at 100%. */
const AT_100 = 1 / 9_525;

async function open(shapes: string, layoutShapes?: string): Promise<PptxEditorInstance> {
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  const pptx = layoutShapes
    ? buildPptx({
        slides: [{ shapes, layoutName: 'Bleed' }],
        layouts: [{ name: 'Bleed', shapes: layoutShapes }],
      })
    : buildPptx({ slides: [{ shapes }] });
  expect((await e.load(pptx)).ok).toBe(true);
  return e;
}

describe('slideReach', () => {
  test('a slide whose shapes stay inside it reaches nowhere', async () => {
    const e = await open(shape({ id: 2, x: 0, y: 0, cx: SLIDE.width, cy: SLIDE.height }));
    expect(slideReach(e.session!.layout(0)!)).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
    e.destroy();
  });

  test('a shape past the left edge reaches out by its overhang', async () => {
    const e = await open(shape({ id: 2, x: -2 * IN, y: IN, cx: 3 * IN, cy: IN }));
    const reach = slideReach(e.session!.layout(0)!);
    expect(reach.left).toBe(2 * IN);
    expect([reach.top, reach.right, reach.bottom]).toEqual([0, 0, 0]);
    e.destroy();
  });

  test('a layout shape past the edge does not count: the slide cannot select it', async () => {
    const bleed = shape({ id: 9, x: -IN, y: -IN, cx: SLIDE.width + 2 * IN, cy: IN });
    const e = await open(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }), bleed);
    const layout = e.session!.layout(0)!;
    expect(layout.items.some((i) => i.element.layer !== 'slide')).toBe(true);
    expect(slideReach(layout)).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
    e.destroy();
  });

  test('a rotated shape reaches out by its turned box', async () => {
    // 8 in wide, turned 90 degrees about the slide center: 8 in tall on a 7.5 in slide.
    const cx = 8 * IN;
    const cy = IN;
    const e = await open(
      shape({
        id: 2,
        x: (SLIDE.width - cx) / 2,
        y: (SLIDE.height - cy) / 2,
        cx,
        cy,
        rot: 90 * 60_000,
      })
    );
    const reach = slideReach(e.session!.layout(0)!);
    expect(reach.top).toBeCloseTo((cx - SLIDE.height) / 2, 0);
    expect(reach.bottom).toBeCloseTo((cx - SLIDE.height) / 2, 0);
    expect(reach.left).toBe(0);
    e.destroy();
  });
});

describe('reachRoom', () => {
  const none = { left: 0, top: 0, right: 0, bottom: 0 };

  test('no reach takes no room', () => {
    expect(reachRoom(none, SLIDE, AT_100, PAD)).toEqual({ x: 0, y: 0 });
  });

  test('both sides of an axis take the larger reach, with room for the handles', () => {
    // 96 px out at 100%, 32 px for the handles, less the 24 px the padding gives.
    const room = reachRoom({ ...none, left: IN, right: IN / 2 }, SLIDE, AT_100, PAD);
    expect(room).toEqual({ x: 96 + 32 - 24, y: 0 });
    // Zoom scales the reach; the handle room stays in screen pixels.
    expect(reachRoom({ ...none, bottom: IN }, SLIDE, AT_100 / 2, PAD)).toEqual({
      x: 0,
      y: 48 + 32 - 24,
    });
  });

  test('a picture that bleeds a hair past the edge takes no room', () => {
    // 7 px out at 100%: a fitted view keeps no scroll bars.
    expect(reachRoom({ ...none, right: 7 * 9_525 }, SLIDE, AT_100, PAD)).toEqual({ x: 0, y: 0 });
    expect(reachRoom({ ...none, right: 8 * 9_525 }, SLIDE, AT_100, PAD).x).toBe(8 + 32 - 24);
  });

  test('a shape far away takes at most one slide side, as far as the surface paints', () => {
    const room = reachRoom({ ...none, left: 1e12, top: 1e12 }, SLIDE, AT_100, PAD);
    expect(room.x).toBe(Math.ceil(SLIDE.width / 9_525) + 32 - 24);
    expect(room.y).toBe(room.x);
    // The surface paints at least that far past each edge.
    const view = surfaceView(SLIDE, 1, 1, 9_525);
    expect(-view.x).toBeGreaterThanOrEqual(SLIDE.width);
  });
});

describe('WorkArea', () => {
  /** A stage whose client box moves with the room, as a laid-out page moves it. */
  function fake(at: { left: number; top: number }) {
    const style = new Map<string, string>();
    const root = {
      style: {
        getPropertyValue: (n: string) => style.get(n) ?? '',
        setProperty: (n: string, v: string) => {
          style.set(n, v);
          // The border on the left and top moves the stage by the room on each axis.
          const [x, y] = ['--pptx-reach-x', '--pptx-reach-y'].map(
            (k) => parseFloat(style.get(k) ?? '0') || 0
          );
          box.left = at.left + x!;
          box.top = at.top + y!;
        },
      },
      ownerDocument: { defaultView: null },
    } as unknown as HTMLElement;
    const box = { left: at.left, top: at.top, width: 640, height: 360 };
    const stage = { getBoundingClientRect: () => ({ ...box }) } as unknown as HTMLElement;
    const host = { scrollLeft: 0, scrollTop: 0 } as unknown as HTMLElement;
    return { root, stage, host, box, style };
  }

  test('the view scrolls by the new room, so the slide stays in place on screen', async () => {
    const e = await open(shape({ id: 2, x: -2 * IN, y: -IN, cx: 3 * IN, cy: 2 * IN }));
    const { root, stage, host, style } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    area.place(e.session!.layout(0)!, AT_100, null);
    const x = parseFloat(style.get('--pptx-reach-x')!);
    const y = parseFloat(style.get('--pptx-reach-y')!);
    expect([x, y]).toEqual([2 * 96 + 32 - 24, 96 + 32 - 24]);
    // The stage moved right and down by the room; the view follows it.
    expect([host.scrollLeft, host.scrollTop]).toEqual([x, y]);
    // The same layout again writes and scrolls nothing.
    area.place(e.session!.layout(0)!, AT_100, null);
    expect([host.scrollLeft, host.scrollTop]).toEqual([x, y]);
    e.destroy();
  });

  test('after a zoom, the anchor point of the slide stays under the pointer', async () => {
    const e = await open(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    const { root, stage, host } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    area.place(e.session!.layout(0)!, AT_100, { client: { x: 420, y: 230 }, fx: 0.5, fy: 0.5 });
    // The slide center (100 + 320, 50 + 180) is under the anchor: no scroll.
    expect([host.scrollLeft, host.scrollTop]).toEqual([0, 0]);
    area.place(e.session!.layout(0)!, AT_100, { client: { x: 400, y: 200 }, fx: 0.5, fy: 0.5 });
    expect([host.scrollLeft, host.scrollTop]).toEqual([20, 30]);
    e.destroy();
  });
});

describe('fitZoom', () => {
  test('scroll bars that the room adds do not shrink the fitted slide', () => {
    const root = { ownerDocument: { defaultView: null } } as unknown as HTMLElement;
    const host = (bar: number) =>
      ({
        ownerDocument: { defaultView: null },
        offsetWidth: 1328,
        offsetHeight: 2000,
        clientWidth: 1328 - bar,
        clientHeight: 2000 - bar,
      }) as unknown as HTMLElement;
    const slide = { width: 1280 * 9_525, height: 720 * 9_525 };
    expect(fitZoom(host(0), root, slide)).toBeCloseTo(1, 6);
    expect(fitZoom(host(15), root, slide)).toBeCloseTo(1, 6);
  });
});

// A DOM for this file only: the engine test run registers no global DOM.
const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

describe('the surface', () => {
  async function attached(shapes: string) {
    const g = globalThis as { ResizeObserver?: unknown };
    g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
    const e = await open(shapes);
    const host = doc.createElement('div') as unknown as HTMLElement;
    doc.body.append(host as unknown as Node);
    e.attach(host);
    const root = host.querySelector('.pptx-surface') as HTMLElement;
    const room = () => [
      root.style.getPropertyValue('--pptx-reach-x'),
      root.style.getPropertyValue('--pptx-reach-y'),
    ];
    return { e, room };
  }

  test('a slide with every shape inside takes no extra room', async () => {
    const { e, room } = await attached(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    expect(room()).toEqual(['0px', '0px']);
    e.destroy();
  });

  test('a shape moved off the slide widens the work area, and undo takes it back', async () => {
    const { e, room } = await attached(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    const item = e.session!.layout(0)!.items[0]!;
    const fit = e.snapshot().zoom;
    const moved = e.exec({
      type: 'setTransform',
      nodeId: item.element.nodeId,
      x: -3 * IN,
      y: IN,
      cx: IN,
      cy: IN,
      rot: 0,
    });
    expect(moved.ok).toBe(true);
    // No style sheet here: the padding is the 24 px default on each side.
    const out = 3 * IN * (fit / 9_525);
    expect(room()).toEqual([`${Math.ceil(out + 32 - 24)}px`, '0px']);
    // The slide keeps its size: the fit zoom leaves the room out.
    expect(e.snapshot().zoom).toBe(fit);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(room()).toEqual(['0px', '0px']);
    e.destroy();
  });
});
