// The work area around the slide: shapes that lie past the slide edge (ECMA-376 Part 1,
// 19.2.1.39 `sldSz`; a signed `off`, 20.1.7.4) widen it, so their parts and their handles
// scroll into view. The slide keeps its size: the fit zoom leaves that room out.

import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import {
  buildPptx,
  cell,
  para,
  run,
  shape,
  table,
} from '../../../../../scripts/fixtures/builder.ts';
import { createPptxEditor, type PptxEditorInstance } from '../index.ts';
import { fitZoom, surfacePadding } from '../surface-view.ts';
import { reachRoom, slideReach, WorkArea } from '../surface-work-area.ts';
import { surfaceView } from '../surface-paint.ts';
import { caretMark } from '../surface-text-selection.ts';
import { withHalos } from '../surface-halo.ts';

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

  test('a group member outside its group box reaches out', async () => {
    // The group's box is inside the slide; its member lies 2 in past the left edge.
    const group =
      '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      `<p:grpSpPr><a:xfrm><a:off x="${IN}" y="${IN}"/><a:ext cx="${IN}" cy="${IN}"/>` +
      `<a:chOff x="${IN}" y="${IN}"/><a:chExt cx="${IN}" cy="${IN}"/></a:xfrm></p:grpSpPr>` +
      shape({ id: 11, x: IN, y: IN, cx: IN, cy: IN }) +
      shape({ id: 12, x: -2 * IN, y: IN, cx: IN, cy: IN }) +
      '</p:grpSp>';
    const e = await open(group);
    expect(slideReach(e.session!.layout(0)!).left).toBe(2 * IN);
    e.destroy();
  });

  test('text that runs out of its shape reaches out', async () => {
    // A short box at the bottom edge, with no autofit and ten lines of text below it.
    const text = Array.from({ length: 10 }, (_, i) => para(run(`Line ${i}`))).join('');
    const e = await open(
      shape({
        id: 2,
        x: IN,
        y: SLIDE.height - IN / 2,
        cx: 4 * IN,
        cy: IN / 4,
        bodyPr: '<a:bodyPr wrap="square" anchor="t"><a:noAutofit/></a:bodyPr>',
        text,
      })
    );
    const reach = slideReach(e.session!.layout(0)!);
    expect(reach.bottom).toBeGreaterThan(IN);
    expect([reach.left, reach.top, reach.right]).toEqual([0, 0, 0]);
    e.destroy();
  });

  test('table rows that run past the frame reach out', async () => {
    // A frame 0.1 in tall at the bottom edge; its two rows need 0.8 in.
    const e = await open(
      table({
        id: 4,
        x: IN,
        y: SLIDE.height - IN / 4,
        cx: 2 * IN,
        cy: IN / 10,
        columns: [IN, IN],
        tblPr: '<a:tblPr/>',
        rows: [0, 1].map(() => `<a:tr h="365760">${cell('a')}${cell('b')}</a:tr>`).join(''),
      })
    );
    expect(slideReach(e.session!.layout(0)!).bottom).toBeGreaterThan(IN / 2);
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
    expect(room).toEqual({ x: 96 + 48 - 24, y: 0 });
    // Zoom scales the reach; the handle room stays in screen pixels.
    expect(reachRoom({ ...none, bottom: IN }, SLIDE, AT_100 / 2, PAD)).toEqual({
      x: 0,
      y: 48 + 48 - 24,
    });
  });

  test('below the fit, a view that shows the reach beside the slide takes no room', () => {
    // At 50%, the 640 px slide leaves 180 px a side in a 1000 px view: an inch (48 px) and the
    // handles fit there. In a 760 px view (60 px a side) they do not.
    const reach = { ...none, right: IN };
    expect(reachRoom(reach, SLIDE, AT_100 / 2, PAD, { x: 1000, y: 600 }).x).toBe(0);
    expect(reachRoom(reach, SLIDE, AT_100 / 2, PAD, { x: 760, y: 600 }).x).toBe(48 + 48 - 24);
  });

  test('a picture that bleeds a hair past the edge takes no room', () => {
    // 7 px out at 100%: a fitted view keeps no scroll bars.
    expect(reachRoom({ ...none, right: 7 * 9_525 }, SLIDE, AT_100, PAD)).toEqual({ x: 0, y: 0 });
    expect(reachRoom({ ...none, right: 8 * 9_525 }, SLIDE, AT_100, PAD).x).toBe(8 + 48 - 24);
  });

  test('a shape far away takes at most one slide side, as far as the surface paints', () => {
    const room = reachRoom({ ...none, left: 1e12, top: 1e12 }, SLIDE, AT_100, PAD);
    expect(room.x).toBe(Math.ceil(SLIDE.width / 9_525) + 48 - 24);
    expect(room.y).toBe(room.x);
    // The surface paints at least that far past each edge.
    const view = surfaceView(SLIDE, 1, 1, 9_525);
    expect(-view.x).toBeGreaterThanOrEqual(SLIDE.width);
  });
});

describe('WorkArea', () => {
  /**
   * A surface whose stage moves with the room, as a laid-out page moves it, in a host whose
   * scroll bars take `bars` pixels when the room overflows it.
   */
  function fake(at: { left: number; top: number }, bars = { x: 0, y: 0 }) {
    const style = new Map<string, string>();
    const attrs = new Set<string>();
    const px = (k: string): number => parseFloat(style.get(k) ?? '0') || 0;
    const root = {
      style: {
        getPropertyValue: (n: string) => style.get(n) ?? '',
        setProperty: (n: string, v: string) => {
          style.set(n, v);
          // The border on the left and top moves the stage by the room; a gap, back by itself.
          box.left = at.left + px('--pptx-reach-x') - px('--pptx-gap-x');
          box.top = at.top + px('--pptx-reach-y') - px('--pptx-gap-y');
        },
      },
      hasAttribute: (n: string) => attrs.has(n),
      toggleAttribute: (n: string, on: boolean) => (on ? attrs.add(n) : attrs.delete(n), on),
      ownerDocument: { defaultView: null },
    } as unknown as HTMLElement;
    const box = { left: at.left, top: at.top, width: 640, height: 360 };
    const stage = { getBoundingClientRect: () => ({ ...box }) } as unknown as HTMLElement;
    const cw = (): number => 1000 - (px('--pptx-reach-y') > 0 ? bars.x : 0);
    const ch = (): number => 600 - (px('--pptx-reach-x') > 0 ? bars.y : 0);
    const host = {
      scrollLeft: 0,
      scrollTop: 0,
      ownerDocument: { defaultView: null },
      // Room on x brings the horizontal bar; room on y, the vertical one.
      get offsetWidth() {
        return 1000;
      },
      get clientWidth() {
        return cw();
      },
      get offsetHeight() {
        return 600;
      },
      get clientHeight() {
        return ch();
      },
      // The room stands on both sides of the slide.
      get scrollWidth() {
        return cw() + 2 * px('--pptx-reach-x');
      },
      get scrollHeight() {
        return ch() + 2 * px('--pptx-reach-y');
      },
      getBoundingClientRect: () => ({ left: 0, top: 0, width: 1000, height: 600 }),
    } as unknown as HTMLElement;
    return { root, stage, host, box, style, attrs };
  }

  test('the view scrolls by the new room, so the slide stays in place on screen', async () => {
    const e = await open(shape({ id: 2, x: -2 * IN, y: -IN, cx: 3 * IN, cy: 2 * IN }));
    const { root, stage, host, style } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    area.place(e.session!.layout(0)!, AT_100, null, false);
    const x = parseFloat(style.get('--pptx-reach-x')!);
    const y = parseFloat(style.get('--pptx-reach-y')!);
    expect([x, y]).toEqual([2 * 96 + 48 - 24, 96 + 48 - 24]);
    // The stage moved right and down by the room; the view follows it.
    expect([host.scrollLeft, host.scrollTop]).toEqual([x, y]);
    // The same layout again writes and scrolls nothing.
    area.place(e.session!.layout(0)!, AT_100, null, false);
    expect([host.scrollLeft, host.scrollTop]).toEqual([x, y]);
    e.destroy();
  });

  test('after a zoom, the anchor point of the slide stays under the pointer', async () => {
    const e = await open(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    const { root, stage, host } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    area.place(
      e.session!.layout(0)!,
      AT_100,
      { client: { x: 420, y: 230 }, fx: 0.5, fy: 0.5 },
      false
    );
    // The slide center (100 + 320, 50 + 180) is under the anchor: no scroll.
    expect([host.scrollLeft, host.scrollTop]).toEqual([0, 0]);
    area.place(
      e.session!.layout(0)!,
      AT_100,
      { client: { x: 400, y: 200 }, fx: 0.5, fy: 0.5 },
      false
    );
    expect([host.scrollLeft, host.scrollTop]).toEqual([20, 30]);
    e.destroy();
  });

  test('a zoom anchors on the pointer, or on the view center, and only on a change', () => {
    const { root, stage, host } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    expect(area.anchor(1, null, false)).toBeNull(); // The first zoom: nothing to keep.
    expect(area.anchor(1, null, false)).toBeNull(); // The same zoom.
    expect(area.anchor(2, { x: 260, y: 140 }, false)).toEqual({
      client: { x: 260, y: 140 },
      fx: 0.25,
      fy: 0.25,
    });
    expect(area.anchor(1, null, false)).toEqual({
      client: { x: 500, y: 300 },
      fx: 0.625,
      fy: 0.6944444444444444,
    });
  });

  test('at the fit zoom, a zoom change centers the slide', () => {
    const { root, stage, host } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    expect(area.anchor(1, null, true)).toBeNull();
    expect(area.anchor(0.5, { x: 260, y: 140 }, true)).toBe('center');
  });

  test('at a scroll limit, the room shrinks only as far as the scroll can follow', async () => {
    const off = await open(shape({ id: 2, x: -2 * IN, y: IN, cx: 3 * IN, cy: IN }));
    const back = await open(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    const { root, stage, host, style, box } = fake({ left: 100, top: 50 });
    const area = new WorkArea(host, stage, root);
    area.place(off.session!.layout(0)!, AT_100, null, false);
    const room = 2 * 96 + 48 - 24;
    expect(host.scrollLeft).toBe(room);
    // The user scrolls to the far left, then the shape moves back inside (a drag or an undo).
    host.scrollLeft = 0;
    const left = box.left;
    area.place(back.session!.layout(0)!, AT_100, null, false);
    // The room stays, so the slide stays under the pointer.
    expect(style.get('--pptx-reach-x')).toBe(`${room}px`);
    expect([box.left, host.scrollLeft]).toEqual([left, 0]);
    // Scrolled 50 px in, the room gives up those 50 px.
    host.scrollLeft = 50;
    area.place(off.session!.layout(0)!, AT_100, null, false);
    area.place(back.session!.layout(0)!, AT_100, null, false);
    expect(style.get('--pptx-reach-x')).toBe(`${room - 50}px`);
    expect(host.scrollLeft).toBe(0);
    // The fit sets the room afresh and centers the slide.
    area.center();
    area.place(back.session!.layout(0)!, AT_100, null, true);
    expect([style.get('--pptx-reach-x'), host.scrollLeft]).toEqual(['0px', 0]);
    off.destroy();
    back.destroy();
  });

  test('padding gives way to a scroll bar that the room adds on the other axis', async () => {
    // Room on x only: the horizontal bar takes 16 px of height.
    const e = await open(shape({ id: 2, x: -2 * IN, y: IN, cx: 3 * IN, cy: IN }));
    const { root, stage, host, style, attrs } = fake({ left: 100, top: 50 }, { x: 16, y: 16 });
    const area = new WorkArea(host, stage, root);
    area.place(e.session!.layout(0)!, AT_100, null, false);
    expect(style.get('--pptx-reach-x')).toBe(`${2 * 96 + 48 - 24}px`);
    expect([style.get('--pptx-gap-x'), style.get('--pptx-gap-y')]).toEqual(['0px', '8px']);
    expect(attrs.has('data-bar-gap')).toBe(true);
    // The fit adds the gap back to the padding, so the slide keeps its size. No style sheet
    // applies to this fake, so the padding reads as the 24 px default plus the 8 px gap a side.
    expect(surfacePadding(root)).toEqual({ x: 48, y: 48 + 16 });
    // A slide with every shape inside: the room, the bar, and the gap go.
    const inside = await open(shape({ id: 2, x: IN, y: IN, cx: IN, cy: IN }));
    area.place(inside.session!.layout(0)!, AT_100, null, false);
    expect([style.get('--pptx-reach-x'), style.get('--pptx-gap-y')]).toEqual(['0px', '0px']);
    expect(attrs.has('data-bar-gap')).toBe(false);
    // The slide is back where it started.
    expect([host.scrollLeft, host.scrollTop]).toEqual([0, 0]);
    e.destroy();
    inside.destroy();
  });

  test('overlay scroll bars take no space, so nothing gives way', async () => {
    const e = await open(shape({ id: 2, x: -2 * IN, y: IN, cx: 3 * IN, cy: IN }));
    const { root, stage, host, style, attrs } = fake({ left: 100, top: 50 });
    new WorkArea(host, stage, root).place(e.session!.layout(0)!, AT_100, null, false);
    expect([style.get('--pptx-gap-x'), style.get('--pptx-gap-y')]).toEqual(['0px', '0px']);
    expect(attrs.has('data-bar-gap')).toBe(false);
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

  test('a shape moved off the slide widens the work area, and the fit takes it back', async () => {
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
    expect(room()).toEqual([`${Math.ceil(out + 48 - 24)}px`, '0px']);
    // The slide keeps its size: the fit zoom leaves the room out.
    expect(e.snapshot().zoom).toBe(fit);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    // The view stands at its scroll limit (no layout here): the room stays, so the slide does not
    // jump. The fit sets it afresh.
    expect(room()[0]).not.toBe('0px');
    e.setZoom('fit');
    expect(room()).toEqual(['0px', '0px']);
    e.destroy();
  });
});

describe('caretMark', () => {
  const at = (x: number) => ({ x1: x, y1: 100, x2: x, y2: 200, color: 'rgb(255 255 255)' });
  test('a caret in text on the slide takes the text color and no halo', () => {
    const mark = caretMark(doc, at(50), SLIDE, 9_525) as SVGElement;
    expect(mark.getAttribute('class')).toBe('pptx-surface__caret pptx-surface__caret--text');
    expect(mark.style.stroke).not.toBe('');
  });
  test('past the slide edge, the caret keeps the slide caret color and its halo', () => {
    const mark = caretMark(doc, at(-50), SLIDE, 9_525) as SVGElement;
    expect(mark.getAttribute('class')).toBe('pptx-surface__caret');
    expect(mark.style.stroke).toBe('');
    expect(withHalos([mark])).toHaveLength(2);
  });
});
