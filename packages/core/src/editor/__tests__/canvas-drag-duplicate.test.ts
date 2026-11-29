// Drag to duplicate: a move drag with the copy modifier (Option on macOS, Ctrl elsewhere)
// places copies and leaves the originals, in one transaction and one undo step. The modifier
// can change during the drag, Escape cancels, and Alt (Cmd on macOS) turns smart guides off.

import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { buildPptx, shape } from '../../../../../scripts/fixtures/builder.ts';
import { attr, elements, find, xmlPartOf, type Element } from '../../store/index.ts';
import { createPptxEditor, type PptxEditorInstance } from '../index.ts';
import { dragModifiers } from '../surface-drag.ts';
import { pressedShapes } from '../surface-drag-keys.ts';

const IN = 914_400;

// A DOM for this file only: the engine test run registers no global DOM.
const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

const tree = (e: PptxEditorInstance): Element =>
  find(xmlPartOf(e.session!.store.package, e.session!.info.slides[0].partName)!.root, 'p:spTree')!;
/** The node id of the first shape named `name`, at any depth. */
const idOf = (e: PptxEditorInstance, name: string): string => {
  const walk = (el: Element): string | undefined => {
    for (const c of elements(el)) {
      if (attr(find(c, 'p:cNvPr'), 'name') === name) return c.id;
      if (c.local === 'grpSp') {
        const inner = walk(c);
        if (inner) return inner;
      }
    }
    return undefined;
  };
  return walk(tree(e))!;
};

describe('drag to duplicate', () => {
  /** Two boxes A and B glued by a connector C, and the group G of two (`deck`) on slide 2. */
  function copyDeck(): Uint8Array {
    const cxn =
      '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="C"/><p:cNvCxnSpPr><a:stCxn id="2" idx="3"/>' +
      '<a:endCxn id="3" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>' +
      `<a:off x="${3 * IN}" y="${2.5 * IN}"/><a:ext cx="${2 * IN}" cy="0"/></a:xfrm>` +
      '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>';
    return buildPptx({
      slides: [
        {
          layout: 'blank',
          shapes:
            shape({ id: 2, name: 'A', x: IN, y: 2 * IN, cx: 2 * IN, cy: IN }) +
            shape({ id: 3, name: 'B', x: 5 * IN, y: 2 * IN, cx: 2 * IN, cy: IN }) +
            cxn +
            '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
            `<p:grpSpPr><a:xfrm><a:off x="${IN}" y="${5 * IN}"/><a:ext cx="${2 * IN}" cy="${IN}"/>` +
            `<a:chOff x="${IN}" y="${5 * IN}"/><a:chExt cx="${2 * IN}" cy="${IN}"/></a:xfrm></p:grpSpPr>` +
            shape({ id: 11, name: 'G1', x: IN, y: 5 * IN, cx: IN, cy: IN }) +
            shape({ id: 12, name: 'G2', x: 2 * IN, y: 5 * IN, cx: IN, cy: IN }) +
            '</p:grpSp>' +
            // R holds content the editor does not know: an extension of its own.
            shape({ id: 20, name: 'R', x: 9 * IN, y: IN, cx: IN, cy: IN }).replace(
              '</p:spPr>',
              '<a:extLst><a:ext uri="{6E3B4F1A-0000-4000-8000-000000000001}"><x:keep xmlns:x="urn:x-test" v="1"/></a:ext></a:extLst></p:spPr>'
            ),
        },
      ],
    });
  }

  type Mods = { altKey?: boolean; ctrlKey?: boolean; metaKey?: boolean; shiftKey?: boolean };

  /** Run `body` with `navigator.platform` set to `platform`, then put it back. */
  async function onPlatform(platform: string, body: () => Promise<void>): Promise<void> {
    const nav = globalThis.navigator;
    Object.defineProperty(nav, 'platform', { value: platform, configurable: true });
    try {
      await body();
    } finally {
      delete (nav as { platform?: string }).platform;
    }
  }

  async function attachedCopy() {
    const g = globalThis as { ResizeObserver?: unknown };
    g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
    const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
    expect((await e.load(copyDeck())).ok).toBe(true);
    const host = doc.createElement('div') as unknown as HTMLElement;
    doc.body.append(host as unknown as Node);
    e.attach(host);
    // happy-dom lays nothing out: without a zoom, the snap distance is off.
    e.setZoom(1);
    const root = host.querySelector('.pptx-surface') as HTMLElement;
    const stage = host.querySelector('.pptx-surface__stage') as HTMLElement;
    stage.getBoundingClientRect = () =>
      ({ left: 0, top: 0, right: 1280, bottom: 720, width: 1280, height: 720 }) as DOMRect;
    const width = e.session!.layout(0)!.slide.width;
    const px = (emu: number) => (emu / width) * 1280;
    const pointer = (type: string, target: EventTarget, x: number, y: number, mods: Mods) =>
      target.dispatchEvent(
        new win.MouseEvent(type, {
          clientX: px(x),
          clientY: px(y),
          button: 0,
          buttons: type === 'pointerup' ? 0 : 1,
          ...mods,
          bubbles: true,
          cancelable: true,
        }) as unknown as Event
      );
    const press = (x: number, y: number, mods: Mods = {}) =>
      pointer('pointerdown', stage, x, y, mods);
    const move = (x: number, y: number, mods: Mods = {}) => pointer('pointermove', doc, x, y, mods);
    const release = (x: number, y: number, mods: Mods = {}) =>
      pointer('pointerup', doc, x, y, mods);
    const key = (type: 'keydown' | 'keyup', k: string, mods: Mods = {}) =>
      doc.dispatchEvent(
        new win.KeyboardEvent(type, { key: k, ...mods, bubbles: true }) as unknown as Event
      );
    const top = () =>
      elements(tree(e)).filter((c) => c.local !== 'nvGrpSpPr' && c.local !== 'grpSpPr');
    const named = (name: string) => top().filter((c) => attr(find(c, 'p:cNvPr'), 'name') === name);
    const off = (el: Element) => {
      const o = find(el, 'a:off')!;
      return [Number(attr(o, 'x')) / IN, Number(attr(o, 'y')) / IN];
    };
    const painted = (id: string) =>
      host.querySelector(
        `.pptx-surface__slide [data-node-id="${id}"]`
      ) as globalThis.Element | null;
    const shown = (id: string) => host.querySelector(`[data-preview-of="${id}"]`);
    const cancel = () =>
      doc.dispatchEvent(new win.MouseEvent('pointercancel', { bubbles: true }) as unknown as Event);
    const guides = () =>
      host.querySelectorAll('.pptx-surface__overlay .pptx-surface__guide').length;
    return {
      e,
      host,
      root,
      press,
      move,
      release,
      key,
      top,
      named,
      off,
      painted,
      shown,
      cancel,
      guides,
    };
  }

  /** Every `p:cNvPr/@id` on the slide, at any depth. */
  const drawingIds = (e: PptxEditorInstance): string[] => {
    const out: string[] = [];
    const walk = (el: Element) => {
      for (const c of elements(el)) {
        if (c.local === 'cNvPr') out.push(attr(c, 'id')!);
        walk(c);
      }
    };
    walk(tree(e));
    return out;
  };

  test('Ctrl+drag on Windows and Linux drops a copy and leaves the original: one undo step', async () => {
    await onPlatform('Win32', async () => {
      const { e, root, press, move, release, named, off, painted, shown } = await attachedCopy();
      const r = idOf(e, 'R');
      const before = e.session!.store.package;
      press(9.5 * IN, 1.5 * IN, { ctrlKey: true });
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [r] });
      move(10 * IN, 2.5 * IN, { ctrlKey: true });
      move(10.5 * IN, 3.5 * IN, { ctrlKey: true });
      // A preview, not an edit: the original stays painted, the copy is painted over it, and
      // the surface shows the copy pointer.
      expect(e.session!.store.package).toBe(before);
      expect(painted(r)?.hasAttribute('display')).toBe(false);
      expect(shown(r)).not.toBeNull();
      expect(root.classList.contains('pptx-surface--copying')).toBe(true);
      release(10.5 * IN, 3.5 * IN, { ctrlKey: true });
      expect(root.classList.contains('pptx-surface--copying')).toBe(false);
      const [orig, copy] = named('R');
      expect(off(orig!)).toEqual([9, 1]);
      expect(off(copy!)).toEqual([10, 3]);
      // The copy is selected and has a new drawing id; every id on the slide is unique.
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [copy!.id] });
      const ids = drawingIds(e);
      expect(new Set(ids).size).toBe(ids.length);
      // One undo takes the copy away, with nothing left to undo; redo brings it back.
      expect(e.exec({ type: 'undo' }).ok).toBe(true);
      expect(named('R')).toHaveLength(1);
      expect(e.snapshot().canUndo).toBe(false);
      expect(e.exec({ type: 'redo' }).ok).toBe(true);
      expect(named('R').map(off)).toEqual([
        [9, 1],
        [10, 3],
      ]);
      // Save and reopen: both shapes keep their places and the unknown extension.
      const again = createPptxEditor({ fixedMeasurer: true, substitutes: false });
      expect((await again.load(e.save()!)).ok).toBe(true);
      const rs = elements(tree(again)).filter((c) => attr(find(c, 'p:cNvPr'), 'name') === 'R');
      expect(rs.map(off)).toEqual([
        [9, 1],
        [10, 3],
      ]);
      const keep = (el: Element): Element | undefined =>
        el.local === 'keep' ? el : elements(el).map(keep).find(Boolean);
      expect(rs.map((c) => keep(c) && attr(keep(c)!, 'v'))).toEqual(['1', '1']);
      again.destroy();
      e.destroy();
    });
  });

  test('Option+drag on macOS copies; Cmd+drag moves with smart guides off', async () => {
    await onPlatform('MacIntel', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      press(9.5 * IN, 1.5 * IN, { altKey: true });
      move(10.5 * IN, 3.5 * IN, { altKey: true });
      release(10.5 * IN, 3.5 * IN, { altKey: true });
      expect(named('R').map(off)).toEqual([
        [9, 1],
        [10, 3],
      ]);
      // Two px off the top of A: a plain drag snaps to it, a Cmd drag does not.
      const nudge = (2 * 9525) / IN;
      const r = named('R')[0]!.id;
      e.setSelection({ kind: 'shapes', nodeIds: [r] });
      press(9.5 * IN, 1.5 * IN);
      move(9.5 * IN, (2.5 + nudge) * IN);
      release(9.5 * IN, (2.5 + nudge) * IN);
      expect(off(named('R')[0]!)[1]).toBeCloseTo(2, 6);
      press(9.5 * IN, 2.5 * IN, { metaKey: true });
      move(9.5 * IN, (3.5 + nudge) * IN, { metaKey: true });
      release(9.5 * IN, (3.5 + nudge) * IN, { metaKey: true });
      expect(named('R')).toHaveLength(2);
      expect(off(named('R')[0]!)[1]).toBeCloseTo(3 + nudge, 6);
      // The Cmd press on the selected shape became a drag, so the shape stays selected.
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [r] });
      e.destroy();
    });
  });

  test('Alt+drag on Windows turns smart guides off and moves', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      const nudge = (2 * 9525) / IN;
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      press(9.5 * IN, 1.5 * IN, { altKey: true });
      move(9.5 * IN, (2.5 + nudge) * IN, { altKey: true });
      release(9.5 * IN, (2.5 + nudge) * IN, { altKey: true });
      expect(named('R')).toHaveLength(1);
      expect(off(named('R')[0]!)[1]).toBeCloseTo(2 + nudge, 6);
      e.destroy();
    });
  });

  test('the copy modifier can go down or up during the drag; the preview follows it', async () => {
    await onPlatform('Win32', async () => {
      const { e, root, press, move, release, key, named, off, painted } = await attachedCopy();
      const r = idOf(e, 'R');
      e.setSelection({ kind: 'shapes', nodeIds: [r] });
      press(9.5 * IN, 1.5 * IN);
      move(10.5 * IN, 3.5 * IN);
      expect(painted(r)?.getAttribute('display')).toBe('none');
      // Ctrl down with no pointer move: a copy now.
      key('keydown', 'Control', { ctrlKey: true });
      expect(painted(r)?.hasAttribute('display')).toBe(false);
      expect(root.classList.contains('pptx-surface--copying')).toBe(true);
      // Ctrl up again: a move.
      key('keyup', 'Control');
      expect(painted(r)?.getAttribute('display')).toBe('none');
      expect(root.classList.contains('pptx-surface--copying')).toBe(false);
      release(10.5 * IN, 3.5 * IN);
      expect(named('R').map(off)).toEqual([[10, 3]]);
      e.destroy();
    });
  });

  test('Escape cancels a copy drag: nothing is written', async () => {
    await onPlatform('Win32', async () => {
      const { e, root, press, move, release, key, named } = await attachedCopy();
      const before = e.session!.store.package;
      press(9.5 * IN, 1.5 * IN, { ctrlKey: true });
      move(10.5 * IN, 3.5 * IN, { ctrlKey: true });
      key('keydown', 'Escape', { ctrlKey: true });
      expect(root.classList.contains('pptx-surface--copying')).toBe(false);
      release(10.5 * IN, 3.5 * IN, { ctrlKey: true });
      expect(e.session!.store.package).toBe(before);
      expect(named('R')).toHaveLength(1);
      // The Ctrl+press added R; the canceled drag keeps it selected.
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      e.destroy();
    });
  });

  test('a multi-selection copies all; connectors stay glued to the copies', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      const [a, b, c] = ['A', 'B', 'C'].map((n) => idOf(e, n));
      e.setSelection({ kind: 'shapes', nodeIds: [a!, b!, c!] });
      // Ctrl+press on a selected shape keeps the selection: the drag copies all three.
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      move(2 * IN, 4 * IN, { ctrlKey: true });
      release(2 * IN, 4 * IN, { ctrlKey: true });
      const [a0, a1] = named('A');
      const [b0, b1] = named('B');
      const [c0, c1] = named('C');
      expect([a0, b0, c0].map((x) => off(x!))).toEqual([
        [1, 2],
        [5, 2],
        [3, 2.5],
      ]);
      expect([a1, b1, c1].map((x) => off(x!))).toEqual([
        [1, 3.5],
        [5, 3.5],
        [3, 4],
      ]);
      const idOfEl = (el: Element) => attr(find(el, 'p:cNvPr'), 'id');
      const glue = (el: Element) => ['a:stCxn', 'a:endCxn'].map((n) => attr(find(el, n)!, 'id'));
      // The copied connector glues to the copies; the original connector still to A and B.
      expect(glue(c1!)).toEqual([idOfEl(a1!), idOfEl(b1!)]);
      expect(glue(c0!)).toEqual(['2', '3']);
      expect(e.snapshot().selection).toEqual({
        kind: 'shapes',
        nodeIds: [a1!.id, b1!.id, c1!.id],
      });
      e.destroy();
    });
  });

  test('a copy of only the glued shapes leaves the connector on the originals', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      const c = named('C')[0]!;
      const before = off(c);
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'A')] });
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      move(2 * IN, 4 * IN, { ctrlKey: true });
      release(2 * IN, 4 * IN, { ctrlKey: true });
      expect(named('A')).toHaveLength(2);
      expect(named('C')).toHaveLength(1);
      expect(off(named('C')[0]!)).toEqual(before);
      e.destroy();
    });
  });

  test('a group copies whole, with new ids for the group and its children', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'G')] });
      press(1.5 * IN, 5.5 * IN, { ctrlKey: true });
      move(5.5 * IN, 5.5 * IN, { ctrlKey: true });
      release(5.5 * IN, 5.5 * IN, { ctrlKey: true });
      const [g0, g1] = named('G');
      expect(off(g0!)).toEqual([1, 5]);
      expect(off(g1!)).toEqual([5, 5]);
      expect(elements(g1!).filter((x) => x.local === 'sp')).toHaveLength(2);
      const ids = drawingIds(e);
      expect(new Set(ids).size).toBe(ids.length);
      e.destroy();
    });
  });

  test('a child of an entered group copies into the same group', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named } = await attachedCopy();
      const g = idOf(e, 'G');
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'G1')], group: g });
      press(1.5 * IN, 5.5 * IN, { ctrlKey: true });
      move(1.5 * IN, 6.5 * IN, { ctrlKey: true });
      release(1.5 * IN, 6.5 * IN, { ctrlKey: true });
      const group = named('G')[0]!;
      const kids = elements(group).filter((x) => x.local === 'sp');
      expect(kids).toHaveLength(3);
      const sel = e.snapshot().selection;
      expect(sel).toMatchObject({ kind: 'shapes', group: g });
      expect(kids.map((k) => k.id)).toContain(
        (sel as unknown as { nodeIds: string[] }).nodeIds[0]!
      );
      e.destroy();
    });
  });

  test('a Ctrl+click with no drag still takes a selected shape out', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, release } = await attachedCopy();
      const [a, b] = [idOf(e, 'A'), idOf(e, 'B')];
      e.setSelection({ kind: 'shapes', nodeIds: [a, b] });
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      // Until the release, the shape stays: the press can still become a drag.
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [a, b] });
      release(2 * IN, 2.5 * IN, { ctrlKey: true });
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
      expect(e.snapshot().canUndo).toBe(false);
      e.destroy();
    });
  });

  test('a shaky Ctrl+click is a click: no copy, no move, and the shape leaves the selection', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      const [a, b, r] = [idOf(e, 'A'), idOf(e, 'B'), idOf(e, 'R')];
      e.setSelection({ kind: 'shapes', nodeIds: [a, b] });
      // 3 screen px at 100 %: under the click distance of 4 px.
      const px3 = (3 * 9525) / IN;
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      move((2 + px3) * IN, 2.5 * IN, { ctrlKey: true });
      release((2 + px3) * IN, 2.5 * IN, { ctrlKey: true });
      expect(named('A').map(off)).toEqual([[1, 2]]);
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
      expect(e.snapshot().canUndo).toBe(false);
      // A Ctrl+press on a shape that was not selected adds it; a 3 px wobble places no copy.
      press(9.5 * IN, 1.5 * IN, { ctrlKey: true });
      move((9.5 + px3) * IN, 1.5 * IN, { ctrlKey: true });
      release((9.5 + px3) * IN, 1.5 * IN, { ctrlKey: true });
      expect(named('R').map(off)).toEqual([[9, 1]]);
      expect(named('B').map(off)).toEqual([[5, 2]]);
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b, r] });
      // A diagonal wobble of 2.5 px on each axis is a click too: Shift+click takes R out.
      const d = (2.5 * 9525) / IN;
      press(9.5 * IN, 1.5 * IN, { shiftKey: true });
      move((9.5 + d) * IN, (1.5 + d) * IN, { shiftKey: true });
      release((9.5 + d) * IN, (1.5 + d) * IN, { shiftKey: true });
      expect(named('R').map(off)).toEqual([[9, 1]]);
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
      expect(e.snapshot().canUndo).toBe(false);
      e.destroy();
    });
  });

  test('Ctrl+Shift+drag from a selected shape copies along one axis', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      const mods = { ctrlKey: true, shiftKey: true };
      press(9.5 * IN, 1.5 * IN, mods);
      move(9.7 * IN, 3.5 * IN, mods);
      release(9.7 * IN, 3.5 * IN, mods);
      expect(named('R').map(off)).toEqual([
        [9, 1],
        [9, 3],
      ]);
      e.destroy();
    });
  });

  test('a Shift+click with no drag still takes a selected shape out', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, release } = await attachedCopy();
      const [a, b] = [idOf(e, 'A'), idOf(e, 'B')];
      e.setSelection({ kind: 'shapes', nodeIds: [a, b] });
      press(2 * IN, 2.5 * IN, { shiftKey: true });
      release(2 * IN, 2.5 * IN, { shiftKey: true });
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
      e.destroy();
    });
  });

  test('Ctrl+drag from just outside the selected shape copies it', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      // 3 px above the top edge, in the border band outside the box.
      const above = 1 - (3 * 9525) / IN;
      press(9.5 * IN, above * IN, { ctrlKey: true });
      move(9.5 * IN, (above + 2) * IN, { ctrlKey: true });
      release(9.5 * IN, (above + 2) * IN, { ctrlKey: true });
      expect(named('R').map(off)).toEqual([
        [9, 1],
        [9, 3],
      ]);
      e.destroy();
    });
  });

  test('a Shift or Ctrl+click on a shape in the border band of the selected one adds it', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, release } = await attachedCopy();
      const [a, b] = [idOf(e, 'A'), idOf(e, 'C')];
      // The connector C starts on A's right edge: 3 px past it, the press is on C and in A's band.
      const past = 3 + (3 * 9525) / IN;
      for (const mods of [{ shiftKey: true }, { ctrlKey: true }]) {
        e.setSelection({ kind: 'shapes', nodeIds: [a] });
        press(past * IN, 2.5 * IN, mods);
        release(past * IN, 2.5 * IN, mods);
        expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [a, b] });
      }
      e.destroy();
    });
  });

  test('Escape or a canceled pointer after a Ctrl+press keeps the shape selected', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, release, key, cancel } = await attachedCopy();
      const [a, b] = [idOf(e, 'A'), idOf(e, 'B')];
      e.setSelection({ kind: 'shapes', nodeIds: [a, b] });
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      key('keydown', 'Escape', { ctrlKey: true });
      release(2 * IN, 2.5 * IN, { ctrlKey: true });
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [a, b] });
      press(2 * IN, 2.5 * IN, { ctrlKey: true });
      cancel();
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [a, b] });
      e.destroy();
    });
  });

  test('a copy snaps to its original, which stays', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off, guides } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      // Straight down, 2 px to the right: the copy's left edge snaps to the original's.
      const px2 = (2 * 9525) / IN;
      press(9.5 * IN, 1.5 * IN, { ctrlKey: true });
      move((9.5 + px2) * IN, 3.5 * IN, { ctrlKey: true });
      expect(guides()).toBeGreaterThan(0);
      release((9.5 + px2) * IN, 3.5 * IN, { ctrlKey: true });
      expect(named('R').map(off)).toEqual([
        [9, 1],
        [9, 3],
      ]);
      e.destroy();
    });
  });

  test('Option on macOS: a shaky press on a selected shape moves nothing', async () => {
    await onPlatform('MacIntel', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      const px3 = (3 * 9525) / IN;
      press(9.5 * IN, 1.5 * IN, { altKey: true });
      move((9.5 + px3) * IN, 1.5 * IN, { altKey: true });
      release((9.5 + px3) * IN, 1.5 * IN, { altKey: true });
      expect(named('R').map(off)).toEqual([[9, 1]]);
      expect(e.snapshot().canUndo).toBe(false);
      e.destroy();
    });
  });

  test('a copy drag that comes back to its original writes nothing', async () => {
    await onPlatform('Win32', async () => {
      const { e, press, move, release, named, off } = await attachedCopy();
      e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'R')] });
      const px3 = (3 * 9525) / IN;
      const mods = { ctrlKey: true };
      press(9.5 * IN, 1.5 * IN, mods);
      move(9.5 * IN, 3.5 * IN, mods);
      // Back to 3 px from the start: the copy snaps onto the original, so nothing is copied.
      move((9.5 + px3) * IN, 1.5 * IN, mods);
      release((9.5 + px3) * IN, 1.5 * IN, mods);
      expect(named('R').map(off)).toEqual([[9, 1]]);
      expect(e.snapshot().canUndo).toBe(false);
      e.destroy();
    });
  });

  test('the duplicate command refuses boxes for shapes outside the selection', async () => {
    const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
    expect((await e.load(copyDeck())).ok).toBe(true);
    const [a, b] = [idOf(e, 'A'), idOf(e, 'B')];
    e.setSelection({ kind: 'shapes', nodeIds: [a] });
    const box = { x: 0, y: 0, cx: IN, cy: IN, rot: 0 };
    expect(e.exec({ type: 'duplicate', items: [{ nodeId: b, ...box }] }).ok).toBe(false);
    expect(e.exec({ type: 'duplicate', items: [{ nodeId: a, ...box, x: Number.NaN }] }).ok).toBe(
      false
    );
    // Every copy needs one box: none, or two for one shape, is refused.
    expect(e.exec({ type: 'duplicate', items: [] }).ok).toBe(false);
    const two = [
      { nodeId: a, ...box },
      { nodeId: a, ...box },
    ];
    expect(e.exec({ type: 'duplicate', items: two }).ok).toBe(false);
    e.setSelection({ kind: 'shapes', nodeIds: [a, b] });
    expect(e.exec({ type: 'duplicate', items: [{ nodeId: a, ...box }] }).ok).toBe(false);
    expect(e.snapshot().canUndo).toBe(false);
    e.setSelection({ kind: 'shapes', nodeIds: [a] });
    expect(e.exec({ type: 'duplicate', items: [{ nodeId: a, ...box }] }).ok).toBe(true);
    e.destroy();
  });
});

describe('dragModifiers', () => {
  const keys = { altKey: false, ctrlKey: false, metaKey: false, shiftKey: false };
  test('Option copies and Cmd frees on macOS; Ctrl copies and Alt frees elsewhere', () => {
    expect(dragModifiers({ ...keys, altKey: true }, true)).toEqual({ copy: true, free: false });
    expect(dragModifiers({ ...keys, metaKey: true }, true)).toEqual({ copy: false, free: true });
    expect(dragModifiers({ ...keys, ctrlKey: true }, true)).toEqual({ copy: false, free: false });
    expect(dragModifiers({ ...keys, ctrlKey: true }, false)).toEqual({ copy: true, free: false });
    expect(dragModifiers({ ...keys, altKey: true }, false)).toEqual({ copy: false, free: true });
    expect(dragModifiers({ ...keys, metaKey: true }, false)).toEqual({ copy: false, free: false });
  });
});

describe('pressedShapes', () => {
  test('a modifier press toggles a shape, unless the press keeps it until the release', () => {
    expect(pressedShapes(['a'], 'b', true, false)).toEqual(['a', 'b']);
    expect(pressedShapes(['a', 'b'], 'b', true, false)).toEqual(['a']);
    expect(pressedShapes(['a', 'b'], 'b', true, true)).toEqual(['a', 'b']);
    expect(pressedShapes(['a', 'b'], 'b', false, false)).toEqual(['a', 'b']);
    expect(pressedShapes(['a'], 'b', false, false)).toEqual(['b']);
  });
});
