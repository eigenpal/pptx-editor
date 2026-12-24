// The slide canvas: Tab through the shapes, redo that keeps the caret, a press on the first
// glyphs of a text box with no inset, the caret kept in view, the IME input on the caret,
// shapes outside the slide, the wheel zoom step and the one zoom range, the table context menu,
// and the triple-click paragraph.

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
import { attr, elements, find, textOf, xmlPartOf, type Element } from '../../store/index.ts';
import type { EditorSelection } from '../../contracts/index.ts';
import { createPptxEditor, type PptxEditorInstance } from '../index.ts';
import { CANVAS_CONTEXT_MENUS, canvasMenuKind } from '../chrome-menus.ts';
import { canvasMenuLabelKey } from '../menu-arrangement.ts';
import { contextMenuSelection } from '../surface-context-menu.ts';
import { caretAt } from '../surface-geometry.ts';
import { itemById } from '../surface.ts';
import { slideCenter } from '../../automation/commands/placement.ts';
import { onBorder, onGlyph } from '../surface-hit.ts';
import { scrollBoxIntoView } from '../surface-view.ts';
import { shapeKeyAction, tabSelection } from '../shape-keys.ts';
import { editNoticeTone, elementKindLabelKey } from '../canvas-support.ts';
import {
  ZOOM_MAX,
  ZOOM_MIN,
  clampZoom,
  wheelZoomFactor,
  zoomKeyAction,
  zoomLimitReason,
  zoomStep,
} from '../zoom.ts';

const IN = 914_400;
const NO_INSET =
  '<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></a:bodyPr>';

/** Two loose shapes (one text box with no inset), a group of two, and a 2 × 2 table. */
function deck(): Uint8Array {
  const group =
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="914400" y="4572000"/><a:ext cx="1828800" cy="914400"/>' +
    '<a:chOff x="914400" y="4572000"/><a:chExt cx="1828800" cy="914400"/></a:xfrm></p:grpSpPr>' +
    shape({
      id: 11,
      name: 'G1',
      x: IN,
      y: 5 * IN,
      cx: IN,
      cy: IN,
      bodyPr: NO_INSET,
      text: para(run('Alpha beta')),
    }) +
    shape({ id: 12, name: 'G2', x: 2 * IN, y: 5 * IN, cx: IN, cy: IN }) +
    '</p:grpSp>';
  return buildPptx({
    slides: [
      {
        shapes:
          shape({
            id: 2,
            name: 'T',
            x: IN,
            y: IN,
            cx: 6 * IN,
            cy: IN,
            bodyPr: NO_INSET,
            text: para(run('Hello world')) + para(run('Second line')),
          }) +
          shape({ id: 3, name: 'B', x: 8 * IN, y: IN, cx: IN, cy: IN }) +
          group +
          table({
            id: 4,
            x: 6 * IN,
            y: 4 * IN,
            cx: 2 * IN,
            cy: 2 * 370_840,
            columns: [IN, IN],
            tblPr: '<a:tblPr/>',
            rows: [0, 1]
              .map((r) => `<a:tr h="370840">${cell(`r${r}a`)}${cell(`r${r}b`)}</a:tr>`)
              .join(''),
          }),
      },
    ],
  });
}

async function open(): Promise<PptxEditorInstance> {
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  expect((await e.load(deck())).ok).toBe(true);
  return e;
}

const rootOf = (e: PptxEditorInstance): Element =>
  xmlPartOf(e.session!.store.package, e.session!.info.slides[0].partName)!.root;
const tree = (e: PptxEditorInstance): Element => find(rootOf(e), 'p:spTree')!;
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
const tableId = (e: PptxEditorInstance): string =>
  elements(tree(e)).find((c) => c.local === 'graphicFrame')!.id;
const textItem = (e: PptxEditorInstance) => {
  const item = e.session!.layout(0)!.items.find((i) => i.element.nodeId === idOf(e, 'T'))!;
  if (item.kind !== 'shape') throw new Error('no shape');
  return item;
};
const caret = (paragraph: number, offset: number) => ({ paragraph, offset });

describe('Tab through the shapes', () => {
  test('Tab steps in z-order from no selection; past the last shape it leaves the slide', async () => {
    const e = await open();
    const layout = e.session!.layout(0);
    const order = ['T', 'B', 'G', '4'].map((n) => (n === '4' ? tableId(e) : idOf(e, n)));
    let sel: EditorSelection = { kind: 'none' };
    const seen: string[] = [];
    for (;;) {
      const next = tabSelection(layout, sel as Extract<EditorSelection, { kind: 'none' }>, false);
      if (!next) break;
      expect(next.kind).toBe('shapes');
      if (next.kind !== 'shapes') break;
      seen.push(next.nodeIds[0]);
      sel = next;
    }
    expect(seen).toEqual(order);
    // Shift+Tab from no selection starts at the frontmost shape.
    expect(tabSelection(layout, { kind: 'none' }, true)).toEqual({
      kind: 'shapes',
      nodeIds: [order[3]],
    });
    // Shift+Tab on the first shape leaves.
    expect(tabSelection(layout, { kind: 'shapes', nodeIds: [order[0]] }, true)).toBeNull();
    e.destroy();
  });

  test('inside an entered group, Tab cycles through its children', async () => {
    const e = await open();
    const layout = e.session!.layout(0);
    const [g, g1, g2] = ['G', 'G1', 'G2'].map((n) => idOf(e, n));
    const inGroup = { kind: 'shapes' as const, nodeIds: [g1], group: g };
    expect(tabSelection(layout, inGroup, false)).toEqual({ ...inGroup, nodeIds: [g2] });
    expect(tabSelection(layout, { ...inGroup, nodeIds: [g2] }, false)).toEqual(inGroup);
    expect(tabSelection(layout, inGroup, true)).toEqual({ ...inGroup, nodeIds: [g2] });
    e.destroy();
  });

  test('Ctrl+Tab and Alt+Tab are not ours, and a slide with no shapes lets Tab go', () => {
    const none = { kind: 'none' } as const;
    expect(shapeKeyAction('Tab', { shift: false, mod: true }, none, undefined, 'edit')).toBe(null);
    expect(
      shapeKeyAction('Tab', { shift: false, mod: false, alt: true }, none, undefined, 'edit')
    ).toBe(null);
    expect(shapeKeyAction('Tab', { shift: false, mod: false }, none, undefined, 'edit')).toEqual({
      kind: 'leave',
    });
    expect(shapeKeyAction('Delete', { shift: false, mod: false }, none, undefined, 'edit')).toBe(
      null
    );
  });
});

describe('redo keeps the caret', () => {
  test('type, Enter, type, Backspace; undo twice; redo restores a caret that types', async () => {
    const e = await open();
    const id = idOf(e, 'T');
    e.setSelection({ kind: 'text', nodeId: id, anchor: caret(0, 0), focus: caret(0, 0) });
    for (const ch of 'Big ') expect(e.input('text', ch).ok).toBe(true);
    expect(e.input('paragraph').ok).toBe(true);
    for (const ch of 'xy') expect(e.input('text', ch).ok).toBe(true);
    expect(e.input('deleteBackward').ok).toBe(true);
    // The typing with its Enter is one step, and the delete is another.
    for (let i = 0; i < 2; i += 1) expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(e.snapshot().canUndo).toBe(false);
    expect(textOf(find(find(tree(e), 'p:sp')!, 'p:txBody'))).toBe('Hello worldSecond line');
    expect(e.exec({ type: 'redo' }).ok).toBe(true);
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: id,
      anchor: caret(1, 2),
      focus: caret(1, 2),
    });
    expect(e.input('text', 'Q').ok).toBe(true);
    e.destroy();
  });

  test('text typed over a selection is one undo step with the replace', async () => {
    const e = await open();
    const id = idOf(e, 'T');
    const body = () => textOf(find(find(tree(e), 'p:sp')!, 'p:txBody'));
    e.setSelection({ kind: 'text', nodeId: id, anchor: caret(0, 0), focus: caret(0, 5) });
    for (const ch of ' Zx') expect(e.input('text', ch).ok).toBe(true);
    expect(body()).toBe(' Zx worldSecond line');
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(body()).toBe('Hello worldSecond line');
    expect(e.exec({ type: 'redo' }).ok).toBe(true);
    expect(body()).toBe(' Zx worldSecond line');
    // A second replace after the burst is a step of its own.
    e.setSelection({ kind: 'text', nodeId: id, anchor: caret(0, 1), focus: caret(0, 3) });
    expect(e.input('text', 'Q').ok).toBe(true);
    expect(body()).toBe(' Q worldSecond line');
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(body()).toBe(' Zx worldSecond line');
    e.destroy();
  });
});

describe('zoom', () => {
  test('one wheel notch is 10 %; a trackpad pinch moves smoothly; a big delta is one notch', () => {
    expect(wheelZoomFactor(-100, 0)).toBeCloseTo(1.1, 6);
    expect(wheelZoomFactor(100, 0)).toBeCloseTo(1 / 1.1, 6);
    expect(wheelZoomFactor(-3, 1)).toBeCloseTo(1.1, 2);
    expect(wheelZoomFactor(-1000, 0)).toBeCloseTo(1.1, 6);
    const pinch = wheelZoomFactor(-4, 0);
    expect(pinch).toBeGreaterThan(1);
    expect(pinch).toBeLessThan(1.01);
  });

  test('the buttons, keys, and setZoom share one range, and the buttons stop at its ends', async () => {
    expect(clampZoom(9)).toBe(ZOOM_MAX);
    expect(clampZoom(0.01)).toBe(ZOOM_MIN);
    expect(zoomStep(3, 1)).toBe(ZOOM_MAX);
    expect(zoomStep(ZOOM_MAX, 1)).toBeNull();
    expect(zoomStep(0.25, -1)).toBe(ZOOM_MIN);
    expect(zoomLimitReason(ZOOM_MAX, 1)).toBe('disabled.zoomMax');
    expect(zoomLimitReason(ZOOM_MIN, -1)).toBe('disabled.zoomMin');
    expect(zoomLimitReason(1, 1)).toBeNull();
    expect(zoomKeyAction('=', true)).toBe(1.25);
    expect(zoomKeyAction('0', true)).toBe('fit');
    expect(zoomKeyAction('=', false)).toBeNull();
    const e = await open();
    e.setZoom(8);
    expect(e.snapshot().zoom).toBe(ZOOM_MAX);
    e.destroy();
  });
});

describe('the table context menu', () => {
  test('a caret in a cell or a cell range opens the table menu with row and column rows', () => {
    const cellCaret: EditorSelection = {
      kind: 'text',
      nodeId: 'f',
      cell: { row: 0, column: 0 },
      anchor: caret(0, 0),
      focus: caret(0, 0),
    };
    expect(canvasMenuKind({ selection: cellCaret })).toBe('table');
    expect(
      canvasMenuKind({
        selection: {
          kind: 'cells',
          nodeId: 'f',
          anchor: { row: 0, column: 0 },
          focus: { row: 1, column: 1 },
        },
      })
    ).toBe('table');
    expect(canvasMenuLabelKey('table')).toBe('contextMenu.tableLabel');
    const rows = CANVAS_CONTEXT_MENUS.table.flatMap((r) =>
      r.kind === 'item'
        ? [r.value ? `${r.slot}.${r.value}` : r.slot]
        : r.kind === 'submenu'
          ? r.items.map((i) =>
              i.kind === 'item' ? (i.value ? `${i.slot}.${i.value}` : i.slot) : ''
            )
          : []
    );
    for (const slot of [
      'table.insertRowAbove',
      'table.insertRowBelow',
      'table.insertColumnLeft',
      'table.insertColumnRight',
      'table.delete.rows',
      'table.delete.columns',
      'table.delete.table',
      'table.mergeCells',
      'table.splitCell.cols2',
      'table.select.table',
      'table.select.row',
      'table.select.column',
    ])
      expect(rows).toContain(slot);
  });

  test('a right-click on a table cell places the caret there; a range or a selected table stays', () => {
    const at: Extract<EditorSelection, { kind: 'text' }> = {
      kind: 'text',
      nodeId: 'f',
      cell: { row: 1, column: 0 },
      anchor: caret(0, 1),
      focus: caret(0, 1),
    };
    expect(contextMenuSelection({ kind: 'none' }, 'f', undefined, at)).toEqual(at);
    // A table selected as an object keeps that selection: its menu is the object menu.
    expect(contextMenuSelection({ kind: 'shapes', nodeIds: ['f'] }, 'f', undefined, at)).toBeNull();
    expect(canvasMenuKind({ selection: { kind: 'shapes', nodeIds: ['f'] } })).toBe('shapes');
    // Another shape selected: the cell under the pointer gets the caret.
    expect(contextMenuSelection({ kind: 'shapes', nodeIds: ['g'] }, 'f', undefined, at)).toEqual(
      at
    );
    expect(contextMenuSelection(at, 'f', undefined, { ...at, anchor: caret(0, 0) })).toBeNull();
    const range: EditorSelection = {
      kind: 'cells',
      nodeId: 'f',
      anchor: { row: 0, column: 0 },
      focus: { row: 1, column: 1 },
    };
    expect(contextMenuSelection(range, 'f', undefined, at)).toBeNull();
  });

  test('a right-click in edited text outside the selection puts the caret at the click', () => {
    const text = (from: number, to: number, cell?: { row: number; column: number }) =>
      ({
        kind: 'text',
        nodeId: 's',
        ...(cell ? { cell } : {}),
        anchor: caret(0, from),
        focus: caret(0, to),
      }) as Extract<EditorSelection, { kind: 'text' }>;
    // Inside the selection, or on its edge: the selection stays, so the menu acts on it.
    expect(contextMenuSelection(text(2, 6), 's', undefined, text(4, 4))).toBeNull();
    expect(contextMenuSelection(text(6, 2), 's', undefined, text(6, 6))).toBeNull();
    // Outside it, or away from a caret: the caret goes to the click.
    expect(contextMenuSelection(text(2, 6), 's', undefined, text(9, 9))).toEqual(text(9, 9));
    expect(contextMenuSelection(text(3, 3), 's', undefined, text(0, 0))).toEqual(text(0, 0));
    // In a table cell, the same.
    const cell = { row: 0, column: 1 };
    expect(contextMenuSelection(text(2, 6, cell), 's', undefined, text(3, 3, cell))).toBeNull();
    expect(contextMenuSelection(text(2, 6, cell), 's', undefined, text(8, 8, cell))).toEqual(
      text(8, 8, cell)
    );
    // A shape that is not being edited becomes the selection, as before.
    expect(contextMenuSelection({ kind: 'none' }, 's', undefined, text(1, 1))).toEqual({
      kind: 'shapes',
      nodeIds: ['s'],
    });
  });

  test('the Format panel calls a table a table, and a refusal in view mode is information', () => {
    const geometry = { kind: 'graphicFrame' as const, nodeId: 'f' };
    expect(elementKindLabelKey(geometry, null)).toBe('panel.format.elementKind.graphicFrame');
    expect(elementKindLabelKey(geometry, { nodeId: 'f' } as never)).toBe(
      'panel.format.elementKind.table'
    );
    expect(editNoticeTone({ reason: 'disabled.viewing' })).toBe('info');
    expect(editNoticeTone({ reason: 'errors.unsupported' })).toBe('error');
  });
});

describe('text hits', () => {
  test('a point on the first glyph of a box with no inset is text, not the border band', async () => {
    const e = await open();
    const item = textItem(e);
    const c = caretAt(item, caret(0, 0))!;
    // Inside the 8 px band at zoom 1 (76 200 EMU), a quarter of the way into the first glyph.
    const next = caretAt(item, caret(0, 1))!;
    const p = { x: (c.x1 * 3 + next.x1) / 4, y: (c.y1 + c.y2) / 2 };
    expect(p.x - IN).toBeLessThan(76_200);
    expect(onGlyph(item, p)).toBe(true);
    expect(onBorder(item, p, 1)).toBe(false);
    // Left of the text, in the band, the press still moves the box.
    expect(onBorder(item, { x: IN - 20_000, y: p.y }, 1)).toBe(true);
    e.destroy();
  });
});

describe('the view', () => {
  test('a caret box outside the scroller scrolls in by the least distance', () => {
    const scroller = {
      scrollLeft: 100,
      scrollTop: 100,
      getBoundingClientRect: () => ({
        left: 0,
        top: 0,
        right: 400,
        bottom: 300,
        width: 400,
        height: 300,
      }),
    } as unknown as HTMLElement;
    scrollBoxIntoView(scroller, { left: 500, right: 501, top: 10, bottom: 30 }, 32);
    expect(scroller.scrollLeft).toBe(100 + 501 - (400 - 32));
    expect(scroller.scrollTop).toBe(100 - (32 - 10));
    scrollBoxIntoView(scroller, { left: 50, right: 51, top: 100, bottom: 120 }, 32);
    expect([scroller.scrollLeft, scroller.scrollTop]).toEqual([233, 78]);
  });
});

// A DOM for this file only: the engine test run registers no global DOM.
const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

describe('the surface', () => {
  /** Attach the editor; happy-dom lays nothing out, so the stage is 1280 px wide. */
  async function attached() {
    const g = globalThis as { ResizeObserver?: unknown };
    g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
    const e = await open();
    const host = doc.createElement('div') as unknown as HTMLElement;
    doc.body.append(host as unknown as Node);
    e.attach(host);
    const root = host.querySelector('.pptx-surface') as HTMLElement;
    const stage = host.querySelector('.pptx-surface__stage') as HTMLElement;
    stage.getBoundingClientRect = () =>
      ({ left: 0, top: 0, right: 1280, bottom: 720, width: 1280, height: 720 }) as DOMRect;
    const input = host.querySelector('textarea') as HTMLTextAreaElement;
    const width = e.session!.layout(0)!.slide.width;
    const px = (emu: number) => (emu / width) * 1280;
    const key = (target: HTMLElement, k: string, shiftKey = false): boolean => {
      const ev = new win.KeyboardEvent('keydown', {
        key: k,
        shiftKey,
        bubbles: true,
        cancelable: true,
      });
      target.dispatchEvent(ev as unknown as Event);
      return ev.defaultPrevented;
    };
    const press = (
      x: number,
      y: number,
      mods: { shiftKey?: boolean; metaKey?: boolean; ctrlKey?: boolean } = {}
    ) =>
      stage.dispatchEvent(
        new win.MouseEvent('pointerdown', {
          clientX: px(x),
          clientY: px(y),
          button: 0,
          ...mods,
          bubbles: true,
          cancelable: true,
        }) as unknown as Event
      );
    const release = () =>
      doc.dispatchEvent(new win.MouseEvent('pointerup', { bubbles: true }) as unknown as Event);
    const move = (x: number, y: number) =>
      doc.dispatchEvent(
        new win.MouseEvent('pointermove', {
          clientX: px(x),
          clientY: px(y),
          bubbles: true,
        }) as unknown as Event
      );
    const dblclick = (x: number, y: number) =>
      stage.dispatchEvent(
        new win.MouseEvent('dblclick', {
          clientX: px(x),
          clientY: px(y),
          bubbles: true,
        }) as unknown as Event
      );
    return { e, host, root, stage, input, px, key, press, release, move, dblclick };
  }

  test('Tab on the slide selects shapes in turn; past the last one it lets the key go', async () => {
    const { e, root, key } = await attached();
    expect(key(root, 'Tab')).toBe(true);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [idOf(e, 'T')] });
    expect(root.querySelector('[aria-live]')?.textContent).toBe('canvas.shapeSelected');
    expect(key(root, 'Tab')).toBe(true);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [idOf(e, 'B')] });
    expect(key(root, 'Tab', true)).toBe(true);
    // Enter on a selected text shape starts text editing; Escape returns to the shape.
    expect(key(root, 'Enter')).toBe(true);
    expect(e.snapshot().selection.kind).toBe('text');
    e.setSelection({ kind: 'shapes', nodeIds: [tableId(e)] });
    expect(key(root, 'Tab')).toBe(false);
    expect(e.snapshot().selection).toEqual({ kind: 'none' });
    // Escape clears a selection.
    e.setSelection({ kind: 'shapes', nodeIds: [idOf(e, 'B')] });
    expect(key(root, 'Escape')).toBe(true);
    expect(e.snapshot().selection).toEqual({ kind: 'none' });
    e.destroy();
  });

  test('a press on the first glyph of a text box being edited places the caret', async () => {
    const { e, press, release } = await attached();
    const id = idOf(e, 'T');
    e.setSelection({ kind: 'text', nodeId: id, anchor: caret(1, 3), focus: caret(1, 3) });
    const item = textItem(e);
    const c = caretAt(item, caret(0, 0))!;
    const next = caretAt(item, caret(0, 1))!;
    press((c.x1 * 3 + next.x1) / 4, (c.y1 + c.y2) / 2);
    release();
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: id,
      anchor: caret(0, 0),
      focus: caret(0, 0),
    });
    e.destroy();
  });

  test('a drag from the text of one shape in a multiple selection moves all shapes', async () => {
    const { e, press, move, release } = await attached();
    // happy-dom lays out a small slide, where a smart guide would snap the half inch back.
    e.exec({ type: 'toggleSmartGuides' });
    const ids = [idOf(e, 'T'), idOf(e, 'B')];
    const xOf = (id: string) =>
      e.session!.layout(0)!.items.find((i) => i.element.nodeId === id)!.element.xfrm.x;
    const before = ids.map(xOf);
    e.setSelection({ kind: 'shapes', nodeIds: ids });
    // A press on the text of T, which places the caret when T is the only selected shape.
    const c = caretAt(textItem(e), caret(0, 3))!;
    const y = (c.y1 + c.y2) / 2;
    press(c.x1, y);
    move(c.x1 + IN / 2, y);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: ids });
    expect(ids.map(xOf)).toEqual(before.map((x) => x + IN / 2));
    // A click with no drag keeps the selection.
    press(c.x1 + IN / 2, y);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: ids });
    e.destroy();
  });

  test('a double-click on the text of one shape in a multiple selection edits that text', async () => {
    const { e, press, release, dblclick } = await attached();
    const id = idOf(e, 'T');
    e.setSelection({ kind: 'shapes', nodeIds: [id, idOf(e, 'B')] });
    const c = caretAt(textItem(e), caret(1, 3))!;
    const y = (c.y1 + c.y2) / 2;
    press(c.x1, y);
    release();
    press(c.x1, y);
    release();
    dblclick(c.x1, y);
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: id,
      anchor: caret(1, 0),
      focus: caret(1, 6),
    });
    // The third press selects the paragraph.
    press(c.x1, y);
    release();
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(1, 0), focus: caret(1, 11) });
    e.destroy();
  });

  test('the format painter and a viewer keep a press on the text of a multiple selection', async () => {
    const { e, press, release, move } = await attached();
    const ids = [idOf(e, 'T'), idOf(e, 'B')];
    const c = caretAt(textItem(e), caret(0, 3))!;
    const y = (c.y1 + c.y2) / 2;
    // The format painter paints the word under the pointer, not every selected shape.
    e.setSelection({ kind: 'shapes', nodeIds: [ids[1]] });
    expect(e.exec({ type: 'toggleFormatPainter' }).ok).toBe(true);
    e.setSelection({ kind: 'shapes', nodeIds: ids });
    press(c.x1, y);
    expect(e.snapshot().selection).toMatchObject({ kind: 'text', nodeId: ids[0] });
    release();
    expect(e.snapshot().formatPainter).toBe('off');
    // A viewer's press on linked text places the caret there, and a drag moves nothing.
    e.setSelection({ kind: 'text', nodeId: ids[0], anchor: caret(0, 0), focus: caret(0, 5) });
    expect(e.exec({ type: 'setLink', url: 'https://example.test/' }).ok).toBe(true);
    e.setMode('view');
    e.setSelection({ kind: 'shapes', nodeIds: ids });
    const xfrm = textItem(e).element.xfrm;
    press(c.x1, y);
    move(c.x1 + IN / 2, y);
    release();
    expect(e.snapshot().selection).toMatchObject({ kind: 'text', nodeId: ids[0] });
    expect(textItem(e).element.xfrm).toEqual(xfrm);
    e.destroy();
  });

  test('a multiple selection moves from a child text in a group and from a table cell', async () => {
    const { e, root, key, press, move, release } = await attached();
    e.exec({ type: 'toggleSmartGuides' });
    const xOf = (id: string) => itemById(e.session!.layout(0), id)!.matrix[4];
    // Two children of an entered group: a drag from the text of one moves both.
    const [g, g1, g2] = ['G', 'G1', 'G2'].map((n) => idOf(e, n));
    e.setSelection({ kind: 'shapes', nodeIds: [g1, g2], group: g });
    const c = caretAt(itemById(e.session!.layout(0), g1)!, caret(0, 3))!;
    const y = (c.y1 + c.y2) / 2;
    const inGroup = [g1, g2].map(xOf);
    press(c.x1, y);
    move(c.x1 + IN / 2, y);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [g1, g2], group: g });
    expect([g1, g2].map(xOf)).toEqual(inGroup.map((x) => x + IN / 2));
    // A text box and a table: Escape during a drag from a cell writes nothing.
    const ids = [idOf(e, 'T'), tableId(e)];
    e.setSelection({ kind: 'shapes', nodeIds: ids });
    const before = ids.map(xOf);
    const cellY = 4 * IN + 370_840 / 2;
    press(6.5 * IN, cellY);
    move(7 * IN, cellY);
    expect(key(root, 'Escape')).toBe(true);
    release();
    expect(ids.map(xOf)).toEqual(before);
    // The drag moves both shapes, keeps the keys on the slide, and undoes as one step.
    press(6.5 * IN, cellY);
    move(7 * IN, cellY);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: ids });
    expect(ids.map(xOf)).toEqual(before.map((x) => x + IN / 2));
    expect(doc.activeElement === (root as unknown as Node)).toBe(true);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(ids.map(xOf)).toEqual(before);
    e.destroy();
  });

  test('the children of an entered group turn together by the rotation handle', async () => {
    const { e, root, host, move, release } = await attached();
    const [g, g1, g2] = ['G', 'G1', 'G2'].map((n) => idOf(e, n));
    e.setSelection({ kind: 'shapes', nodeIds: [g1, g2], group: g });
    const centerOf = (id: string) => slideCenter(itemById(e.session!.layout(0), id)!);
    const rotOf = (id: string) => itemById(e.session!.layout(0), id)!.element.xfrm.rot;
    // G1 and G2 cover 1 to 3 inches across and 5 to 6 down: the center is (2 in, 5.5 in).
    const h = host.querySelector('[data-handle="rot"]')!;
    const start = { x: Number(h.getAttribute('cx')), y: Number(h.getAttribute('cy')) };
    expect(start.x).toBeCloseTo(2 * IN, 0);
    const r = 5.5 * IN - start.y;
    h.dispatchEvent(
      new win.MouseEvent('pointerdown', {
        clientX: (start.x / e.session!.layout(0)!.slide.width) * 1280,
        clientY: (start.y / e.session!.layout(0)!.slide.width) * 1280,
        button: 0,
        bubbles: true,
        cancelable: true,
      }) as unknown as Event
    );
    expect(root.classList.contains('pptx-surface--rotating')).toBe(true);
    move(2 * IN + r, 5.5 * IN);
    release();
    expect(root.classList.contains('pptx-surface--rotating')).toBe(false);
    // A quarter turn clockwise: G1 goes above the center, G2 below it.
    expect(rotOf(g1)).toBeCloseTo(90, 3);
    expect(rotOf(g2)).toBeCloseTo(90, 3);
    expect(centerOf(g1).x).toBeCloseTo(2 * IN, -1);
    expect(centerOf(g1).y).toBeCloseTo(5 * IN, -1);
    expect(centerOf(g2).y).toBeCloseTo(6 * IN, -1);
    // The selection stays in the group, the keys stay on the slide, and one undo reverts it.
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [g1, g2], group: g });
    expect(doc.activeElement === (root as unknown as Node)).toBe(true);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect([rotOf(g1), rotOf(g2)]).toEqual([0, 0]);
    expect(centerOf(g1)).toEqual({ x: 1.5 * IN, y: 5.5 * IN });
    e.destroy();
  });

  test('Shift+click on another shape while editing text selects both shapes', async () => {
    const { e, press, release } = await attached();
    const [t, b] = [idOf(e, 'T'), idOf(e, 'B')];
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
    press(8.5 * IN, 1.5 * IN, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, b] });
    // Shift+click on a table adds its graphic frame.
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
    press(6.5 * IN, 4 * IN + 370_840 / 2, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, tableId(e)] });
    e.destroy();
  });

  test('Cmd/Ctrl+click on another shape while editing text selects both shapes', async () => {
    const { e, press, release } = await attached();
    const [t, b] = [idOf(e, 'T'), idOf(e, 'B')];
    // On a Mac, Ctrl+click is a right-click, so only Cmd+click toggles there.
    const mac = /Mac|iP(hone|ad)/.test(navigator.platform);
    for (const mods of mac ? [{ metaKey: true }] : [{ metaKey: true }, { ctrlKey: true }]) {
      e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
      press(8.5 * IN, 1.5 * IN, mods);
      release();
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, b] });
      // A second Cmd/Ctrl+click on the same shape removes it again.
      press(8.5 * IN, 1.5 * IN, mods);
      release();
      expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t] });
    }
    e.destroy();
  });

  test('Shift+click on the text being edited still extends the text range', async () => {
    const { e, press, release } = await attached();
    const t = idOf(e, 'T');
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
    const c = caretAt(textItem(e), caret(1, 3))!;
    press(c.x1, (c.y1 + c.y2) / 2, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: t,
      anchor: caret(0, 2),
      focus: caret(1, 3),
    });
    e.destroy();
  });

  test('Shift+click from text in a group child adds a sibling in the same group', async () => {
    const { e, press, release } = await attached();
    const [g, g1, g2] = ['G', 'G1', 'G2'].map((n) => idOf(e, n));
    e.setSelection({ kind: 'text', nodeId: g1, anchor: caret(0, 1), focus: caret(0, 1) });
    press(2.5 * IN, 5.5 * IN, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [g1, g2], group: g });
    e.destroy();
  });

  test('Shift+click from a cell range adds the other shape; on the table it extends the range', async () => {
    const { e, press, release } = await attached();
    const [table, b] = [tableId(e), idOf(e, 'B')];
    const at = { row: 0, column: 0 };
    e.setSelection({ kind: 'cells', nodeId: table, anchor: at, focus: at });
    press(8.5 * IN, 1.5 * IN, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [table, b] });
    // Shift+click on another cell of the same table extends the cell range. At 100 % zoom the
    // press is far from the grid lines, which a table drags (surface-table.ts).
    e.setZoom(1);
    e.setSelection({ kind: 'cells', nodeId: table, anchor: at, focus: at });
    press(7.5 * IN, 4 * IN + 370_840 / 2, { shiftKey: true });
    release();
    expect(e.snapshot().selection).toEqual({
      kind: 'cells',
      nodeId: table,
      anchor: at,
      focus: { row: 0, column: 1 },
    });
    e.destroy();
  });

  test('Cmd/Ctrl+click adds a shape from no selection, on its border, and keeps it on empty area', async () => {
    const { e, press, release, move, px } = await attached();
    const [t, b, table] = [idOf(e, 'T'), idOf(e, 'B'), tableId(e)];
    const cmd = { metaKey: true };
    // With nothing selected, Cmd+click selects a table as a shape, as it does a text box.
    e.setSelection({ kind: 'none' });
    press(6.5 * IN, 4 * IN + 370_840 / 2, cmd);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [table] });
    // Cmd+click on the border band of the only selected shape removes it; it does not move it.
    e.setSelection({ kind: 'shapes', nodeIds: [b] });
    press(8 * IN, 1.5 * IN, cmd);
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'none' });
    // Cmd+click on empty slide area keeps the selection, as Shift+click does.
    e.setSelection({ kind: 'shapes', nodeIds: [t, b] });
    press(4 * IN, 3 * IN, cmd);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, b] });
    // A Cmd+drag there adds the shapes that the marquee encloses.
    move(9.5 * IN, 6.5 * IN);
    const up = new win.MouseEvent('pointerup', {
      clientX: px(9.5 * IN),
      clientY: px(6.5 * IN),
      ...cmd,
      bubbles: true,
    });
    doc.dispatchEvent(up as unknown as Event);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, b, table] });
    // From text, Cmd+click on empty area selects the edited shape, and a drag adds to it.
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
    press(4 * IN, 3 * IN, cmd);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t] });
    move(9.5 * IN, 6.5 * IN);
    doc.dispatchEvent(up as unknown as Event);
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t, table] });
    e.destroy();
  });

  test('Cmd/Ctrl on the edited shape border moves it; a modifier double-click selects no word', async () => {
    const { e, stage, press, release, px } = await attached();
    const [t, b] = [idOf(e, 'T'), idOf(e, 'B')];
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 2), focus: caret(0, 2) });
    press(7 * IN, 1.5 * IN, { metaKey: true });
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t] });
    release();
    // Two fast Cmd+clicks add B and take it away again; the double-click after them does nothing.
    press(8.5 * IN, 1.5 * IN, { metaKey: true });
    release();
    press(8.5 * IN, 1.5 * IN, { metaKey: true });
    release();
    const c = caretAt(textItem(e), caret(0, 3))!;
    stage.dispatchEvent(
      new win.MouseEvent('dblclick', {
        clientX: px(c.x1),
        clientY: px((c.y1 + c.y2) / 2),
        metaKey: true,
        bubbles: true,
      }) as unknown as Event
    );
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [t] });
    expect(b).toBeDefined();
    e.destroy();
  });

  test('the format painter on Shift+click paints only the pressed shape', async () => {
    const { e, press, release } = await attached();
    const [t, b] = [idOf(e, 'T'), idOf(e, 'B')];
    e.setSelection({ kind: 'text', nodeId: t, anchor: caret(0, 0), focus: caret(0, 5) });
    expect(e.exec({ type: 'toggleFormatPainter' }).ok).toBe(true);
    press(8.5 * IN, 1.5 * IN, { shiftKey: true });
    // The press selects the target, and the release paints that selection, so the title stays.
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
    release();
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
    // A shape source does not join its target either.
    e.setSelection({ kind: 'shapes', nodeIds: [t] });
    expect(e.exec({ type: 'toggleFormatPainter' }).ok).toBe(true);
    press(8.5 * IN, 1.5 * IN, { shiftKey: true });
    expect(e.snapshot().selection).toEqual({ kind: 'shapes', nodeIds: [b] });
    release();
    e.destroy();
  });

  test('a triple-click selects the paragraph under the pointer', async () => {
    const { e, press, release } = await attached();
    const id = idOf(e, 'T');
    const item = textItem(e);
    const c = caretAt(item, caret(1, 3))!;
    for (let i = 0; i < 3; i += 1) {
      press(c.x1, (c.y1 + c.y2) / 2);
      release();
    }
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: id,
      anchor: caret(1, 0),
      focus: caret(1, 11),
    });
    e.destroy();
  });

  test('a double-click drag extends by whole words, and the late dblclick keeps it', async () => {
    const { e, press, release, move, dblclick } = await attached();
    const id = idOf(e, 'T');
    const item = textItem(e);
    const mid = (c: { y1: number; y2: number }) => (c.y1 + c.y2) / 2;
    // Press twice on "Hello", then drag into "world": both whole words.
    const start = caretAt(item, caret(0, 2))!;
    press(start.x1, mid(start));
    release();
    press(start.x1, mid(start));
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(0, 0), focus: caret(0, 5) });
    const end = caretAt(item, caret(0, 8))!;
    move(end.x1, mid(end));
    release();
    dblclick(end.x1, mid(end));
    expect(e.snapshot().selection).toEqual({
      kind: 'text',
      nodeId: id,
      anchor: caret(0, 0),
      focus: caret(0, 11),
    });
    // Back over the start: the pressed word stays whole, now from its end.
    press(end.x1, mid(end));
    release();
    press(end.x1, mid(end));
    move(start.x1, mid(start));
    release();
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(0, 11), focus: caret(0, 0) });
    e.destroy();
  });

  test('in a child of an entered group, the second press takes a word, a fourth a caret', async () => {
    const { e, press, release } = await attached();
    const [g, g1] = ['G', 'G1'].map((n) => idOf(e, n));
    e.setSelection({
      kind: 'text',
      nodeId: g1!,
      anchor: caret(0, 2),
      focus: caret(0, 2),
    });
    expect(e.snapshot().selection.kind).toBe('text');
    const child = e.session!.layout(0)!.items.find((i) => i.element.nodeId === g)!;
    const item =
      child.kind === 'group' ? child.children.find((c) => c.element.nodeId === g1)! : child;
    const c = caretAt(item, caret(0, 2))!;
    const at = (): void => void press(c.x1, (c.y1 + c.y2) / 2);
    at();
    release();
    at();
    release();
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(0, 0), focus: caret(0, 5) });
    at();
    release();
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(0, 0), focus: caret(0, 10) });
    at();
    release();
    // The fourth press goes round to a caret, as DOCX Editor.
    const s = e.snapshot().selection;
    expect(s.kind === 'text' && s.anchor.offset === s.focus.offset).toBe(true);
    e.destroy();
  });

  test('a double-click on a table grid line selects no word', async () => {
    const { e, press, release, dblclick } = await attached();
    e.setZoom(1);
    const id = tableId(e);
    const at = { paragraph: 0, offset: 1 };
    e.setSelection({
      kind: 'text',
      nodeId: id,
      cell: { row: 0, column: 0 },
      anchor: at,
      focus: at,
    });
    // The line between the two columns, halfway down the first row.
    const x = 7 * IN;
    const y = 4 * IN + 370_840 / 2;
    press(x, y);
    release();
    press(x, y);
    release();
    dblclick(x, y);
    const s = e.snapshot().selection;
    expect(s.kind === 'text' && s.anchor.offset === s.focus.offset).toBe(s.kind === 'text');
    e.destroy();
  });

  test('a triple-click drag extends by whole paragraphs', async () => {
    const { e, press, release, move } = await attached();
    const item = textItem(e);
    const c = caretAt(item, caret(0, 3))!;
    for (let i = 0; i < 2; i += 1) {
      press(c.x1, (c.y1 + c.y2) / 2);
      release();
    }
    press(c.x1, (c.y1 + c.y2) / 2);
    const below = caretAt(item, caret(1, 2))!;
    move(below.x1, (below.y1 + below.y2) / 2);
    release();
    expect(e.snapshot().selection).toMatchObject({ anchor: caret(0, 0), focus: caret(1, 11) });
    e.destroy();
  });

  test('the IME input sits in the stage on the caret, as tall as the caret line', async () => {
    const { e, stage, input } = await attached();
    expect(input.parentElement === stage).toBe(true);
    const id = idOf(e, 'T');
    e.setSelection({ kind: 'text', nodeId: id, anchor: caret(0, 5), focus: caret(0, 5) });
    const c = caretAt(textItem(e), caret(0, 5))!;
    const scale = e.snapshot().zoom / 9525;
    expect(parseFloat(input.style.left)).toBeCloseTo(c.x1 * scale, 3);
    expect(parseFloat(input.style.top)).toBeCloseTo(c.y1 * scale, 3);
    expect(parseFloat(input.style.height)).toBeCloseTo((c.y2 - c.y1) * scale, 3);
    e.destroy();
  });

  test('the veil dims the area outside the slide, with the slide as a hole, outside the EMU overlay', async () => {
    const { e, host } = await attached();
    const veil = host.querySelector('.pptx-surface__outside');
    const layer = veil?.closest('svg');
    expect(layer?.classList.contains('pptx-surface__veil')).toBe(true);
    expect(layer?.getAttribute('viewBox')).toBe('0 0 1 1');
    expect(layer?.getAttribute('preserveAspectRatio')).toBe('none');
    expect(host.querySelector('.pptx-surface__overlay .pptx-surface__outside')).toBeNull();
    const layers = [...host.querySelectorAll('.pptx-surface__stage > svg')];
    const bands = layers.filter((el) => el.classList.contains('pptx-surface__comment-bands'));
    expect(bands.length).toBe(2);
    expect(layers.indexOf(bands[1]!)).toBeLessThan(layers.indexOf(layer!));
    expect(layer?.nextElementSibling?.classList.contains('pptx-surface__overlay')).toBe(true);
    expect(veil?.getAttribute('fill-rule')).toBe('evenodd');
    expect(veil?.getAttribute('d')).toContain('M0 0V1H1V0Z');
    e.destroy();
  });
});
