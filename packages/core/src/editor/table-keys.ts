// Keys in a table cell: Tab moves to the next cell and selects its text,
// Shift+Tab to the previous cell, and Tab in the last cell adds a row and moves into it. An
// arrow key at the edge of a cell's text moves into the next cell that way, and Shift+arrow there
// starts a cell range with that cell. Cells are visited in reading order: the table layout lists
// drawn cells row by row.

import type {
  EditorCommand,
  EditorSelection,
  TableCellAddress,
  TextPoint,
} from '../contracts/index.ts';
import { apply, invert, type CellLayout, type SlideLayout } from '../layout/index.ts';
import { caretAt, pointAt, textFrameMatrix } from './surface-geometry.ts';
import {
  addressOf,
  cellItem,
  cellLayoutAt,
  tableItem,
  textItemOf,
  type ShapeItem,
} from './table-cells.ts';
import { diagramTab, firstDiagramCaret } from './surface-diagram.ts';
import { parentGroupOf } from '../automation/commands/placement.ts';
import { comparePoints } from '../automation/commands/text-model.ts';
import { caretGoalX, moveCaret } from './text-input.ts';
import { samePlace } from './visual-caret-keys.ts';

type TextSelection = Extract<EditorSelection, { kind: 'text' }>;

/** What a key does in a cell: an optional command, then the selection after it. */
export interface TableKeyAction {
  readonly command?: EditorCommand;
  /** The selection to show, read from the layout after the command. */
  readonly select: (layout: SlideLayout | undefined) => EditorSelection | undefined;
  /**
   * The goal x of Up and Down in the cell that `select` moves into, in that cell's text frame:
   * a run of Up and Down presses keeps it (`surface-host.ts`). Undefined to start a new goal.
   */
  readonly goalX?: (layout: SlideLayout | undefined) => number | undefined;
}

/** The whole text of a cell, selected (or a caret at its start or end). */
function cellSelection(
  layout: SlideLayout | undefined,
  nodeId: string,
  cell: TableCellAddress,
  mode: 'all' | 'start' | 'end'
): EditorSelection | undefined {
  const frame = tableItem(layout, nodeId);
  const item = frame ? cellItem(frame, cell) : undefined;
  if (!item) return undefined;
  const lens = item.text?.paragraphLengths ?? [0];
  const start = { paragraph: 0, offset: 0 };
  const end = { paragraph: Math.max(0, lens.length - 1), offset: lens[lens.length - 1] ?? 0 };
  return {
    kind: 'text',
    nodeId,
    cell,
    anchor: mode === 'end' ? end : start,
    focus: mode === 'start' ? start : end,
  };
}

/**
 * A caret in a cell that Left or Right moves into, at the visual edge that faces the cell it
 * came from: the right edge (`side` 1) for Left, the left edge (-1) for Right. On the cell's
 * first line when the move goes forward in the cell order, else on its last line. Undefined
 * when the cell has no laid-out line, and for rotated or stacked text, whose line edges do not
 * face the neighboring cell: the caller then takes the cell's logical start or end.
 */
function cellEdgeCaret(
  layout: SlideLayout | undefined,
  nodeId: string,
  cell: TableCellAddress,
  side: -1 | 1,
  forward: boolean
): EditorSelection | undefined {
  const frame = tableItem(layout, nodeId);
  const item = frame ? cellItem(frame, cell) : undefined;
  const m = item ? textFrameMatrix(item) : undefined;
  const lines = item?.text?.lines ?? [];
  const line = forward ? lines[0] : lines[lines.length - 1];
  if (!item?.text || !m || !line) return undefined;
  if (item.text.rotation !== 0 || item.text.upright !== 'none') return undefined;
  const xs = [...line.caretX, ...(line.bidi?.trailingX ?? [])];
  const x = side === 1 ? Math.max(...xs) : Math.min(...xs);
  const s = apply(m, x, line.top + line.height / 2);
  const point = pointAt(item, s.x, s.y);
  return point ? { kind: 'text', nodeId, cell, anchor: point, focus: point } : undefined;
}

/**
 * A caret at the end of a table's first cell, or of a diagram's first node: Enter, F2, or a
 * typed key on a selected table or diagram.
 */
export function firstCellCaret(
  layout: SlideLayout | undefined,
  nodeId: string
): EditorSelection | undefined {
  const first = tableItem(layout, nodeId)?.table.cells[0];
  // A diagram has no cells: the caret goes to the end of its first node.
  return first
    ? cellSelection(layout, nodeId, addressOf(first), 'end')
    : firstDiagramCaret(layout, nodeId);
}

/** The grid step of an arrow key: [rows, columns]. */
const ARROWS: Readonly<Record<string, readonly [number, number]>> = {
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
};

/** The grid step of an arrow key: Left and Right swap in a table that runs right to left. */
function arrowStep(key: string, rtl: boolean): readonly [number, number] | undefined {
  const step = ARROWS[key];
  return step && rtl && step[1] !== 0 ? [0, -step[1]] : step;
}

/** The grid position one arrow step from a drawn cell, past its merge. */
function stepFrom(
  c: {
    readonly row: number;
    readonly col: number;
    readonly rowSpan: number;
    readonly gridSpan: number;
  },
  step: readonly [number, number]
): TableCellAddress {
  return {
    row: step[0] > 0 ? c.row + c.rowSpan : step[0] < 0 ? c.row - 1 : c.row,
    column: step[1] > 0 ? c.col + c.gridSpan : step[1] < 0 ? c.col - 1 : c.col,
  };
}

/**
 * Keys with a cell range selected. Delete and Backspace clear the cells, Escape selects the
 * table, Tab and Shift+Tab select the text of the cell after (or before) the focus cell, an
 * arrow puts the caret in the cell beside the focus cell, and Shift+arrow moves the range's
 * focus. The focus stays in the table at its edges. In a table that runs right to left, Left
 * and Right swap, so they step to the cell on that side on screen.
 */
function cellsKeyAction(
  layout: SlideLayout | undefined,
  sel: Extract<EditorSelection, { kind: 'cells' }>,
  key: string,
  shift: boolean
): TableKeyAction | null {
  if (key === 'Delete' || key === 'Backspace')
    return { command: { type: 'delete' }, select: () => sel };
  if (key === 'Escape') {
    // Escape selects the table, in the group the user entered, as Escape from text does.
    const group = parentGroupOf(layout?.items ?? [], sel.nodeId);
    return {
      select: () => ({ kind: 'shapes', nodeIds: [sel.nodeId], ...(group ? { group } : {}) }),
    };
  }
  const frame = tableItem(layout, sel.nodeId);
  const here = frame ? cellLayoutAt(frame.table, sel.focus) : undefined;
  if (!frame || !here) return null;
  const id = sel.nodeId;
  if (key === 'Tab') {
    const drawn = frame.table.cells;
    const next = drawn[drawn.indexOf(here) + (shift ? -1 : 1)] ?? here;
    return { select: (l) => cellSelection(l, id, addressOf(next), 'all') };
  }
  const step = arrowStep(key, frame.table.rtl);
  if (!step) return null;
  const target = cellLayoutAt(frame.table, stepFrom(here.cell, step));
  if (!target) return { select: () => sel };
  if (shift) {
    const to = addressOf(target);
    // Back to one cell: a selection of its text, as a pointer drag back into the cell gives.
    if (to.row === sel.anchor.row && to.column === sel.anchor.column)
      return { select: (l) => cellSelection(l, id, to, 'all') };
    return { select: () => ({ ...sel, focus: to }) };
  }
  return { select: (l) => cellSelection(l, id, addressOf(target), 'start') };
}

/** Where Up or Down from a cell aims: the goal on the slide, and the text frame it is on. */
interface GoalPoint {
  /** The goal on the slide: the goal x on the caret's line, at the line's middle. */
  readonly x: number;
  readonly y: number;
  readonly rotation: number;
  readonly upright: string;
  /** False when the caret's own place stands in for a goal the layout cannot place. */
  readonly kept: boolean;
}

/**
 * The slide point that Up or Down from a caret aims at: the goal x of the run (`goalX`, in the
 * cell's text frame), or the caret's own x, on the caret's line.
 */
function goalPoint(
  item: ShapeItem,
  focus: TextPoint,
  goalX: number | undefined
): GoalPoint | undefined {
  const m = textFrameMatrix(item);
  const caret = caretAt(item, focus);
  if (!m || !caret || !item.text) return undefined;
  const local = apply(invert(m), (caret.x1 + caret.x2) / 2, (caret.y1 + caret.y2) / 2);
  const x = goalX ?? caretGoalX(item, focus);
  const s = apply(m, x ?? local.x, local.y);
  const { rotation, upright } = item.text;
  return { x: s.x, y: s.y, rotation, upright, kept: x !== undefined };
}

/**
 * The drawn cell in grid row `row` under the goal, among the cells that share a grid column
 * with the cell the caret leaves (`here`): the one whose box holds the goal's x in the table,
 * else the nearest one. A cell merged across columns (`gridSpan`, `hMerge`) is one box, so the
 * move goes to the column under the caret, not to the merge's first column. Spaces at a line
 * end, or a goal from a wider cell, can reach past `here`; the move stays in its columns.
 */
function cellUnder(
  frame: NonNullable<ReturnType<typeof tableItem>>,
  here: CellLayout,
  row: number,
  from: GoalPoint | undefined
): CellLayout | undefined {
  if (!from) return undefined;
  const fx = apply(invert(frame.matrix), from.x, from.y).x;
  const first = here.cell.col;
  const last = first + here.cell.gridSpan;
  const below = frame.table.cells.filter(
    (c) =>
      row >= c.cell.row &&
      row < c.cell.row + c.cell.rowSpan &&
      c.cell.col < last &&
      c.cell.col + c.cell.gridSpan > first
  );
  const gap = (c: CellLayout) => Math.max(0, c.x - fx, fx - (c.x + c.width));
  let best: CellLayout | undefined;
  for (const c of below) if (!best || gap(c) < gap(best)) best = c;
  return best;
}

/**
 * The caret that Up or Down puts in the cell at `to`: on its first line (Down) or its last (Up),
 * at the goal's x on the slide, so cells with different margins (`a:tcPr` `marL`, `marR`) keep
 * one column; and the goal x in that cell's text frame. Vertical or stacked text
 * (`a:tcPr` `vert`) has lines that do not run across the slide as the goal does: in or out of
 * such a cell, the caret takes the goal's place, and the run starts a new goal from there.
 */
function cellLanding(
  layout: SlideLayout | undefined,
  nodeId: string,
  to: TableCellAddress,
  down: boolean,
  from: GoalPoint | undefined
): { selection: EditorSelection; goalX: number | undefined } | undefined {
  const f = tableItem(layout, nodeId);
  const item = f ? cellItem(f, to) : undefined;
  const m = item ? textFrameMatrix(item) : undefined;
  if (!item?.text || !m || !from) return undefined;
  const local = apply(invert(m), from.x, from.y);
  const across = (rotation: number, upright: string) => rotation === 0 && upright === 'none';
  const same =
    from.kept &&
    across(from.rotation, from.upright) &&
    across(item.text.rotation, item.text.upright);
  const lines = item.text.lines;
  const line = down ? lines[0] : lines[lines.length - 1];
  const s = line ? apply(m, local.x, line.top + line.height / 2) : undefined;
  const point = (s && pointAt(item, s.x, s.y)) ?? { paragraph: 0, offset: 0 };
  return {
    selection: { kind: 'text', nodeId, cell: to, anchor: point, focus: point },
    goalX: same ? local.x : undefined,
  };
}

/** The key's action in a table, or null to leave the key to text editing and the slide. */
export function tableKeyAction(
  layout: SlideLayout | undefined,
  selection: EditorSelection,
  key: string,
  shift: boolean,
  other: boolean,
  goalX?: number
): TableKeyAction | null {
  if (other) return null;
  // Tab in a diagram's text moves to the next node, as Tab in a table moves to the next cell.
  if (selection.kind === 'text' && selection.diagramNode !== undefined) {
    const next = key === 'Tab' ? diagramTab(layout, selection, shift) : null;
    return next ? { select: () => next } : null;
  }
  if (selection.kind === 'cells') return cellsKeyAction(layout, selection, key, shift);
  if (selection.kind !== 'text' || !selection.cell) return null;
  const sel: TextSelection = selection;
  const frame = tableItem(layout, sel.nodeId);
  const here = frame ? cellLayoutAt(frame.table, selection.cell) : undefined;
  if (!frame || !here) return null;
  const drawn = frame.table.cells;
  const i = drawn.indexOf(here);
  const id = sel.nodeId;
  if (key === 'Tab') {
    const next = drawn[i + (shift ? -1 : 1)];
    if (next) return { select: (l) => cellSelection(l, id, addressOf(next), 'all') };
    if (shift) return { select: () => sel };
    // Tab in the last cell adds a row below and moves into its first cell.
    const row = here.cell.row + here.cell.rowSpan;
    return {
      command: { type: 'insertRow', where: 'below' },
      select: (l) => cellSelection(l, id, { row, column: 0 }, 'start'),
    };
  }
  const step = arrowStep(key, frame.table.rtl);
  if (shift && step) {
    // Shift+arrow at the edge of the cell's text starts a cell range with the next cell.
    const item = textItemOf(layout, sel);
    if (!item || !samePlace(moveCaret(item, sel.focus, key), sel.focus)) return null;
    const target = cellLayoutAt(frame.table, stepFrom(here.cell, step));
    if (!target) return null;
    const range = { anchor: addressOf(here), focus: addressOf(target) };
    return { select: () => ({ kind: 'cells', nodeId: id, ...range }) };
  }
  if (shift || comparePoints(sel.anchor, sel.focus) !== 0) return null;
  const item = textItemOf(layout, sel);
  if (!item) return null;
  if (key === 'ArrowRight' || key === 'ArrowLeft') {
    const moved = moveCaret(item, sel.focus, key);
    if (!samePlace(moved, sel.focus)) return null;
    // In a table that runs right to left, the next cell is on the left.
    const forward = (key === 'ArrowRight') !== frame.table.rtl;
    const next = drawn[i + (forward ? 1 : -1)];
    if (!next) return null;
    return {
      select: (l) =>
        cellEdgeCaret(l, id, addressOf(next), key === 'ArrowLeft' ? 1 : -1, forward) ??
        cellSelection(l, id, addressOf(next), forward ? 'start' : 'end'),
    };
  }
  if (key === 'ArrowDown' || key === 'ArrowUp') {
    const moved = moveCaret(item, sel.focus, key);
    if (!samePlace(moved, sel.focus)) return null;
    const down = key === 'ArrowDown';
    const row = down ? here.cell.row + here.cell.rowSpan : here.cell.row - 1;
    const from = goalPoint(item, sel.focus, goalX);
    const target =
      cellUnder(frame, here, row, from) ??
      cellLayoutAt(frame.table, { row, column: here.cell.col });
    if (!target) return null;
    const to = addressOf(target);
    const land = (l: SlideLayout | undefined) => cellLanding(l, id, to, down, from);
    return {
      select: (l) => land(l)?.selection ?? cellSelection(l, id, to, 'start'),
      goalX: (l) => land(l)?.goalX,
    };
  }
  return null;
}

/** Run a table key: its command first, then the selection read from the new layout. */
export function applyTableKey(
  action: TableKeyAction,
  exec: (command: EditorCommand) => { readonly ok: boolean },
  layout: () => SlideLayout | undefined,
  select: (selection: EditorSelection) => void
): void {
  if (action.command && !exec(action.command).ok) return;
  const next = action.select(layout());
  if (next) select(next);
}
