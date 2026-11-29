// Autofit sizes and scales (ECMA-376 Part 1, 21.1.2.1.1 bodyPr), with nothing written: `refit`
// (automation/commands/autofit.ts) writes them after a text edit or a resize, and the editor's
// drag preview lays a resized shape out with them (`relayoutItem`).
//
// - `a:spAutoFit`: the shape grows or shrinks to the text, across its lines: the height for
//   horizontal text (exact: same layout), the width for rotated text, and with columns the
//   smallest height at which every column fits, from one layout of the lines and the column
//   flow rule of `text-layout.ts`. The size comes from the shape's geometry, so an ellipse
//   grows until its text rectangle holds the text, and a rounded rectangle is laid out again
//   at its new width (three times at most). Rotated text, columns, and shapes that are not
//   rectangles are APPROXIMATIONS, and a rotated box that does not wrap keeps its size; all
//   are listed as approximations on the public fidelity page. A size stays within the bound
//   the cascade reads back (`XFRM_BOUND`).
// - `a:normAutofit`: shrink text on overflow. The spec does not say how to pick `fontScale` and
//   `lnSpcReduction`. The search starts from 100 % on every edit, not from the shape's last
//   state: a deck saved at `fontScale="62500"` whose text is cut back fits again at 100 %
//   (measured). The steps differ by placeholder type (measured on a 90 pt high title box with
//   text from 20 pt to 72 pt, saved after each edit):
//   - A title (`title`, `ctrTitle`) takes one step at most: `fontScale="90000"` with no line
//     spacing reduction. Text that still overflows at 90 % wraps and overflows the box.
//   - Other text (a body placeholder, a text box): 10 % line-spacing reduction, then a 92.5 %
//     font scale with it, then the 20 % reduction, then 85 % with the 10 % and then the 20 %
//     reduction, then font scale in 7.5 % steps with the 20 % reduction, down to 25 %. There is
//     no 20 % step at full size. Measured on a text box of three 72 pt lines at 21 heights from
//     80 pt to 280 pt: every step from 100 % to 55 % appeared in this order, except 85 % with
//     10 %, which lines alone never pick (it is taller than 92.5 % with 20 %). A body with
//     spacing in points picks it (measured). The same body takes 62.5 % with 20 % where 62.5 %
//     with 10 % fits with 7 pt to spare, so the 10 % steps stop at 85 %. The steps below 55 %
//     follow the same 7.5 % rule and are not measured. This is an APPROXIMATION, listed on the
//     public fidelity page.
//   - Empty paragraphs at the end of the text do not count: the text fits when the paragraphs
//     before them fit (measured with none, one, and two at the end of a body placeholder).

import { XFRM_BOUND, type ResolvedShape } from '../cascade/index.ts';
import { frameInsets } from './text/anchor.ts';
import { evaluateGeometry } from './geometry/geometry.ts';
import { layoutText, layoutTextOn } from './text/text-layout.ts';
import { isMetricCompatible, type TextMeasurer } from './text/measurer.ts';
import type { LayoutItem } from './slide-layout.ts';

/** `ST_PositiveCoordinate`'s maximum (`MAX_COORDINATE` in package-edits.ts). */
const MAX_COORDINATE = 27_273_042_316_900;

export interface AutofitStep {
  readonly scale: number;
  readonly reduction: number;
}

/** The `normAutofit` steps, largest text first, in the measured order (see the header). */
const AUTOFIT_STEPS: readonly AutofitStep[] = [
  { scale: 1, reduction: 0 },
  { scale: 1, reduction: 0.1 },
  { scale: 0.925, reduction: 0.1 },
  { scale: 0.925, reduction: 0.2 },
  { scale: 0.85, reduction: 0.1 },
  ...[0.85, 0.775, 0.7, 0.625, 0.55, 0.475, 0.4, 0.325, 0.25].map((scale) => ({
    scale,
    reduction: 0.2,
  })),
];

/** A title's steps: 90 % at most, with no line spacing reduction (measured; see the header). */
const TITLE_AUTOFIT_STEPS: readonly AutofitStep[] = [
  { scale: 1, reduction: 0 },
  { scale: 0.9, reduction: 0 },
];

/** The steps that a shape's `normAutofit` searches: a title's own, or the general ones. */
export function autofitStepsFor(placeholder: ResolvedShape['placeholder']): readonly AutofitStep[] {
  const type = placeholder?.type;
  return type === 'title' || type === 'ctrTitle' ? TITLE_AUTOFIT_STEPS : AUTOFIT_STEPS;
}

/** What autofit makes of a shape at its box: a new size (`spAutoFit`) or a text scale. */
export type ShapeFit =
  | { readonly kind: 'size'; readonly cx: number; readonly cy: number }
  | { readonly kind: 'scale'; readonly scale: number; readonly reduction: number };

/**
 * The autofit of a slide shape with text at its box (`shape.xfrm`): a new size for
 * `spAutoFit`, or null when the size stays; the font scale and line spacing reduction for
 * `normAutofit`; null for no autofit.
 */
export function fitShape(shape: ResolvedShape, measurer: TextMeasurer): ShapeFit | null {
  const text = shape.text;
  if (!text || shape.layer !== 'slide') return null;
  const { xfrm } = shape;
  const geometry = evaluateGeometry(shape.geometry, xfrm.cx, xfrm.cy);
  const r = geometry.textRect;
  const rect = { x: r.l, y: r.t, width: r.r - r.l, height: r.b - r.t };
  const autofit = text.body.autofit;
  if (autofit.kind === 'shape') {
    let across = acrossLines(text, rect, measurer);
    const { swapped } = across;
    // A rotated box that does not wrap keeps its size: its lines run along the box, and
    // sizing only across them would shrink it to one line (an approximation).
    if (swapped && text.body.wrap === 'none') return null;
    const old = swapped ? xfrm.cx : xfrm.cy;
    // The text rectangle at a shape size: the other side of the shape stays as it is.
    const rectAt = (size: number): Rect => {
      const t = evaluateGeometry(
        shape.geometry,
        swapped ? size : xfrm.cx,
        swapped ? xfrm.cy : size
      ).textRect;
      return { x: t.l, y: t.t, width: t.r - t.l, height: t.b - t.t };
    };
    const extentOf = (r: Rect): number => (swapped ? r.width : r.height);
    const lineSide = (r: Rect): number => (swapped ? r.height : r.width);
    const inner = (size: number): number => extentOf(rectAt(size));
    let exact = solveSize(inner, old, extentOf(rect), across.extent);
    // The lines' own side can change with the size too (a rounded rectangle's or an octagon's
    // inset follows the shorter side): lay the text out again at the new size's rectangle, and
    // solve again, three times at most.
    let laid = rect;
    for (let k = 0; k < 3; k += 1) {
      const at = Math.round(exact);
      const next = rectAt(at);
      if (Math.abs(lineSide(next) - lineSide(laid)) < 0.5) break;
      laid = next;
      across = acrossLines(text, next, measurer);
      exact = solveSize(inner, at, extentOf(next), across.extent);
    }
    // With columns, up to a whole EMU, so a column break that needs every EMU still fits; a
    // change of one EMU or less is left alone otherwise, so rounding cannot make it wobble.
    const columns = text.body.numCol > 1;
    let size = Math.min(BOUND, columns ? Math.ceil(exact - 0.001) : Math.round(exact));
    // Only while a step helps: a text rectangle that does not grow keeps the size.
    for (
      let i = 0;
      columns &&
      i < 4 &&
      size < BOUND &&
      inner(size) < across.extent &&
      inner(size + 1) > inner(size);
      i += 1
    )
      size += 1;
    if (size === old || (Math.abs(size - old) <= 1 && (!columns || size < old))) return null;
    return swapped
      ? { kind: 'size', cx: size, cy: xfrm.cy }
      : { kind: 'size', cx: xfrm.cx, cy: size };
  }
  if (autofit.kind !== 'normal') return null;
  const chosen = chooseNormAutofit(text, rect, measurer, autofitStepsFor(shape.placeholder));
  return { kind: 'scale', ...chosen };
}

/** The largest size a refit writes: one the cascade reads back as written. */
const BOUND = Math.min(MAX_COORDINATE, XFRM_BOUND);

/**
 * The shape size whose text rectangle extent is `target`. A rectangle's text rectangle is the
 * shape less a fixed border, so the first step is exact; an ellipse's grows with the shape at
 * its own rate (preset guide formulas), so secant steps follow, a few at most. Bounded by
 * `BOUND`, so it always ends.
 */
function solveSize(
  inner: (size: number) => number,
  size: number,
  extent: number,
  target: number
): number {
  let [s0, f0] = [size, extent];
  let s1 = Math.max(0, Math.min(BOUND, size + target - extent));
  for (let i = 0; i < 6; i += 1) {
    const f1 = inner(s1);
    if (Math.abs(f1 - target) <= 0.25 || s1 === s0) return s1;
    const slope = (f1 - f0) / (s1 - s0);
    // A text rectangle that does not grow with the shape: no other size fits better, so the
    // last good size stays (the shape's own size on the first step).
    if (!(slope > 0)) return s0;
    [s0, f0] = [s1, f1];
    s1 = Math.max(0, Math.min(BOUND, s1 + (target - f1) / slope));
  }
  return s1;
}

type Text = NonNullable<ResolvedShape['text']>;
type Rect = Parameters<typeof layoutText>[1];

/** Whether the text fits its frame: the frame is the swapped one for rotated text. */
const fits = (text: Text, rect: Rect, measurer: TextMeasurer): boolean => {
  // The layout stops at the first paragraph past the box: the rest cannot make it fit.
  const laid = layoutTextOn(text, rect, measurer, 'size', true);
  return laid.contentHeight <= laid.box.height + 1;
};

/**
 * The extent the text needs across its lines (`spAutoFit`): the box height for horizontal
 * text, the box width for rotated text (`vert`, `vert270`, `eaVert`, `wordArtVert`). With
 * columns, the smallest extent at which every column fits.
 */
function acrossLines(
  text: Text,
  rect: Rect,
  measurer: TextMeasurer
): { swapped: boolean; extent: number } {
  const laid = layoutText(text, rect, measurer);
  const swapped = Math.round(laid.rotation - text.body.rot) % 180 !== 0;
  // The insets of the frame the text lays out in (`frameInsets`).
  const { numCol, tIns, bIns } = frameInsets(text.body);
  if (numCol <= 1) return { swapped, extent: laid.contentHeight };
  // The line breaks do not depend on the extent (only on the other side of the box), so one
  // layout tall enough for every line in the first column gives the lines; the column flow
  // then runs on their tops and heights alone. Top anchoring keeps the tops as laid.
  const tall = layoutText(
    { ...text, body: { ...text.body, anchor: 't' } },
    swapped ? { ...rect, width: MAX_COORDINATE } : { ...rect, height: MAX_COORDINATE },
    measurer
  );
  // `columnLines` mirrors the lines of `wordArtVert` and `mongolianVert`: read their tops in
  // flow order.
  const mirrored = text.body.vert === 'wordArtVert' || text.body.vert === 'mongolianVert';
  const lines = tall.lines.map((l) => ({
    top: (mirrored ? tall.box.height - l.top - l.height : l.top) - tIns,
    height: l.height,
  }));
  return { swapped, extent: columnFlowHeight(lines, numCol) + tIns + bIns };
}

/**
 * The smallest inner height at which every line fits in `columns` columns, by the flow rule of
 * `text-layout.ts`: a line moves to the next column when it would end below the box and is not
 * the first line of its column. `lines` are laid out in one column. A binary search over whole
 * EMU, bounded by the coordinate limit, so it always ends.
 */
export function columnFlowHeight(
  lines: readonly { readonly top: number; readonly height: number }[],
  columns: number
): number {
  const fitsIn = (h: number): boolean => {
    let col = 0;
    let offset = 0;
    for (const l of lines) {
      if (l.top - offset + l.height > h && col < columns - 1 && l.top - offset > 0) {
        col += 1;
        offset = l.top;
      }
      if (l.top - offset + l.height > h) return false;
    }
    return true;
  };
  let hi = 0;
  for (const l of lines) hi = Math.max(hi, l.top + l.height);
  hi = Math.min(MAX_COORDINATE, Math.ceil(hi));
  let lo = 0;
  if (fitsIn(lo)) return lo;
  // `fitsIn(hi)` holds: every line in the first column.
  while (hi - lo > 1) {
    const mid = lo + Math.floor((hi - lo) / 2);
    if (fitsIn(mid)) hi = mid;
    else lo = mid;
  }
  return hi;
}

/** A paragraph with no text, no line break, and no field: only its paragraph mark. */
const isEmptyParagraph = (p: Text['paragraphs'][number]): boolean =>
  p.runs.every((r) => r.kind === 'text' && r.text === '');

/**
 * The text that must fit for `normAutofit`: empty paragraphs at the end do not count, so a new
 * empty line at the end does not shrink the text (measured: one, two, or no trailing empty
 * paragraphs give the same scale). The first paragraph always stays.
 */
function fittedText(text: Text): Text {
  let end = text.paragraphs.length;
  while (end > 1 && isEmptyParagraph(text.paragraphs[end - 1]!)) end -= 1;
  return end === text.paragraphs.length
    ? text
    : { ...text, paragraphs: text.paragraphs.slice(0, end) };
}

/**
 * The first step at which the text fits; the last step when none does (the text overflows).
 * Empty paragraphs at the end are not measured (`fittedText`).
 */
export function chooseNormAutofit(
  full: Text,
  rect: Rect,
  measurer: TextMeasurer,
  steps: readonly AutofitStep[]
): AutofitStep {
  const text = fittedText(full);
  for (const { scale, reduction } of steps) {
    const body = {
      ...text.body,
      autofit: { kind: 'normal' as const, fontScale: scale, lineSpaceReduction: reduction },
    };
    if (fits({ ...text, body }, rect, measurer)) return { scale, reduction };
  }
  return steps[steps.length - 1] ?? AUTOFIT_STEPS[0]!;
}

/** The laid-out text of a shape against its text area (`textFitOf`). Lengths in EMU. */
export interface TextFit {
  /** The text needs more height than its text area has. */
  readonly overflows: boolean;
  /** The height that the lines need, insets excluded. */
  readonly textHeight: number;
  /** The height of the text area: the text rectangle less the insets across the lines. */
  readonly availableHeight: number;
  /**
   * The families that were not available, so that a face with other advance widths measured
   * them. A metric-compatible substitute (`isMetricCompatible`) is not listed.
   */
  readonly substitutions: readonly string[];
}

/**
 * Whether the text of a laid-out shape fits its text area, read from the layout that paint
 * draws (`item.text`): there is no second layout rule. The text area is the geometry's text
 * rectangle less the insets of `a:bodyPr` before and after the lines (CT_TextBodyProperties,
 * ECMA-376 Part 1, 21.1.2.1.1): `tIns` and `bIns` for horizontal text, and the turned insets of
 * `frameInsets` for vertical text. The text lays out at its stored autofit: `a:normAutofit`
 * (CT_TextNormalAutofit, 21.1.2.1.3) at its `fontScale` and `lnSpcReduction`, `a:spAutoFit`
 * (CT_TextShapeAutofit, 21.1.2.1.4) at the shape size that the last refit wrote, and
 * `a:noAutofit` (CT_TextNoAutofit, 21.1.2.1.2) as it is. Vertical text (`vert`,
 * ST_TextVerticalType, 20.1.10.83) measures across its lines, in its own turned frame, as
 * autofit does. With columns, the text height is the bottom of the lowest line, and at least
 * the column height when the text flows into a second column (`contentHeight`). Empty
 * paragraphs at the end do not count, as for the shrink steps (`fittedText`): they draw nothing
 * below the text. One case differs: single-column text with `ctr`, `b`, `just`, or `dist`
 * anchoring (ST_TextAnchoringType, 20.1.10.60) and a paragraph that is not empty. There they count,
 * because they move the text that draws up, past the top of the text area, once the whole body
 * is taller than it. The overflow test is the one the shrink steps use (`fits`).
 *
 * `item` is a slide shape, whose text lays out in its geometry's text rectangle; a diagram
 * shape's `textXfrm` is not read. Null for a shape with no text body.
 */
export function textFitOf(
  item: Extract<LayoutItem, { kind: 'shape' }>,
  measurer: TextMeasurer
): TextFit | null {
  const full = item.element.text;
  if (!full) return null;
  const drawn = item.text;
  // Anchoring moves single-column text only: with columns, the anchor height stops at the box.
  // `just` and `dist` (ST_TextAnchoringType, ECMA-376 Part 1, 20.1.10.60) of `a:bodyPr@anchor`
  // (CT_TextBodyProperties, 21.1.2.1.1) place text as `b` does (`anchorOffset`).
  // A body of empty paragraphs alone has no text to move.
  const { anchor, numCol } = full.body;
  const moves =
    (anchor === 'ctr' || anchor === 'b' || anchor === 'just' || anchor === 'dist') &&
    numCol <= 1 &&
    full.paragraphs.some((p) => !isEmptyParagraph(p));
  const text = moves ? full : fittedText(full);
  let laid = drawn;
  if (!laid || text !== full) {
    // The layout call of `layoutPlaced`, with the empty paragraphs at the end left out. A body
    // with no paragraph draws nothing; its layout gives the text area alone.
    const r = item.geometry.textRect;
    laid = layoutTextOn(
      text,
      { x: r.l, y: r.t, width: r.r - r.l, height: r.b - r.t },
      measurer,
      'size'
    );
  }
  const { tIns, bIns } = frameInsets(text.body);
  // A metric-compatible substitute keeps the advance widths, so the lines break as with the
  // named font: only the other substitutes can change the answer.
  const substitutions = (drawn ?? laid).substitutions.filter(
    (family) =>
      !isMetricCompatible(family, measurer.resolve({ family, bold: false, italic: false }).family)
  );
  return {
    overflows: laid.contentHeight > laid.box.height + 1,
    textHeight: Math.max(0, laid.contentHeight - tIns - bIns),
    availableHeight: Math.max(0, laid.box.height - tIns - bIns),
    substitutions,
  };
}
