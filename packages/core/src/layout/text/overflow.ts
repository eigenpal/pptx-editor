// Text that does not fit its frame: `a:bodyPr@vertOverflow` (ST_TextVertOverflowType,
// ECMA-376 Part 1, 20.1.10.84) and `@horzOverflow` (ST_TextHorzOverflowType, 20.1.10.69) of
// CT_TextBodyProperties (21.1.2.1.1), and `a:tcPr@horzOverflow` of CT_TableCellProperties
// (21.1.3.17). Layout decides what paints; the SVG paint and the PDF export read the same
// result (`paintedLines`, `textClip`), so both draw the same lines.

import type { BodyProps } from '../../cascade/index.ts';
import { anchorOffset, shiftLines } from './anchor.ts';
import { placeColumn } from './line-metrics.ts';
import type { ResolvedFace, TextMeasurer } from './measurer.ts';
import type { GlyphRun, Line, TextLayout } from './text-layout.ts';

const EMU_PER_PT = 12_700;
/** The ellipsis that marks hidden text: U+2026 HORIZONTAL ELLIPSIS. @internal */
export const OVERFLOW_ELLIPSIS = '…';
/** A line fits when it is inside the text area within this tolerance (EMU, 0.01 pt). */
const FIT_TOLERANCE = 127;
/** The extent of an axis that does not clip, EMU: beyond any coordinate of a slide. */
const UNCLIPPED = 1e9;

/** What paint does with the text that does not fit its frame. */
export interface TextOverflow {
  /** The text is cut off at the left and right edges of the frame (`horzOverflow="clip"`). */
  readonly clipX: boolean;
  /**
   * The text is cut off at the top and bottom edges of the frame: a `vertOverflow` value that
   * the body inherits from a layout or master placeholder.
   */
  readonly clipY: boolean;
  /**
   * The lines that paint, when the body's own `vertOverflow` (`clip` or `ellipsis`) hides lines
   * that do not fit: the first lines that fit, anchored as a block, the last of them marked
   * with an ellipsis for `ellipsis`. `TextLayout.lines` keeps every line, for the caret and the
   * selection.
   */
  readonly painted?: readonly Line[];
}

/** The size of the frame that the lines lay out in, EMU. */
export interface OverflowFrame {
  /** The frame's height (its width for text in the turned frame). */
  readonly height: number;
  /** The height of the laid-out text that anchoring placed, insets excluded. */
  readonly contentHeight: number;
  /** The width of one column. */
  readonly columnWidth: number;
}

/**
 * The overflow of laid-out lines in `frame`, with `body`'s insets in the frame
 * (`frameInsets`). Undefined when all text paints and nothing clips.
 *
 * Reference PDFs of `text-overflow` show two behaviors. A body whose own `a:bodyPr` sets
 * `vertOverflow="clip"` or `"ellipsis"` shows only whole lines: the first lines whose height
 * fits the text area (the frame less its insets), anchored as a block by `anchor`; `ellipsis`
 * ends the last of them with "…" after its last character. A value inherited from a layout or
 * master placeholder keeps the anchor of all the lines and cuts the text at the frame edge,
 * with no ellipsis, for both values. `horzOverflow="clip"` cuts the text at the frame's left
 * and right edges.
 * @internal
 */
export function textOverflow(
  body: BodyProps,
  lines: readonly Line[],
  frame: OverflowFrame,
  measurer: TextMeasurer
): FittedText | undefined {
  const { height, contentHeight, columnWidth } = frame;
  // The left and right edges of a line's column. An unwrapped line has none: the ellipsis
  // follows it.
  const columnOf = (line: Line): Column => {
    if (body.wrap !== 'square') return [-Infinity, Infinity];
    const left = body.lIns + placeColumn(line.column, columnWidth, body.spcCol);
    return [left, left + columnWidth];
  };
  const clipX = body.horzOverflow === 'clip';
  const inherited = !!body.vertOverflow && !!body.vertOverflowInherited;
  const inner = Math.max(0, height - body.tIns - body.bIns);
  const fit =
    body.vertOverflow && !inherited ? fittingLines(body, lines, inner, contentHeight) : undefined;
  // A first line taller than the text area shows alone, cut at the frame.
  const clipY = inherited || !!fit?.tall;
  const painted =
    fit && body.vertOverflow === 'ellipsis' ? markLast(fit.shown, columnOf, measurer) : fit?.shown;
  if (!clipX && !clipY && !painted) return undefined;
  return {
    lines: fit?.lines ?? lines,
    overflow: { clipX, clipY, ...(painted ? { painted } : {}) },
  };
}

/**
 * Laid-out lines with their overflow. When the block of lines that fit moves to its anchored
 * place, every line moves with it, so the lines that show are the first of `lines`, at the same
 * places, and the caret of an edit lands where the paint showed the text.
 */
export interface FittedText {
  readonly lines: readonly Line[];
  readonly overflow: TextOverflow;
}

/** The left and right edges of a column, EMU from the frame's left. */
type Column = readonly [left: number, right: number];

/** Whether a unit is a space that a line end trims (a space, a tab, or a line break). */
const trims = (ch: string): boolean => ch === ' ' || ch === '\t' || ch === '\n' || ch === '\v';

/** Whether a run draws text: not a bullet, not a picture. */
const isText = (r: GlyphRun): boolean => r.kind === 'text' && !r.picture;

/** Whether a line shows a character: an empty paragraph's line shows none. */
const showsText = (l: Line): boolean => l.runs.some((r) => isText(r) && /[^ \t\n\v]/.test(r.text));

/**
 * The lines that show when the body's own `vertOverflow` hides the lines that do not fit, or
 * undefined when every line fits. A single column shows its first lines whose height fits the
 * text area (`inner`), as a block anchored by `anchor`; every line moves with the block. When no
 * line fits, the first line shows (`tall`). Columns and mirrored vertical text keep their places
 * and show the lines inside the text area.
 */
function fittingLines(
  body: BodyProps,
  lines: readonly Line[],
  inner: number,
  contentHeight: number
): { lines: readonly Line[]; shown: Line[]; tall: boolean } | undefined {
  if (lines.length === 0) return undefined;
  const mirrored = body.vert === 'wordArtVert' || body.vert === 'mongolianVert';
  if (body.numCol > 1 || mirrored) {
    // Mirrored text places its lines from the other side of the frame (`columnLines`).
    const top = mirrored ? body.bIns : body.tIns;
    const end = top + inner;
    const fits = (l: Line): boolean =>
      l.top >= top - FIT_TOLERANCE && l.top + l.height <= end + FIT_TOLERANCE;
    if (lines.every(fits)) return undefined;
    const kept = lines.filter(fits);
    return { lines, shown: kept.length > 0 ? kept : [lines[0]], tall: kept.length === 0 };
  }
  // The places before anchoring: anchoring moved every line by `shift`.
  const shift = body.tIns + anchorOffset(body.anchor, inner, contentHeight);
  let count = 0;
  while (
    count < lines.length &&
    lines[count].top - shift + lines[count].height <= inner + FIT_TOLERANCE
  )
    count += 1;
  if (count === lines.length) return undefined;
  const n = Math.max(1, count);
  const block = lines[n - 1].top - shift + lines[n - 1].height;
  const dy = body.tIns + anchorOffset(body.anchor, inner, block) - shift;
  const moved = dy === 0 ? lines : shiftLines(lines, dy);
  return { lines: moved, shown: moved.slice(0, n), tall: count === 0 };
}

/**
 * `lines` with an ellipsis at the end of the last line that shows a character. It marks that
 * there is text that is not visible (20.1.10.84): an empty line after it shows nothing to mark.
 */
function markLast(
  lines: readonly Line[],
  columnOf: (line: Line) => Column,
  measurer: TextMeasurer
): Line[] {
  const out = [...lines];
  let last = out.length - 1;
  while (last >= 0 && !showsText(out[last])) last -= 1;
  if (last >= 0) {
    const [left, right] = columnOf(out[last]);
    out[last] = withEllipsis(out[last], left, right, measurer);
  }
  return out;
}

/**
 * `line` with an ellipsis after its last visible character, in the format of the run that ends
 * the line. When the ellipsis does not fit before `right`, the line loses characters from its
 * end until it fits. A line in visual order (`Line.bidi`) keeps its characters and takes the
 * ellipsis at its visual end: the right end in a left-to-right paragraph, the left end in a
 * right-to-left one, kept inside the column from `left` to `right`.
 */
function withEllipsis(line: Line, left: number, right: number, measurer: TextMeasurer): Line {
  const textRuns = line.runs.filter((r) => isText(r) && r.text.length > 0);
  const model = textRuns[textRuns.length - 1];
  if (!model) return line;
  const width = (run: Pick<GlyphRun, 'face' | 'sizePt'>): number =>
    ellipsisAdvance(run.face, run.sizePt, measurer);
  if (line.bidi) {
    const rtl = line.bidi.paragraphRtl;
    // The run at the visual end: the leftmost or the rightmost one.
    let end = textRuns[0];
    for (const r of textRuns)
      if (rtl ? r.x[0] < end.x[0] : r.x[r.x.length - 1] > end.x[end.x.length - 1]) end = r;
    const w = width(end);
    // The ellipsis stays inside the column, over the line's end when the line fills it.
    const x = rtl
      ? Math.max(end.x[0] - w, left)
      : Math.min(end.x[end.x.length - 1], Math.max(left, right - w));
    return { ...line, runs: [...line.runs, ellipsisRun(end, x, w, line.end)] };
  }
  let runs = [...line.runs];
  for (;;) {
    // The last run with a visible character, and the end of that character.
    let at = -1;
    let units = 0;
    for (let i = runs.length - 1; i >= 0 && at < 0; i -= 1) {
      const r = runs[i];
      if (!isText(r)) continue;
      for (let k = r.text.length - 1; k >= 0; k -= 1)
        if (!trims(r.text[k])) {
          at = i;
          units = k + 1;
          break;
        }
    }
    const tail = at >= 0 ? runs[at] : model;
    const end = at >= 0 ? runs[at].x[units] : lineStart(runs, line);
    const w = width(tail);
    // Cut a character only while one is left, so the line never loses its first word to a
    // frame narrower than one character and the ellipsis.
    if (end + w <= right + FIT_TOLERANCE || at < 0 || !cuttable(runs, at)) {
      // The spaces after the last visible character do not paint: the ellipsis takes their place.
      const kept =
        at >= 0 ? [...runs.slice(0, at), trimmed(runs[at], units)] : runs.filter((r) => !isText(r));
      return withRuns(line, [...kept, ellipsisRun(tail, end, w, line.end)]);
    }
    runs = cutLast(runs, at);
  }
}

/**
 * `line` with `runs`, the last of them the ellipsis: the equation marks of the runs that are
 * left, and caret stops up to the last character that is left, so a press on the ellipsis
 * lands after that character, not in the text it hides.
 */
function withRuns(line: Line, runs: readonly GlyphRun[]): Line {
  let end = line.start;
  for (const r of runs.slice(0, -1)) if (isText(r)) end = Math.max(end, r.start + r.text.length);
  // An equation's glyph runs hold more characters than its one source unit.
  end = Math.min(end, line.end);
  const caretX = line.caretX.slice(0, end - line.start + 1);
  const cut = { ...line, runs, end, caretX: caretX.length > 0 ? caretX : line.caretX };
  if (!line.marks) return cut;
  const kept = new Set(runs.map((r) => r.runIndex));
  return { ...cut, marks: line.marks.filter((m) => kept.has(m.runIndex)) };
}

/** The x where a line's text starts: its first unit, after a bullet. */
function lineStart(runs: readonly GlyphRun[], line: Line): number {
  const first = runs.find((r) => r.kind === 'text');
  return first?.x[0] ?? line.caretX[0] ?? 0;
}

/** The first `units` units of `run`. A shaped run keeps its glyphs and all its units. */
function trimmed(run: GlyphRun, units: number): GlyphRun {
  if (run.glyphs || units >= run.text.length) return run;
  return { ...run, text: run.text.slice(0, units), x: run.x.slice(0, units + 1) };
}

/** Whether the run at `at` (or one before it) has a character that can go. */
function cuttable(runs: readonly GlyphRun[], at: number): boolean {
  const textUnits = runs
    .slice(0, at + 1)
    .filter((r) => r.kind === 'text' && !r.picture)
    .reduce((n, r) => n + r.text.length, 0);
  return textUnits > 1;
}

/**
 * `runs` with the last cluster of the run at `at` removed. A shaped run
 * (contextual glyphs) cannot lose one unit: it goes whole.
 */
function cutLast(runs: readonly GlyphRun[], at: number): GlyphRun[] {
  const r = runs[at];
  const out = runs.slice(0, at);
  if (r.glyphs || r.text.length <= 1) return out;
  let n = r.text.length - 1;
  // Keep whole grapheme clusters: a cluster's advance sits on its first unit, and its other
  // units (a low surrogate, a combining mark, a joined emoji) have none.
  while (n > 0 && r.x[n + 1] === r.x[n]) n -= 1;
  if (n <= 0) return out;
  out.push({ ...r, text: r.text.slice(0, n), x: r.x.slice(0, n + 1) });
  return out;
}

/** The ellipsis as a run in the format of `model`, from `x` and `width` wide. */
function ellipsisRun(model: GlyphRun, x: number, width: number, start: number): GlyphRun {
  // The ellipsis is no link: a click on it follows none.
  const { hyperlink: _link, hyperlinkAction: _action, ...props } = model.props;
  return {
    kind: 'text',
    text: OVERFLOW_ELLIPSIS,
    x: [x, x + width],
    face: model.face,
    sizePt: model.sizePt,
    rise: model.rise,
    props,
    runIndex: model.runIndex,
    start,
  };
}

/** The advance of the ellipsis in `face` at `sizePt`, EMU. */
function ellipsisAdvance(face: ResolvedFace, sizePt: number, measurer: TextMeasurer): number {
  const em = measurer.advances(face, OVERFLOW_ELLIPSIS)[0] ?? 0;
  return em * sizePt * EMU_PER_PT;
}

/**
 * The lines that show: with the body's own `vertOverflow`, the lines that fit; with an
 * inherited one, the lines that reach into the frame. Every line otherwise.
 * @internal
 */
export function paintedLines(layout: TextLayout): readonly Line[] {
  const o = layout.overflow;
  if (!o) return layout.lines;
  const lines = o.painted ?? layout.lines;
  if (!o.clipY) return lines;
  const h = layout.box.height;
  return lines.filter((l) => l.top < h && l.top + l.height > 0);
}

/**
 * The rectangle that text paint is cut to, in the text frame (EMU from the frame's top left,
 * before the frame's turn): the frame on each axis that clips, and beyond any slide on an axis
 * that does not. Undefined when nothing clips.
 * @internal
 */
export function textClip(
  layout: TextLayout
): { x: number; y: number; width: number; height: number } | undefined {
  const o = layout.overflow;
  if (!o || (!o.clipX && !o.clipY)) return undefined;
  const { width, height } = layout.box;
  return {
    x: o.clipX ? 0 : -UNCLIPPED,
    y: o.clipY ? 0 : -UNCLIPPED,
    width: o.clipX ? width : 2 * UNCLIPPED,
    height: o.clipY ? height : 2 * UNCLIPPED,
  };
}

/**
 * `layout` as paint draws it: the lines that show (`paintedLines`) in place of all its lines.
 * A line that an inherited value cuts paints whole, and the clip (`textClip`) hides its cut
 * part. Its `overflow` stays, for the clip.
 * @internal
 */
export function paintedLayout(layout: TextLayout): TextLayout {
  if (!layout.overflow?.painted && !layout.overflow?.clipY) return layout;
  return { ...layout, lines: paintedLines(layout) };
}
