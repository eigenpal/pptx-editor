// Text that does not fit its frame: `a:bodyPr@vertOverflow` (ST_TextVertOverflowType,
// ECMA-376 Part 1, 20.1.10.84) and `@horzOverflow` (ST_TextHorzOverflowType, 20.1.10.69) of
// CT_TextBodyProperties (21.1.2.1.1), and `a:tcPr@horzOverflow` of CT_TableCellProperties
// (21.1.3.17). Layout decides what paints; the SVG paint and the PDF export read the same
// result (`paintedLines`, `textClip`), so both draw the same lines.

import type { BodyProps } from '../../cascade/index.ts';
import { placeColumn } from './line-metrics.ts';
import type { ResolvedFace, TextMeasurer } from './measurer.ts';
import type { GlyphRun, Line, TextLayout } from './text-layout.ts';

const EMU_PER_PT = 12_700;
/** The ellipsis that marks hidden text: U+2026 HORIZONTAL ELLIPSIS. */
export const OVERFLOW_ELLIPSIS = '…';
/** A line fits when it is inside the text area within this tolerance (EMU, 0.01 pt). */
const FIT_TOLERANCE = 127;
/** The extent of an axis that does not clip, EMU: beyond any coordinate of a slide. */
const UNCLIPPED = 1e9;

/** What paint does with the text that does not fit its frame. */
export interface TextOverflow {
  /** The text is cut off at the left and right edges of the frame (`horzOverflow="clip"`). */
  readonly clipX: boolean;
  /** The text is cut off at the top and bottom edges of the frame (`vertOverflow="clip"`). */
  readonly clipY: boolean;
  /**
   * The lines that paint, when `vertOverflow="ellipsis"` hides lines that do not fit: the
   * lines inside the text area, the last of them marked with an ellipsis. `TextLayout.lines`
   * keeps every line, for the caret and the selection.
   */
  readonly painted?: readonly Line[];
}

/**
 * The overflow of laid-out lines in a frame of `frameHeight` (EMU), with `body`'s insets in the
 * frame (`frameInsets`) and columns `columnWidth` wide. Undefined when all text paints and
 * nothing clips.
 * @internal
 */
export function textOverflow(
  body: BodyProps,
  lines: readonly Line[],
  frameHeight: number,
  columnWidth: number,
  measurer: TextMeasurer
): TextOverflow | undefined {
  // The right edge of a line's column. An unwrapped line has none: the ellipsis follows it.
  const rightOf = (line: Line): number =>
    body.wrap === 'square'
      ? body.lIns + placeColumn(line.column, columnWidth, body.spcCol) + columnWidth
      : Infinity;
  const clipX = body.horzOverflow === 'clip';
  const clipY = body.vertOverflow === 'clip';
  const painted =
    body.vertOverflow === 'ellipsis'
      ? ellipsize(lines, body.tIns, frameHeight - body.bIns, rightOf, measurer)
      : undefined;
  if (!clipX && !clipY && !painted) return undefined;
  return { clipX, clipY, ...(painted ? { painted } : {}) };
}

/**
 * The lines that show with `vertOverflow="ellipsis"`, or undefined when every line fits. A line
 * fits when its line box is inside the text area, from `top` to `bottom` (the frame less its
 * insets). Lines keep their anchored places. The last line that shows ends with an ellipsis,
 * which marks that there is text that is not visible (20.1.10.84). When no line fits, the
 * first line shows, so the text is never wholly gone.
 */
function ellipsize(
  lines: readonly Line[],
  top: number,
  bottom: number,
  rightOf: (line: Line) => number,
  measurer: TextMeasurer
): Line[] | undefined {
  const fits = (l: Line): boolean =>
    l.top >= top - FIT_TOLERANCE && l.top + l.height <= bottom + FIT_TOLERANCE;
  if (lines.every(fits)) return undefined;
  const shown = lines.filter(fits);
  if (shown.length === 0 && lines.length > 0) shown.push(lines[0]);
  const last = shown.length - 1;
  if (last >= 0) shown[last] = withEllipsis(shown[last], rightOf(shown[last]), measurer);
  return shown;
}

/** Whether a unit is a space that a line end trims (a space, a tab, or a line break). */
const trims = (ch: string): boolean => ch === ' ' || ch === '\t' || ch === '\n' || ch === '\v';

/**
 * `line` with an ellipsis after its last visible character, in the format of the run that ends
 * the line. When the ellipsis does not fit before `right`, the line loses characters from its
 * end until it fits. A right-to-left line takes the ellipsis at its left end and keeps its
 * characters.
 */
export function withEllipsis(line: Line, right: number, measurer: TextMeasurer): Line {
  const textRuns = line.runs.filter((r) => r.kind === 'text' && !r.picture && r.text.length > 0);
  const model = textRuns[textRuns.length - 1] ?? line.runs.find((r) => !r.picture);
  if (!model) return line;
  const width = (run: Pick<GlyphRun, 'face' | 'sizePt'>): number =>
    ellipsisAdvance(run.face, run.sizePt, measurer);
  if (line.runs.some((r) => r.rtl)) {
    let left = Infinity;
    for (const r of line.runs) if (r.x.length) left = Math.min(left, r.x[0]);
    if (!Number.isFinite(left)) return line;
    const w = width(model);
    return { ...line, runs: [...line.runs, ellipsisRun(model, left - w, w, line.end)] };
  }
  let runs = [...line.runs];
  for (;;) {
    // The last run with a visible character, and the end of that character.
    let at = -1;
    let units = 0;
    for (let i = runs.length - 1; i >= 0 && at < 0; i -= 1) {
      const r = runs[i];
      if (r.kind !== 'text' || r.picture) continue;
      for (let k = r.text.length - 1; k >= 0; k -= 1)
        if (!trims(r.text[k])) {
          at = i;
          units = k + 1;
          break;
        }
    }
    let end = at >= 0 ? runs[at].x[units] : 0;
    const tail = at >= 0 ? runs[at] : model;
    if (at < 0) end = lineStart(runs, line);
    const w = width(tail);
    // Cut a character only while one is left, so the line never loses its first word to a
    // frame narrower than one character and the ellipsis.
    if (end + w <= right + FIT_TOLERANCE || at < 0 || !cuttable(runs, at)) {
      // The spaces after the last visible character do not paint: the ellipsis takes their place.
      const kept =
        at >= 0
          ? [...runs.slice(0, at), trimmed(runs[at], units)]
          : runs.filter((r) => r.kind !== 'text');
      return { ...line, runs: [...kept, ellipsisRun(tail, end, w, line.end)] };
    }
    runs = cutLast(runs, at);
  }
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
 * `runs` with the last unit of the run at `at` removed (with its trailing spaces). A shaped run
 * (contextual glyphs) cannot lose one unit: it goes whole.
 */
function cutLast(runs: readonly GlyphRun[], at: number): GlyphRun[] {
  const r = runs[at];
  const out = runs.slice(0, at);
  if (r.glyphs || r.text.length <= 1) return out;
  let n = r.text.length - 1;
  // Keep whole UTF-16 pairs.
  if (n > 0 && /[\uDC00-\uDFFF]/.test(r.text[n])) n -= 1;
  if (n <= 0) return out;
  out.push({ ...r, text: r.text.slice(0, n), x: r.x.slice(0, n + 1) });
  return out;
}

/** The ellipsis as a run in the format of `model`, from `x` and `width` wide. */
function ellipsisRun(model: GlyphRun, x: number, width: number, start: number): GlyphRun {
  return {
    kind: 'text',
    text: OVERFLOW_ELLIPSIS,
    x: [x, x + width],
    face: model.face,
    sizePt: model.sizePt,
    rise: model.rise,
    props: model.props,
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
 * The lines that paint: with an ellipsis, the lines that fit; with a vertical clip, the lines
 * that reach into the frame. Every line otherwise.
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
 * `layout` as paint draws it: its painted lines (`paintedLines`) in place of all its lines.
 * Its `overflow` stays, for the clip (`textClip`).
 */
export function paintedLayout(layout: TextLayout): TextLayout {
  if (!layout.overflow?.painted && !layout.overflow?.clipY) return layout;
  return { ...layout, lines: paintedLines(layout) };
}
