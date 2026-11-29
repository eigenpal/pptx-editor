// The line model, in ONE module so calibration against the reference PDF output
// changes one place.
//
// Calibrated on 31 October 2026 against glyph origins in the reference PDFs: the
// fixtures (`line-model` holds the edge cases) and the 100-deck smoke set of eigenpal/pptx-eval
// (99 decks with references). The rules:
//
// - Percent spacing (`a:spcPct`) advances `pct × 1.2 ×` the largest font size on the line, for
//   the 11 Latin faces measured. Exact spacing (`a:spcPts`) advances the value rounded to a whole
//   point.
// - `lnSpcReduction` (`a:normAutofit`) is subtracted from the percentage: 110 % with a 10 %
//   reduction is 100 %. `fontScale` gives each run a whole-point size, rounded half up.
// - At the single line (1.2 × size), the baseline sits at the face's ascent share of the line.
//   Above it, for percent and exact spacing alike, the extra space goes 75 % above the
//   baseline, and the baseline sits at most at 75 % of the line box. Below it, the face's
//   descent stays below the baseline (a smaller line loses space above the text), but never
//   more than 25 % of the line box; a face with an ascent share under 75 % loses 75 % of the
//   space above the baseline, as a taller line gains it. A face with an ascent share of 75 % or more places every
//   line at 75 % of the box above the single line. The
//   face's ascent and descent are the `OS/2` values that fsSelection bit 7 selects
//   (`os2LineExtents` in `face-line-metrics.ts`), or the table values of a missing face.
// - Each baseline rounds to a whole point from the top of the text (its column top with
//   columns), before vertical anchoring (`placeBaseline`). ECMA-376 does not say this; the
//   reference PDFs show it on every fixture (`line-model`, `spacing`, `paragraph-format`,
//   `autofit`, `vertical-columns`): every laid-out line is then within 0.12 pt of the PDF glyph
//   origin, the half step of the 1/300 in grid that the PDF stores origins on. Table cells
//   round from their own text top too: 39 of 43 cell lines of `tables/1`, `tables/2`, and
//   `table-editing` are within 0.12 pt (0.35 pt at most without the rounding). The 4 others
//   are the first column of `tables/2` (the table style's major face, bold italic), which the
//   PDF puts one grid step above the other cells of its row; the rounding moves them from
//   0.04 pt to 0.36 pt off.
// - Each column starts a whole number of points right of the first column (`placeColumn`), as
//   each baseline sits a whole number of points below its column top. ECMA-376 does not say
//   this; the reference PDF of `text-direction` shows it for three columns with a gap and two
//   columns without one: the column starts are then within 0.01 pt of the PDF glyph origins.
// - Diagram text (`dsp:txBody`, ECMA-376 Part 1, 21.4) has another single line: the face's
//   ascent plus descent (the values above), not 1.2 × the size. Percent spacing and the baseline
//   rules above then take that line (`LineBasis`). Measured on 6 November 2026 on the reference
//   PDF of `diagrams` and on the same target diagram laid out at three other frame sizes, at
//   15 to 34 pt with 90 % spacing: all 45 lines are within 0.12 pt, against up to 0.91 pt with
//   1.2 × the size. Plain shapes with the same text body keep 1.2 × the size.

import type { FaceMetrics } from './measurer.ts';

/** Line pitch multiplier for 100% spacing. */
export const SINGLE_LINE_FACTOR = 1.2;

/**
 * Share of the line box above the baseline when the box is taller than the single line, for
 * percent and exact spacing alike.
 */
const LOOSE_BASELINE_SHARE = 0.75;

const EMU_PER_PT = 12_700;

/** The effective percentage: `lnSpcReduction` is subtracted from the stored percentage. */
function effectivePct(pct: number, reduction: number): number {
  return Math.max(0, pct - reduction);
}

/**
 * A run size (points) under `a:normAutofit/@fontScale`: whole points, half up.
 * @internal
 */
export function autofitSizePt(sizePt: number, fontScale: number): number {
  if (fontScale >= 1) return sizePt;
  // The epsilon keeps products such as 20 × 0.475 = 9.4999… on the half-up side.
  return Math.max(1, Math.floor(sizePt * fontScale + 0.5 + 1e-9));
}

/**
 * Line box height (points) for a line whose largest font is `sizePt`. Exact spacing rounds to a
 * whole point; `reduction` (`lnSpcReduction`) is subtracted from a percentage.
 */
export function lineHeightPt(
  sizePt: number,
  spacing: { pct: number } | { pts: number },
  reduction: number
): number {
  return lineHeightInPt(SINGLE_LINE_FACTOR * sizePt, spacing, reduction);
}

/**
 * What a text body's single line is: 1.2 × the size (`size`), or the face's ascent plus
 * descent (`face`, diagram text).
 * @internal
 */
export type LineBasis = 'size' | 'face';

/**
 * The single line (points) of a line whose largest font is `sizePt` in a face with `metrics`.
 * @internal
 */
export function singleLinePt(sizePt: number, metrics: FaceMetrics, basis: LineBasis): number {
  return basis === 'face'
    ? sizePt * Math.max(0.01, metrics.ascent + metrics.descent)
    : SINGLE_LINE_FACTOR * sizePt;
}

/**
 * `lineHeightPt` for a single line of `singlePt` points (`singleLinePt`).
 * @internal
 */
export function lineHeightInPt(
  singlePt: number,
  spacing: { pct: number } | { pts: number },
  reduction: number
): number {
  if ('pts' in spacing) return Math.round(spacing.pts / 100);
  return singlePt * effectivePct(spacing.pct, reduction);
}

/** Distance from the line box top to the baseline (points), before rounding. */
export function baselineOffsetPt(sizePt: number, lineHeight: number, metrics: FaceMetrics): number;
/**
 * Distance from the line box top to the baseline (points), before rounding.
 * @deprecated The spacing is ignored: the line height decides. Call without it.
 */
export function baselineOffsetPt(
  sizePt: number,
  lineHeight: number,
  metrics: FaceMetrics,
  spacing: { pct: number } | { pts: number }
): number;
export function baselineOffsetPt(
  sizePt: number,
  lineHeight: number,
  metrics: FaceMetrics,
  _spacing?: { pct: number } | { pts: number }
): number {
  return baselineInLinePt(SINGLE_LINE_FACTOR * sizePt, lineHeight, metrics);
}

/**
 * `baselineOffsetPt` for a single line of `single` points (`singleLinePt`).
 * @internal
 */
export function baselineInLinePt(single: number, lineHeight: number, metrics: FaceMetrics): number {
  const loose = lineHeight * LOOSE_BASELINE_SHARE;
  const share = metrics.ascent / Math.max(0.01, metrics.ascent + metrics.descent);
  // Taller than the single line: the extra space goes 75 % above the baseline, but the
  // baseline never sits below 75 % of the box. A face whose ascent share is under 75 % keeps
  // its own share of the single line (Cordia New, win share 0.648, and Gabriola, typo share
  // 0.684, at 1.5 lines: 0 of 51 lines missed, against 51 of 51 with 75 % of the box).
  if (lineHeight > single + 1e-9)
    return Math.min(loose, LOOSE_BASELINE_SHARE * (lineHeight - single) + single * share);
  const fit = lineHeight - single * (1 - share);
  // The single line puts the baseline at the face's ascent share, also below 75 % (Cordia New
  // and Gabriola at single spacing: 0 of 178 lines missed, against 178 of 178 with the 75 %
  // floor). A tighter line keeps the face's descent below the baseline, but at most 25 % of the
  // box, as measured on Latin faces. A face under 75 % loses 75 % of the space from above the
  // baseline, as a taller line gains it (Noto Sans Arabic, typo share 0.651, at 90 %, 20 and
  // 36 pt: the 26 lines of `rtl-text` are within 0.12 pt, against up to 4 pt with the 25 %
  // limit). Both rules give 75 % of the box at a share of 75 %.
  if (lineHeight < single - 1e-9)
    return Math.max(
      fit,
      Math.min(loose, LOOSE_BASELINE_SHARE * (lineHeight - single) + single * share)
    );
  return fit;
}

/**
 * A baseline, in EMU from the top of the text, rounded to a whole point (12,700 EMU), as
 * measured on reference PDFs. Returns EMU.
 * @internal
 */
export function roundToWholePoint(emu: number): number {
  return Math.round(emu / EMU_PER_PT) * EMU_PER_PT;
}

/**
 * Whether layout rounds baselines to whole points, as measured on reference PDFs. On: every
 * line-checked fixture line is then within 0.12 pt of the PDF glyph origin; off, lines are up
 * to 0.61 pt off. Table cells: see the file header. Kept as a constant so `bun run fidelity:calibrate` can report the model it measures.
 * @internal
 */
export const WHOLE_POINT_BASELINES = true;

/** A baseline in EMU from the top of the text, placed as `WHOLE_POINT_BASELINES` says. @internal */
export function placeBaseline(emu: number): number {
  return WHOLE_POINT_BASELINES ? roundToWholePoint(emu) : emu;
}

/**
 * The left edge of column `column` (0-based), in EMU from the left edge of the first column:
 * `column` times the column width plus the gap (`spcCol`), rounded to a whole point, as
 * baselines round from the column top (`placeBaseline`). ECMA-376 Part 1, 21.1.2.1.1 (bodyPr)
 * gives the gap but no grid. Reference PDF of `text-direction`: the columns of a 6 in box start
 * 146 and 293 pt (three columns, 0.3 in gap) and 209 pt (two columns, no gap) right of the
 * first column, where the exact steps are 146.4, 292.8, and 208.8 pt.
 * @internal
 */
export function placeColumn(column: number, columnWidth: number, gap: number): number {
  const emu = column * (columnWidth + gap);
  return WHOLE_POINT_BASELINES ? roundToWholePoint(emu) : emu;
}

/**
 * Paragraph spacing (`spcBef`/`spcAft`) in points. Points round to a whole point, as exact line
 * spacing does. Percent is of 1.2 × the first run size and does not round.
 */
export function paragraphSpacingPt(
  spacing: { pct: number } | { pts: number },
  sizePt: number
): number {
  if ('pts' in spacing) return Math.round(spacing.pts / 100);
  return spacing.pct * SINGLE_LINE_FACTOR * sizePt;
}

/**
 * Small caps (`cap="small"`) draw lowercase letters as capitals at this fraction of the run
 * size. Measured on glyph advances in reference PDFs at 9 to 41 pt: the capitals advance by
 * 0.8 of the size, within 0.01. In a superscript or subscript, the capitals keep the script size
 * (`caps-scripts`).
 */
export const SMALL_CAPS_SCALE = 0.8;

/**
 * A superscript or subscript (`baseline` ≠ 0) draws at this fraction of the run size, whatever
 * its offset. Measured on glyph advances in reference PDFs at 9 to 41 pt, and at offsets from
 * -50 % to 80 % (`caps-scripts`): two thirds of the size, within 0.01.
 */
export const SCRIPT_SIZE_SCALE = 2 / 3;

/**
 * The rise of a run with a `baseline` offset (a percentage of the run size), in EMU:
 * positive is up. ECMA-376 Part 1, 21.1.2.3.9 (rPr, `CT_TextCharacterProperties`) gives
 * `baseline` as a percentage of the font size (`ST_Percentage`, 20.1.10.40), and no grid.
 * A superscript rises the offset rounded to a whole point, half up: the
 * reference PDFs of `caps-scripts`, `font-effects`, and `text-runs` put every superscript
 * baseline a whole number of points from the text top, on the grid of the line baselines
 * (`roundToWholePoint`), at 10 % to 80 % and 10 to 60 pt (15 baselines, within 0.12 pt).
 * A subscript returns the exact drop here. The line placement puts it on the grid from the
 * unrounded line baseline (`subscriptRise`).
 * @internal
 */
export function scriptRise(baseline: number, runSizePt: number): number {
  const pt = (baseline / 100) * runSizePt;
  return (baseline > 0 && WHOLE_POINT_BASELINES ? Math.round(pt) : pt) * EMU_PER_PT;
}

/**
 * How much less than its exact offset a subscript drops, in points, before it rounds to the
 * grid (`subscriptRise`). Measured on the glyph origins of the reference PDFs of
 * `caps-scripts`, `font-effects`, and `text-runs` (13 subscripts, 10 to 60 pt, -10 % to
 * -50 %): every value from 1.13 to 1.16 pt puts all 13 baselines within 0.12 pt. No
 * constant fits when the drop starts from the rounded baseline.
 * @internal
 */
export const SUBSCRIPT_LIFT_PT = 1.14;

/**
 * The rise (EMU, negative is down) of a subscript that drops `drop` EMU, on a line whose
 * unrounded baseline is `baseline` EMU from the text top (its column top with columns). The
 * subscript baseline is the unrounded line baseline plus the drop less `SUBSCRIPT_LIFT_PT`,
 * rounded to a whole point from the text top, as the line baseline is (`placeBaseline`). The
 * rise is measured from the rounded line baseline, and a subscript never rises.
 *
 * ECMA-376 does not say this. Reference PDFs of `caps-scripts`, `font-effects`, and
 * `text-runs` (Carlito, 90 % line spacing): the subscripts drop 2, 3, 3, 5, 7, 10, and 14 pt
 * below the line baseline at 10, 14, 18, 24, 32, 44, and 60 pt at -25 %, where the exact
 * drops are 2.5, 3.5, 4.5, 6, 8, 11, and 15 pt. At 18 pt they drop 1, 3, 6, and 8 pt at -10 %,
 * -25 %, -40 %, and -50 %. The rule gives all 13, within 0.12 pt.
 * @internal
 */
export function subscriptRise(drop: number, baseline: number): number {
  if (!WHOLE_POINT_BASELINES) return -drop;
  const placed = roundToWholePoint(baseline);
  const sub = roundToWholePoint(baseline + drop - SUBSCRIPT_LIFT_PT * EMU_PER_PT);
  return Math.min(0, placed - sub);
}

/**
 * `runs` of a line with each subscript text run at its `subscriptRise`. `baseline` is the
 * unrounded line baseline from the text top (its column top with columns). A subscript run
 * comes in with its exact drop (`scriptRise`). `sources` are the runs of the paragraph: an
 * equation glyph keeps the rise of its equation layout.
 * @internal
 */
export function placeSubscripts<
  R extends {
    readonly rise: number;
    readonly runIndex: number;
    readonly props: { readonly baseline: number };
  },
>(runs: readonly R[], baseline: number, sources: readonly { readonly kind: string }[]): R[] {
  return runs.map((r) =>
    r.props.baseline < 0 && r.runIndex >= 0 && sources[r.runIndex]?.kind !== 'math'
      ? { ...r, rise: subscriptRise(-r.rise, baseline) }
      : r
  );
}
