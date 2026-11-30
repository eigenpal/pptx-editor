// Anchoring of laid-out text (vertical anchoring and `anchorCtr`), shared by text layout and
// table layout. Internal to the layout lane (not exported from `layout/index.ts`).

import type { BodyProps } from '../../cascade/index.ts';
import { shiftLineBidi, type LineBidi } from './line-visual-order.ts';
import type { GlyphRun, Line, LineMark, TextLayout } from './text-layout.ts';

/**
 * How far anchoring moves text down inside the inner box (insets excluded). `just` and `dist`
 * of `a:bodyPr@anchor` (CT_TextBodyProperties, ECMA-376 Part 1, 21.1.2.1.1) and `a:tcPr@anchor`
 * (CT_TableCellProperties, 21.1.3.17), of type `ST_TextAnchoringType` (20.1.10.60), place the
 * text as `b` does. This holds in horizontal text, in `vert` and `vert270` text, and in table
 * cells, with one line or more: the reference PDF of `anchor-ctr` (slides 1, 2, 4, and 5) shows
 * no line or letter spacing. The standard describes spaced lines and letters, which reference
 * PDFs do not show.
 */
export function anchorOffset(
  anchor: BodyProps['anchor'],
  innerHeight: number,
  contentHeight: number
): number {
  if (anchor === 'ctr') return (innerHeight - contentHeight) / 2;
  if (anchor === 'b' || anchor === 'just' || anchor === 'dist') return innerHeight - contentHeight;
  return 0;
}

/** Lines moved down by `dy`. Position arrays are shared, not copied. */
export function shiftLines(lines: readonly Line[], dy: number): Line[] {
  return lines.map((l) => ({ ...l, top: l.top + dy, baseline: l.baseline + dy }));
}

/** `vert` values that lay text out in the swapped frame (its width is the box height). */
export const ROTATED_VERT: ReadonlySet<string> = new Set([
  'vert',
  'vert270',
  'eaVert',
  'wordArtVert',
  'wordArtVertRtl',
  'mongolianVert',
]);

/**
 * A body with its insets in the frame that its text lays out in. Each inset stays on its side
 * of the shape: in `vert` text, whose frame turns 90° clockwise, the line starts at `tIns` and
 * the text top is at `rIns`; `vert270` turns the other way. Reference PDFs of
 * `text-direction` and `vertical-columns`: the lines start 3.6 pt (`tIns`, `bIns`) from the
 * box edge, and the first baseline is 7.2 pt (`lIns`, `rIns`) plus the line's own offset in.
 * DOCX Editor's `cellFlowBox` (`packages/core/src/layout/table-cell-text-direction.ts`) maps
 * the margins of a `btLr` cell, the `vert270` of a table, the same way.
 * @internal
 */
export function frameInsets(body: BodyProps): BodyProps {
  if (!ROTATED_VERT.has(body.vert)) return body;
  const { lIns, tIns, rIns, bIns } = body;
  if (body.vert === 'vert270') return { ...body, lIns: bIns, tIns: lIns, rIns: tIns, bIns: rIns };
  // `wordArtVert` and `mongolianVert` lay out as `wordArtVertRtl` and `vert` with their lines
  // mirrored (`columnLines`), so the first line takes `lIns`.
  if (body.vert === 'wordArtVert' || body.vert === 'mongolianVert')
    return { ...body, lIns: tIns, tIns: lIns, rIns: bIns, bIns: rIns };
  return { ...body, lIns: tIns, tIns: rIns, rIns: bIns, bIns: lIns };
}

/**
 * The advance of each stacked letter (`wordArtVert`, `wordArtVertRtl`), in ems. Measured on the
 * reference PDF of `text-direction` (16 pt) and on `STACK` of `vertical-east-asian` (32 pt
 * bold): 22.76 and 45.6 pt from one letter to the next.
 * @internal
 */
export const STACKED_LETTER_EM = 1.425;

/**
 * The lines of a frame turned 90° clockwise, in the order that `vert` places them. In
 * `wordArtVert` and `mongolianVert` the lines run from the left edge of the shape, so their
 * places mirror in the frame; the glyphs keep their turn. Stacked text (`wordArtVert`,
 * `wordArtVertRtl`) centers each letter in a square cell of its advance at the line's start
 * edge; the line's `baseline` is then the axis through those centers, which the paint reads
 * (ECMA-376 Part 1, 20.1.10.83). Reference PDFs of `text-direction` and
 * `vertical-east-asian`: stacked letters are within 1.8 pt of the reference across the line.
 * @internal
 */
export function columnLines(lines: readonly Line[], vert: string, frameHeight: number): Line[] {
  const stacked = vert === 'wordArtVert' || vert === 'wordArtVertRtl';
  const mirror = vert === 'wordArtVert' || vert === 'mongolianVert';
  if (!stacked && !mirror) return [...lines];
  return lines.map((l) => {
    const top = mirror ? frameHeight - l.top - l.height : l.top;
    if (!stacked) return { ...l, top, baseline: top + l.baseline - l.top };
    let size = 0;
    for (const r of l.runs) size = Math.max(size, r.sizePt);
    const half = (STACKED_LETTER_EM * size * 12_700) / 2;
    return { ...l, top, baseline: mirror ? top + l.height - half : top + half };
  });
}

/**
 * Whether a body's lines do not depend on its box height: not laid out in the swapped frame,
 * one column (columns flow by height), and no own `vertOverflow` (the lines that show depend
 * on it).
 */
export function heightIndependent(body: BodyProps): boolean {
  return (
    body.numCol <= 1 &&
    !ROTATED_VERT.has(body.vert) &&
    (!body.vertOverflow || !!body.vertOverflowInherited)
  );
}

/**
 * A layout made in a box of one height, moved to a box of the same width at another place and
 * height. Valid only for `heightIndependent` bodies: then only the box and the anchoring
 * change, and the result equals laying the text out again in the new box.
 */
export function placeTextLayout(
  text: TextLayout,
  body: BodyProps,
  rect: { x: number; y: number; width: number; height: number }
): TextLayout {
  const inner = (h: number): number => Math.max(0, h - body.tIns - body.bIns);
  const content = text.contentHeight - body.tIns - body.bIns;
  const dy =
    anchorOffset(body.anchor, inner(rect.height), content) -
    anchorOffset(body.anchor, inner(text.box.height), content);
  // The clipped axes are the frame's (`textClip`), so they move with it.
  return {
    ...text,
    box: { x: rect.x, y: rect.y, width: rect.width, height: rect.height },
    lines: dy === 0 ? text.lines : shiftLines(text.lines, dy),
  };
}

/** A line moved right by `dx`: its carets, runs, visual order, marks, and pending bullet. */
export function moveLine(line: Line, dx: number): Line {
  if (dx === 0) return line;
  const move = (r: GlyphRun): GlyphRun => ({ ...r, x: r.x.map((v) => v + dx) });
  return {
    ...line,
    caretX: line.caretX.map((v) => v + dx),
    ...(line.bidi ? { bidi: shiftLineBidi(line.bidi, dx) } : {}),
    runs: line.runs.map(move),
    ...(line.marks ? { marks: line.marks.map((m) => moveMark(m, dx)) } : {}),
    ...(line.pendingBullet ? { pendingBullet: move(line.pendingBullet) } : {}),
  };
}

/** A mark moved right by `dx`. */
export function moveMark(mark: LineMark, dx: number): LineMark {
  if (dx === 0) return mark;
  return {
    ...mark,
    commands: mark.commands.map((c) => {
      if (c.op === 'Z') return c;
      if (c.op === 'Q') return { ...c, x1: c.x1 + dx, x: c.x + dx };
      if (c.op === 'C') return { ...c, x1: c.x1 + dx, x2: c.x2 + dx, x: c.x + dx };
      return { ...c, x: c.x + dx };
    }),
  };
}

/**
 * The left and right edges of the visible units and bullet for a:bodyPr/@anchorCtr
 * (CT_TextBodyProperties, ECMA-376 Part 1, 21.1.2.1.1). A right-to-left line ends at its
 * `rtlEdge`, not at the column width, so `cut` moves its extent as if it ended at the column
 * width: then a line from inset to inset does not move.
 * @internal
 */
export function drawnExtent(
  caretX: readonly number[],
  bidi: LineBidi | undefined,
  first: number,
  end: number,
  marker: GlyphRun | null,
  cut: number
): [number, number] | null {
  let lo = Infinity;
  let hi = -Infinity;
  if (bidi) {
    // Logical neighbors can sit at opposite visual edges. Check both edges of each visible unit.
    for (let i = first; i < end; i += 1) {
      lo = Math.min(lo, caretX[i], bidi.trailingX[i]);
      hi = Math.max(hi, caretX[i], bidi.trailingX[i]);
    }
  } else if (first < end) {
    lo = caretX[first];
    hi = caretX[end];
  }
  if (marker) {
    const [a, b] = [marker.x[0], marker.x[marker.x.length - 1]];
    lo = Math.min(lo, a, b);
    hi = Math.max(hi, a, b);
  }
  return lo <= hi ? [lo + cut, hi + cut] : null;
}

/**
 * Lines moved so that the smallest box that holds their text is centered in the column:
 * `a:bodyPr@anchorCtr` (CT_TextBodyProperties, ECMA-376 Part 1, 21.1.2.1.1) and
 * `a:tcPr@anchorCtr` (CT_TableCellProperties, 21.1.3.17). That box spans the text that the lines
 * draw at their places in the column (`extents`, x from the frame's left edge), bullets
 * included, and every line moves by the same amount. Lines aligned to both sides, or a
 * justified line, span the column, so nothing moves. Unwrapped text wider than its box centers
 * on the box; wrapped text never moves past an inset. In vertical text the box centers along
 * the lines, in the frame that they lay out in. Text in columns does not move (the caller's
 * part). The reference PDF of `anchor-ctr` (slides 1 to 6) shows each case.
 * @internal
 */
export function centerTextBox(
  lines: Line[],
  extents: readonly (readonly [number, number] | null)[],
  lIns: number,
  colW: number,
  wrap: boolean
): Line[] {
  let lo = Infinity;
  let hi = -Infinity;
  for (const e of extents) {
    if (!e) continue;
    lo = Math.min(lo, e[0]);
    hi = Math.max(hi, e[1]);
  }
  if (lo > hi) return lines;
  // A centered box no wider than the column stays inside the insets.
  if (wrap && hi - lo > colW) return lines;
  const dx = lIns + colW / 2 - (lo + hi) / 2;
  return dx === 0 ? lines : lines.map((line) => moveLine(line, dx));
}
