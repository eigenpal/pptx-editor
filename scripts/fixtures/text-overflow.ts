// The `text-overflow` fixture: text that is too large for its shape, with each value of
// `a:bodyPr@vertOverflow` (`ST_TextVertOverflowType`, ECMA-376 Part 1, 20.1.10.84) and
// `a:bodyPr@horzOverflow` (`ST_TextHorzOverflowType`, 20.1.10.69), on `CT_TextBodyProperties`
// (21.1.2.1.1). The shapes have top, middle, and bottom anchors, insets of different sizes,
// a turn, vertical text, autofit shrink, values inherited from a layout placeholder, and table
// cells with `a:tcPr@horzOverflow` (21.1.3.17). Each line has its own text, so each one is a
// line of its own in the fidelity check.

import { para, run, shape, solid, type FixtureLayout, type FixtureOptions, type FixtureSlide } from './builder.ts';

const IN = 914_400;

const latin = (font: string): string => `<a:latin typeface="${font}"/>`;
const r = (text: string, size: number, font = 'Carlito'): string => run(text, `sz="${size * 100}"`, latin(font));
const OUTLINE = '<a:ln w="12700"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln>';
const FILLS = ['EEF3FA', 'FDF2E9', 'E8F5E9', 'F3E5F5'] as const;

/** Insets in inches: left, top, right, bottom. */
type Insets = readonly [number, number, number, number];
const INSETS: Insets = [0.15, 0.2, 0.1, 0.3];

const body = (attrs: string, insets: Insets = INSETS, fit = '<a:noAutofit/>'): string =>
  `<a:bodyPr wrap="square" lIns="${Math.round(insets[0] * IN)}" tIns="${Math.round(insets[1] * IN)}" ` +
  `rIns="${Math.round(insets[2] * IN)}" bIns="${Math.round(insets[3] * IN)}"${attrs}>${fit}</a:bodyPr>`;

const box = (o: { id: number; x: number; y: number; cx: number; cy: number; text: string; bodyPr: string; fill?: string; rot?: number }): string =>
  shape({
    id: o.id,
    x: Math.round(o.x * IN),
    y: Math.round(o.y * IN),
    cx: Math.round(o.cx * IN),
    cy: Math.round(o.cy * IN),
    rot: o.rot,
    text: o.text,
    bodyPr: o.bodyPr,
    fill: solid(o.fill ?? FILLS[o.id % FILLS.length]),
    line: OUTLINE,
  });

/** `count` one-line paragraphs, each with its own text. */
const lines = (tag: string, count: number, size = 14, font = 'Carlito'): string =>
  Array.from({ length: count }, (_, i) => para(r(`${tag} line ${i + 1} text`, size, font))).join('');

const PROSE =
  'Several words wrap across many lines in this paragraph, so the last line that fits is ' +
  'followed by more words that do not fit inside the shape at all.';

/** Each vertical overflow value (rows) at each anchor (columns). */
function verticalSlide(): FixtureSlide {
  const values = ['overflow', 'clip', 'ellipsis'] as const;
  const anchors = ['t', 'ctr', 'b'] as const;
  let id = 2;
  const shapes = values.flatMap((value, row) =>
    anchors.map((anchor, col) =>
      box({
        id: id++,
        x: 0.4 + 4.3 * col,
        y: 0.75 + 2.45 * row,
        cx: 3.9,
        cy: 1.15,
        text: lines(`${value.slice(0, 2).toUpperCase()}${anchor}`, 6),
        bodyPr: body(` anchor="${anchor}" vertOverflow="${value}"`),
      })
    )
  );
  return { layout: 'blank', shapes: shapes.join('') };
}

/** Horizontal overflow: unwrapped lines, a long word, both axes, and wrapped prose with an ellipsis. */
function horizontalSlide(): FixtureSlide {
  const noWrap = (attrs: string): string => body(attrs).replace('wrap="square"', 'wrap="none"');
  return {
    layout: 'blank',
    shapes:
      // Unwrapped lines wider than the shape, not clipped.
      box({ id: 3, x: 0.4, y: 2.3, cx: 2.6, cy: 1.4, text: lines('Hover unwrapped long', 3, 16), bodyPr: noWrap(' horzOverflow="overflow"') }) +
      // One word wider than the shape: it does not fit into a line.
      box({ id: 5, x: 9.2, y: 0.4, cx: 2.2, cy: 1.4, text: para(r('Wide', 18)) + para(r('Incomprehensibilities', 28)), bodyPr: body(' horzOverflow="clip"') }) +
      // Unwrapped lines with an ellipsis.
      box({ id: 7, x: 9.2, y: 2.3, cx: 2.6, cy: 1.2, text: lines('Ellipsis unwrapped row', 5, 16), bodyPr: noWrap(' vertOverflow="ellipsis"') }) +
      // Wrapped prose with an ellipsis: the last line that fits ends inside the paragraph.
      box({ id: 8, x: 0.4, y: 4.4, cx: 3.6, cy: 1.5, text: para(r(PROSE, 16)), bodyPr: body(' vertOverflow="ellipsis"') }) +
      // Wrapped prose with an ellipsis, middle anchor, no insets.
      box({ id: 9, x: 4.6, y: 4.4, cx: 3.6, cy: 1.5, text: para(r(PROSE.replace('Several', 'Many'), 16, 'Liberation Sans')), bodyPr: body(' anchor="ctr" vertOverflow="ellipsis"', [0, 0, 0, 0]) }) +
      // Wrapped prose that is clipped, bottom anchor, large insets.
      box({ id: 10, x: 8.8, y: 4.4, cx: 3.6, cy: 1.8, text: para(r(PROSE.replace('Several', 'Some'), 16, 'Liberation Serif')), bodyPr: body(' anchor="b" vertOverflow="clip"', [0.3, 0.35, 0.3, 0.4]) }),
  };
}

/**
 * Horizontal clips, on a slide of their own: each cuts through its lines. A clip keeps the cut
 * text in a reference PDF's text layer, and a browser's print leaves the hidden glyphs out, so
 * the editor lane checks these lines by pixels (a known gap of this slide).
 */
function horizontalClipSlide(): FixtureSlide {
  const noWrap = (attrs: string): string => body(attrs).replace('wrap="square"', 'wrap="none"');
  const centered = '<a:pPr algn="ctr"/>';
  return {
    layout: 'blank',
    shapes:
      // Unwrapped lines wider than the shape: clip cuts them at the frame's right edge.
      box({ id: 2, x: 0.4, y: 0.4, cx: 2.6, cy: 1.4, text: lines('Hclip unwrapped long', 3, 16), bodyPr: noWrap(' horzOverflow="clip"') }) +
      // Centered unwrapped lines spill on both sides; clip cuts both sides.
      box({ id: 3, x: 5.4, y: 0.4, cx: 2.4, cy: 1.4, text: para(r('Centered clipped line spills both ways', 16), centered) + para(r('Second centered clipped row', 16), centered), bodyPr: noWrap(' horzOverflow="clip" anchor="ctr"') }) +
      // Both axes clip: whole lines that fit, cut at the sides.
      box({ id: 4, x: 5.4, y: 2.3, cx: 2.4, cy: 1.2, text: lines('Both clipped axes row', 5, 16), bodyPr: noWrap(' horzOverflow="clip" vertOverflow="clip"') }),
  };
}

/** A turn, vertical text, and autofit shrink. */
function transformSlide(): FixtureSlide {
  const shrink = '<a:normAutofit fontScale="70000" lnSpcReduction="10000"/>';
  return {
    layout: 'blank',
    shapes:
      box({ id: 2, x: 0.8, y: 0.8, cx: 3.2, cy: 1.3, rot: 20 * 60_000, text: lines('Turned clip', 6), bodyPr: body(' vertOverflow="clip"') }) +
      box({ id: 3, x: 0.8, y: 4.2, cx: 3.2, cy: 1.3, rot: -15 * 60_000, text: lines('Turned ellipsis', 6), bodyPr: body(' vertOverflow="ellipsis"') }) +
      // Vertical text: the lines stack from right to left, across the shape's width.
      box({ id: 4, x: 5.0, y: 0.5, cx: 1.4, cy: 3.0, text: lines('Vert clip', 8), bodyPr: body(' vert="vert" vertOverflow="clip"') }) +
      box({ id: 5, x: 7.0, y: 0.5, cx: 1.4, cy: 3.0, text: lines('Vert ellipsis', 8), bodyPr: body(' vert="vert" vertOverflow="ellipsis"') }) +
      box({ id: 6, x: 9.0, y: 0.5, cx: 1.4, cy: 3.0, text: lines('Vert270 clip', 8), bodyPr: body(' vert="vert270" anchor="ctr" vertOverflow="clip"') }) +
      // Autofit shrinks the text first; what still does not fit is clipped or marked.
      box({ id: 7, x: 5.0, y: 4.4, cx: 3.4, cy: 1.4, text: lines('Shrunk clip', 9, 18), bodyPr: body(' vertOverflow="clip"', INSETS, shrink) }) +
      box({ id: 8, x: 8.9, y: 4.4, cx: 3.4, cy: 1.4, text: lines('Shrunk ellipsis', 9, 18), bodyPr: body(' vertOverflow="ellipsis"', INSETS, shrink) }),
  };
}

/** A layout body placeholder with its own overflow values. */
const layoutPlaceholder = (id: number, idx: number, x: number, attrs: string, cy = 1.2): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Text Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" idx="${idx}"/></p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${Math.round(x * IN)}" y="${Math.round(0.6 * IN)}"/><a:ext cx="${Math.round(3.6 * IN)}" cy="${Math.round(cy * IN)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid(FILLS[idx % FILLS.length])}${OUTLINE}</p:spPr>` +
  `<p:txBody><a:bodyPr${attrs}><a:noAutofit/></a:bodyPr><a:lstStyle>` +
  // Wide paragraph gaps: each frame edge falls between two lines, so every line is wholly in
  // or wholly out of the frame, and no glyph is cut.
  '<a:lvl1pPr marL="0" indent="0"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="2400"/></a:spcBef>' +
  '<a:buNone/><a:defRPr sz="1600"/></a:lvl1pPr></a:lstStyle>' +
  '<a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';

const LAYOUTS: readonly FixtureLayout[] = [
  {
    name: 'Overflow Placeholders',
    shapes:
      layoutPlaceholder(2, 10, 0.4, ' vertOverflow="ellipsis"', 1.08) +
      layoutPlaceholder(3, 11, 4.8, ' anchor="ctr" vertOverflow="clip"') +
      layoutPlaceholder(4, 12, 9.2, ' vertOverflow="clip"'),
  },
];

/** A slide placeholder with an empty `a:bodyPr`, or one that overrides the layout's value. */
const placed = (id: number, idx: number, text: string, bodyPr = '<a:bodyPr/>'): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr/>` +
  `<p:txBody>${bodyPr}<a:lstStyle/>${text}</p:txBody></p:sp>`;

/** A table cell whose text sits in `a:tcPr` with `attrs`, with a grid border. */
const tc = (text: string, attrs: string): string => {
  const grid = ['lnL', 'lnR', 'lnT', 'lnB'].map((n) => `<a:${n} w="12700"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:${n}>`).join('');
  return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr${attrs}>${grid}</a:tcPr></a:tc>`;
};

/** Values inherited from layout placeholders, a slide override, and table cells. */
function inheritedSlide(): FixtureSlide {
  const row = (cells: readonly string[]): string => `<a:tr h="${Math.round(0.8 * IN)}">${cells.join('')}</a:tr>`;
  const word = (w: string): string => para(r(w, 26));
  return {
    layoutName: 'Overflow Placeholders',
    shapes:
      placed(2, 10, lines('Inherit ellipsis', 8, 16)) +
      placed(3, 11, lines('Inherit clip', 8, 16)) +
      // The slide sets overflow again: the layout's clip does not apply.
      placed(4, 12, lines('Override overflow', 8, 16), '<a:bodyPr vertOverflow="overflow"/>') +
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Table 4"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${Math.round(0.6 * IN)}" y="${Math.round(4.6 * IN)}"/><a:ext cx="${Math.round(5.4 * IN)}" cy="${Math.round(1.6 * IN)}"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
      `<a:tblGrid>${[1.8, 1.8, 1.8].map((w) => `<a:gridCol w="${Math.round(w * IN)}"/>`).join('')}</a:tblGrid>` +
      row([
        tc(word('Uncharacteristically'), ' horzOverflow="clip"'),
        tc(word('Counterrevolutionary'), ' horzOverflow="overflow"'),
        tc(word('Short'), ''),
      ]) +
      row([
        tc(word('Short cell'), ''),
        tc(word('Overenthusiastically'), ' horzOverflow="clip" anchor="ctr"'),
        tc(word('Plain'), ''),
      ]) +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
  };
}

export function textOverflowDeck(): FixtureOptions {
  return { layouts: LAYOUTS, slides: [verticalSlide(), horizontalSlide(), transformSlide(), inheritedSlide(), horizontalClipSlide()] };
}
