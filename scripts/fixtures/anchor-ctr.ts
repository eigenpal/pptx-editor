// The `anchor-ctr` fixture: `a:bodyPr@anchorCtr` (`CT_TextBodyProperties`, ECMA-376 Part 1,
// 21.1.2.1.1) and `a:tcPr@anchorCtr` (`CT_TableCellProperties`, 21.1.3.17) with each value of
// `@anchor` (`ST_TextAnchoringType`, 20.1.10.60), and with the text features that place lines:
// a wrapped narrow paragraph, paragraph alignment, bullets and indents, shape rotation, vertical
// text, `wrap="none"`, autofit, columns, right-to-left text, justified and distributed lines,
// and a word wider than its box. Each shape and cell has its own text, so each line is a line
// of its own in the fidelity check.

import { para, run, shape, solid, type FixtureSlide } from './builder.ts';

const IN = 914_400;

const ANCHORS = ['t', 'ctr', 'b', 'just', 'dist'] as const;
const FILLS = ['EEF3FA', 'FDF2E9'] as const;
const LINE = '<a:ln w="9525"><a:solidFill><a:srgbClr val="7F7F7F"/></a:solidFill></a:ln>';
const BR = '<a:br><a:rPr lang="en-US" sz="1600" dirty="0"/></a:br>';
const ARABIC = '<a:latin typeface="Liberation Sans"/><a:cs typeface="Noto Sans Arabic"/>';

const body = (attrs: string, fit = '<a:noAutofit/>'): string =>
  `<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"${attrs}>${fit}</a:bodyPr>`;
const r = (text: string, size = 16): string => run(text, `sz="${size * 100}"`);
/** An Arabic run: `run` writes `lang="en-US"`, so the language is set here. */
const ar = (text: string): string => run(text, 'sz="1600"', ARABIC).replace('lang="en-US"', 'lang="ar-SA"');
const flag = (on: boolean): string => (on ? ' anchorCtr="1"' : ' anchorCtr="0"');

const box = (id: number, x: number, y: number, cx: number, cy: number, text: string, bodyPr: string, fill: string, extra = {}): string =>
  shape({ id, x: x * IN, y: y * IN, cx: cx * IN, cy: cy * IN, text, bodyPr, fill: solid(fill), line: LINE, ...extra });

/** Each anchor without and with `anchorCtr`: two paragraphs, three left-aligned lines. */
function matrixSlide(): FixtureSlide {
  return {
    shapes: [false, true]
      .flatMap((on, row) =>
        ANCHORS.map((anchor, i) =>
          box(2 + row * 5 + i, 0.25 + i * 2.6, 0.3 + row * 3.6, 2.45, 3.3,
            para(r(`${anchor} ${on ? 'on' : 'off'}`) + BR + r(`Line ${row}${i}`)) + para(r(`Wider line ${row}${i}`)),
            body(` anchor="${anchor}"${flag(on)}`), FILLS[row])))
      .join(''),
  };
}

/** One line with `just` and `dist`, a wrapped paragraph, paragraph alignment, and bullets. */
function paragraphsSlide(): FixtureSlide {
  const narrow =
    'A narrow paragraph that wraps onto several lines of different widths inside its box.';
  const bullet = (text: string, lvl = 0): string =>
    para(r(text, 14), `<a:pPr marL="${285750 + lvl * 285750}" indent="-285750"${lvl ? ` lvl="${lvl}"` : ''}><a:buFont typeface="Liberation Sans"/><a:buChar char="•"/></a:pPr>`);
  return {
    shapes:
      // One line: `just` and `dist`, without and with `anchorCtr`.
      (['just', 'dist'] as const)
        .flatMap((anchor, i) =>
          [false, true].map((on, k) =>
            box(2 + i * 2 + k, 0.25 + (i * 2 + k) * 2.15, 0.3, 2, 2.2,
              para(r(`One ${anchor} ${on ? 'on' : 'off'}`)), body(` anchor="${anchor}"${flag(on)}`), FILLS[k])))
        .join('') +
      // A wrapped paragraph: its widest line is narrower than the box.
      [false, true]
        .map((on, k) =>
          box(6 + k, 8.95 + k * 2.15, 0.3, 2, 2.2, para(r(`${narrow} ${on ? 'On' : 'Off'}.`, 14)),
            body(` anchor="ctr"${flag(on)}`), FILLS[k]))
        .join('') +
      // Paragraph alignment inside the centered bounds box.
      (['ctr', 'r'] as const)
        .map((algn, i) =>
          box(8 + i, 0.25 + i * 3.25, 2.8, 3.1, 2.1,
            para(r(`Align ${algn}`), `<a:pPr algn="${algn}"/>`) +
              para(r(`A wider line, align ${algn}`), `<a:pPr algn="${algn}"/>`) +
              para(r(`Short ${algn}`), `<a:pPr algn="${algn}"/>`),
            body(' anchor="t" anchorCtr="1"'), FILLS[1]))
        .join('') +
      // Bullets, levels, and a first-line indent.
      [false, true]
        .map((on, k) =>
          box(10 + k, 6.75 + k * 3.25, 2.8, 3.1, 2.1,
            bullet(`Bullet one ${on ? 'on' : 'off'}`) + bullet(`Level two ${on ? 'on' : 'off'}`, 1) +
              para(r(`Indent ${on ? 'on' : 'off'}`, 14), '<a:pPr marL="0" indent="457200"/>'),
            body(` anchor="b"${flag(on)}`), FILLS[k]))
        .join('') +
      // Two paragraphs with spacing and a taller line, with `just` and `dist`.
      (['just', 'dist'] as const)
        .flatMap((anchor, i) =>
          [false, true].map((on, k) =>
            box(12 + i * 2 + k, 0.25 + (i * 2 + k) * 3.25, 5.2, 3.1, 2.1,
              para(r(`Spaced ${anchor} ${on ? 'on' : 'off'}`, 20)) +
                para(r(`After ${anchor} ${k}`), '<a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr>') +
                para(r(`Last ${anchor} ${k}`, 12)),
              body(` anchor="${anchor}"${flag(on)}`), FILLS[k])))
        .join(''),
  };
}

/** Shape rotation, vertical text, `wrap="none"`, autofit, columns, and right-to-left text. */
function interactionsSlide(): FixtureSlide {
  const two = (tag: string): string => para(r(`First ${tag}`)) + para(r(`A wider line ${tag}`));
  return {
    shapes:
      // A rotated shape.
      box(2, 0.4, 0.5, 2.6, 1.6, two('rot'), body(' anchor="ctr" anchorCtr="1"'), FILLS[1], { rot: 30 * 60000 }) +
      // Vertical text: the bounds box centers along the line direction's cross axis.
      (['vert', 'vert270'] as const)
        .map((vert, i) =>
          box(3 + i, 3.5 + i * 1.6, 0.3, 1.4, 3.2, two(vert), body(` vert="${vert}" anchor="t" anchorCtr="1"`), FILLS[1]))
        .join('') +
      // `wrap="none"`: the box is wider than the text, and narrower than the text.
      box(5, 6.8, 0.3, 3, 1.4, two('none'), body(' anchor="t" anchorCtr="1"').replace('wrap="square"', 'wrap="none"'), FILLS[1]) +
      box(6, 10.3, 0.3, 1.6, 1.4, para(r('No wrap, wider than its box')), body(' anchor="b" anchorCtr="1"').replace('wrap="square"', 'wrap="none"'), FILLS[1]) +
      // Autofit: shrunk text and a shape that grows to fit.
      box(7, 6.8, 2.0, 3, 1.3,
        para(r('Shrunk text', 24)) + para(r('A wider shrunk line', 24)) + para(r('Third shrunk', 24)),
        body(' anchor="ctr" anchorCtr="1"', '<a:normAutofit fontScale="62500" lnSpcReduction="20000"/>'), FILLS[1]) +
      box(8, 10.3, 2.0, 2.8, 0.8, two('grow'), body(' anchor="t" anchorCtr="1"', '<a:spAutoFit/>'), FILLS[1]) +
      // Two columns.
      box(9, 0.3, 3.9, 6, 1.6,
        para(r('Column one')) + para(r('A wider column line')) + para(r('Column two')) + para(r('Short two')),
        body(' numCol="2" spcCol="182880" anchor="t" anchorCtr="1"'), FILLS[1]) +
      // Right-to-left paragraphs, right aligned.
      [false, true]
        .map((on, k) =>
          box(10 + k, 6.8 + k * 3.25, 4.1, 3.1, 1.6,
            para(ar('فقرة قصيرة'), '<a:pPr algn="r" rtl="1"/>') +
              para(ar('سطر أطول من النص العربي'), '<a:pPr algn="r" rtl="1"/>'),
            body(` anchor="ctr"${flag(on)}`), FILLS[k]))
        .join('') +
      // A wide left inset: the bounds box centers between the insets.
      box(12, 0.3, 5.8, 6, 1.4, two('inset'), body(' anchor="b" anchorCtr="1"').replace('lIns="91440"', 'lIns="914400"'), FILLS[1]),
  };
}

/** Table cells: each anchor without and with `anchorCtr`, and a vertical cell. */
function tableSlide(): FixtureSlide {
  const grid = ['lnL', 'lnR', 'lnT', 'lnB']
    .map((n) => `<a:${n} w="12700"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:${n}>`)
    .join('');
  const tc = (text: string, attrs: string): string =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr${attrs}>${grid}</a:tcPr></a:tc>`;
  const cellText = (tag: string): string => para(r(`Cell ${tag}`)) + para(r(`A wider ${tag}`));
  const row = (on: boolean, k: number): string =>
    `<a:tr h="${Math.round(1.6 * IN)}">` +
    ANCHORS.map((anchor) => tc(cellText(`${anchor} ${on ? 'on' : 'off'}`), ` anchor="${anchor}"${flag(on)}`)).join('') +
    tc(cellText(`vert ${k}`), ` vert="vert" anchor="t"${flag(on)}`) +
    '</a:tr>';
  const widths = [2.1, 2.1, 2.1, 2.1, 2.1, 1.6];
  return {
    shapes:
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${Math.round(0.3 * IN)}" y="${Math.round(0.4 * IN)}"/><a:ext cx="${Math.round(12.1 * IN)}" cy="${Math.round(3.2 * IN)}"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
      `<a:tblGrid>${widths.map((w) => `<a:gridCol w="${Math.round(w * IN)}"/>`).join('')}</a:tblGrid>` +
      row(false, 0) + row(true, 1) +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
  };
}

/** Vertical text with each anchor, and `just` and `dist` in vertical table cells. */
function verticalSlide(): FixtureSlide {
  const two = (tag: string): string => para(r(`First ${tag}`)) + para(r(`A wider ${tag}`));
  const grid = ['lnL', 'lnR', 'lnT', 'lnB']
    .map((n) => `<a:${n} w="12700"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:${n}>`)
    .join('');
  const tc = (tag: string, attrs: string): string =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${two(tag)}</a:txBody><a:tcPr${attrs}>${grid}</a:tcPr></a:tc>`;
  return {
    shapes:
      (['vert', 'vert270'] as const)
        .flatMap((vert, row) =>
          ANCHORS.map((anchor, i) =>
            box(2 + row * 5 + i, 0.25 + i * 1.6, 0.3 + row * 3.6, 1.4, 3.2, two(`${vert} ${anchor}`),
              body(` vert="${vert}" anchor="${anchor}"${flag(row === 1)}`), FILLS[row])))
        .join('') +
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="Table 19"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${Math.round(8.4 * IN)}" y="${Math.round(0.3 * IN)}"/><a:ext cx="${Math.round(4.6 * IN)}" cy="${Math.round(3.2 * IN)}"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
      `<a:tblGrid>${[1.15, 1.15, 1.15, 1.15].map((w) => `<a:gridCol w="${Math.round(w * IN)}"/>`).join('')}</a:tblGrid>` +
      `<a:tr h="${Math.round(3.2 * IN)}">` +
      tc('cell just', ' vert="vert" anchor="just"') + tc('cell dist', ' vert="vert" anchor="dist"') +
      tc('cell b', ' vert="vert" anchor="b" anchorCtr="1"') + tc('cell dist on', ' vert="vert270" anchor="dist" anchorCtr="1"') +
      '</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
  };
}

/**
 * A word wider than its wrapped box, justified and distributed lines next to shorter lines, and
 * paragraph indents on aligned lines.
 */
function overflowJustifySlide(): FixtureSlide {
  const long = 'Unbreakablelongwordwiderthanthebox';
  const just = 'A justified paragraph that wraps onto more than one line in its box, then ends.';
  return {
    shapes:
      [false, true]
        .map((on, k) =>
          box(2 + k, 0.4 + k * 3.2, 0.4, 2.2, 2.4,
            para(r(`Short ${k}`)) + para(r(`${long}${k}`)) + para(r(`Right ${k}`), '<a:pPr algn="r"/>'),
            body(` anchor="t"${flag(on)}`), FILLS[k]))
        .join('') +
      [false, true]
        .map((on, k) =>
          box(4 + k, 7 + k * 3.1, 0.4, 2.9, 2.4,
            para(r(`${just} ${k}`, 14), '<a:pPr algn="just"/>') + para(r(`Left ${k}`, 14)),
            body(` anchor="t"${flag(on)}`), FILLS[k]))
        .join('') +
      // A distributed paragraph fills every line, also its last.
      box(6, 0.4, 3.6, 3.1, 1.6, para(r('Distributed line'), '<a:pPr algn="dist"/>') + para(r('Left line')),
        body(' anchor="t" anchorCtr="1"'), FILLS[1]) +
      // A justified paragraph of one line: its line is the last line, which does not fill.
      box(7, 3.9, 3.6, 3.1, 1.6, para(r('One justified line'), '<a:pPr algn="just"/>') + para(r('Left line two')),
        body(' anchor="t" anchorCtr="1"'), FILLS[1]) +
      // Indents: a right-aligned line after a wide left indent, and a left-aligned line before a
      // wide right indent.
      box(8, 7.4, 3.6, 2.7, 1.6,
        para(r('Right indented'), '<a:pPr marL="914400" algn="r"/>') + para(r('Left short')),
        body(' anchor="t" anchorCtr="1"'), FILLS[1]) +
      box(9, 10.3, 3.6, 2.7, 1.6,
        para(r('Left indented'), '<a:pPr marR="914400"/>') + para(r('Right short'), '<a:pPr algn="r"/>'),
        body(' anchor="t" anchorCtr="1"'), FILLS[1]),
  };
}

export const anchorCtrFixtures: Record<string, FixtureSlide[]> = {
  'anchor-ctr': [matrixSlide(), paragraphsSlide(), interactionsSlide(), tableSlide(), verticalSlide(), overflowJustifySlide()],
};
