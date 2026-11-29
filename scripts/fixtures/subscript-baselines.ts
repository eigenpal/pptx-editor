// The `subscript-baselines` fixture: held-out subscripts (`a:rPr@baseline` < 0,
// `CT_TextCharacterProperties`, ECMA-376 Part 1, 21.1.2.3.9) for the subscript placement rule
// (`subscriptRise` in `packages/core/src/layout/text/line-metrics.ts`). That rule was measured on
// `caps-scripts`, `font-effects`, and `text-runs` (Carlito only). This deck uses four open fonts,
// sizes from 8 to 72 pt, offsets from -5 % to -80 %, line breaks, paragraph spacing and line
// spacing (`a:spcBef`, `a:lnSpc`), middle and bottom anchors, fractional shape positions,
// columns, autofit shrink (`a:normAutofit@fontScale`), and table cells. Each subscript has its
// own text, so each one is a line of its own in the fidelity check.

import { para, run, shape, solid, type FixtureSlide } from './builder.ts';

const IN = 914_400;
const PT = 12_700;

const FONTS = ['Carlito', 'Liberation Sans', 'Liberation Serif', 'Liberation Mono'] as const;
const SIZES = [8, 12, 16, 20, 28, 36, 48, 72] as const;
const OFFSETS = [-5, -12, -20, -25, -33, -45, -60, -80] as const;

const latin = (font: string): string => `<a:latin typeface="${font}"/>`;
/** A run of `size` pt, in `font`, with a `baseline` offset of `offset` % (0 for none). */
const r = (text: string, size: number, font: string, offset = 0): string =>
  run(text, `sz="${Math.round(size * 100)}"${offset ? ` baseline="${Math.round(offset * 1000)}"` : ''}`, latin(font));

const body = (attrs = '', fit = '<a:noAutofit/>'): string =>
  `<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"${attrs}>${fit}</a:bodyPr>`;

const box = (id: number, x: number, y: number, cx: number, cy: number, text: string, fill: string, bodyPr = body()): string =>
  shape({ id, x: Math.round(x), y: Math.round(y), cx: Math.round(cx), cy: Math.round(cy), text, bodyPr, fill: solid(fill) });

const FILLS = ['EEF3FA', 'FDF2E9', 'E8F5E9', 'F3E5F5'] as const;

/** Each font at every size, with an offset that changes from row to row. */
function fontsSizesSlide(): FixtureSlide {
  return {
    shapes: FONTS.map((font, k) =>
      box(2 + k, (0.15 + 3.3 * k) * IN, 0.2 * IN, 3.2 * IN, 7.1 * IN,
        SIZES.map((size, i) => {
          const offset = OFFSETS[(i + 3 * k) % OFFSETS.length];
          return para(r(`${'ABCD'[k]}${i}`, size, font) + r(`${'abcd'[k]}${i}`, size, font, offset));
        }).join(''),
        FILLS[k])).join(''),
  };
}

const SPC = (bef: number, ln: string): string =>
  `<a:pPr><a:lnSpc>${ln}</a:lnSpc><a:spcBef><a:spcPts val="${bef}"/></a:spcBef></a:pPr>`;
const pct = (v: number): string => `<a:spcPct val="${v * 1000}"/>`;
const pts = (v: number): string => `<a:spcPts val="${v * 100}"/>`;
const BR = '<a:br><a:rPr lang="en-US" dirty="0"/></a:br>';

/** Line breaks, paragraph and line spacing, mixed scripts, a large subscript, and anchors. */
function spacingSlide(): FixtureSlide {
  const c = 'Carlito';
  const sans = 'Liberation Sans';
  const serif = 'Liberation Serif';
  const lines = (tag: string, size: number, font: string, offset: number, count = 3): string =>
    Array.from({ length: count }, (_, i) => r(`L${tag}${i}`, size, font) + r(`b${tag}${i}`, size, font, offset)).join(BR);
  return {
    shapes:
      box(2, 0.15 * IN, 0.2 * IN, 4.3 * IN, 7.1 * IN,
        para(lines('a', 18, c, -25), SPC(0, pct(80))) +
        para(lines('b', 20, sans, -30), SPC(900, pct(100))) +
        para(lines('c', 16, serif, -40), SPC(1500, pct(150))) +
        para(lines('d', 22, c, -15), SPC(700, pts(31))),
        FILLS[0]) +
      box(3, 4.55 * IN, 0.2 * IN, 4.3 * IN, 7.1 * IN,
        // A superscript and a subscript on one line.
        para(r('Ma', 24, c) + r('up', 24, c, 30) + r('Mb', 24, c) + r('dn', 24, c, -25)) +
        // A subscript larger than the rest of its line, so it sets the line height.
        para(r('Mc', 14, sans) + r('big', 40, sans, -20) + r('Md', 14, sans), SPC(600, pct(100))) +
        // A subscript smaller than the rest of its line.
        para(r('Me', 36, serif) + r('sml', 12, serif, -50), SPC(600, pct(100))) +
        // A line of subscript text only, after a line break.
        para(r('Mf', 20, c) + BR + r('only', 20, c, -35), SPC(600, pct(100))) +
        // Two subscripts of different offsets on one line.
        para(r('Mg', 26, sans) + r('lo', 26, sans, -10) + r('Mh', 26, sans) + r('dp', 26, sans, -70), SPC(600, pct(90))),
        FILLS[1]) +
      // A middle anchor and a top inset that is not a whole number of points.
      box(4, 8.95 * IN, 0.2 * IN + 0.37 * PT, 4.2 * IN, 3.4 * IN,
        para(r('Mi', 18, c) + r('mid', 18, c, -25)) + para(r('Mj', 30, serif) + r('ctr', 30, serif, -33)),
        FILLS[2], body(' anchor="ctr"').replace('tIns="45720"', 'tIns="51435"')) +
      // A bottom anchor at a fractional position.
      box(5, 8.95 * IN, 3.8 * IN + 0.61 * PT, 4.2 * IN, 3.4 * IN,
        para(r('Mk', 18, sans) + r('bot', 18, sans, -25)) + para(r('Ml', 44, c) + r('low', 44, c, -45)),
        FILLS[3], body(' anchor="b"')),
  };
}

/** Autofit shrink, two columns, and table cells. */
function shrinkTableSlide(): FixtureSlide {
  const c = 'Carlito';
  const sans = 'Liberation Sans';
  const serif = 'Liberation Serif';
  const shrink = (scale: number, reduction: number): string =>
    `<a:normAutofit fontScale="${scale * 1000}" lnSpcReduction="${reduction * 1000}"/>`;
  const rows = (tag: string, sizes: readonly number[], font: string, offset: number): string =>
    sizes.map((size, i) => para(r(`A${tag}${i}`, size, font) + r(`z${tag}${i}`, size, font, offset))).join('');
  const grid = (color: string): string =>
    ['lnL', 'lnR', 'lnT', 'lnB'].map((n) => `<a:${n} w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${n}>`).join('');
  const cellRow = (cells: readonly string[]): string => `<a:tr h="${Math.round(0.9 * IN)}">${cells.join('')}</a:tr>`;
  /** A table cell with a grid border. `attrs` are its margins and anchor. */
  const tc = (text: string, attrs = ''): string =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${text}</a:txBody><a:tcPr${attrs}>${grid('404040')}</a:tcPr></a:tc>`;
  return {
    shapes:
      // Autofit shrinks the text to 62.5 % and the line spacing by 10 %.
      box(2, 0.15 * IN, 0.2 * IN, 3.1 * IN, 3.3 * IN, rows('a', [24, 32, 40, 28], c, -25), FILLS[0], body('', shrink(62.5, 10))) +
      // Autofit shrinks the text to 77.5 % and the line spacing by 20 %.
      box(3, 0.15 * IN, 3.7 * IN, 3.1 * IN, 3.5 * IN, rows('b', [20, 26, 36, 18, 30], serif, -40), FILLS[1], body('', shrink(77.5, 20))) +
      // Two columns: the subscripts of the second column start from its own top.
      box(4, 3.4 * IN, 0.2 * IN, 4.6 * IN, 3.3 * IN, rows('c', [22, 26, 30, 24, 28, 20], sans, -30), FILLS[2], body(' numCol="2" spcCol="182880"')) +
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Table 4"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${Math.round(3.4 * IN)}" y="${Math.round(3.7 * IN)}"/><a:ext cx="${Math.round(9.6 * IN)}" cy="${Math.round(2.7 * IN)}"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
      `<a:tblGrid>${[3.2, 3.2, 3.2].map((w) => `<a:gridCol w="${Math.round(w * IN)}"/>`).join('')}</a:tblGrid>` +
      cellRow([
        tc(para(r('Ta', 18, c) + r('t1', 18, c, -25))),
        tc(para(r('Tb', 28, sans) + r('t2', 28, sans, -50)), ' marT="63500" marL="127000"'),
        tc(para(r('Tc', 14, serif) + r('t3', 14, serif, -8)) + para(r('Td', 24, serif) + r('t4', 24, serif, -33)), ' anchor="ctr"'),
      ]) +
      cellRow([
        tc(para(r('Te', 36, c) + r('t5', 36, c, -60))),
        tc(para(r('Tf', 10, 'Liberation Mono') + r('t6', 10, 'Liberation Mono', -25)) + para(r('Tg', 16, 'Liberation Mono') + r('t7', 16, 'Liberation Mono', -45))),
        tc(para(r('Th', 22, sans) + r('t8', 22, sans, -20)), ' anchor="b" marB="76200"'),
      ]) +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
  };
}

/**
 * Drops that end half a point from a whole point after the 1 pt lift (`exact - 1` is n + 0.5),
 * and drops 0.05 pt on each side of such a value, in two fonts. The rows fill the boxes from
 * left to right.
 */
function halfPointSlide(): FixtureSlide {
  const cases: [size: number, offset: number][] = [
    ...[6, 10, 14, 18, 22, 26, 30, 34, 38, 42].map((size): [number, number] => [size, -25]),
    ...[5, 7, 9, 11, 13, 15, 17, 19, 21].map((size): [number, number] => [size, -50]),
    ...[15, 25, 35, 45].map((size): [number, number] => [size, -10]),
    ...[5, 15, 25, 35].map((size): [number, number] => [size, -30]),
    // 18 pt: 4.45 and 4.55 pt; 10 pt: 2.45 and 2.55 pt; 30 pt: 7.45 and 7.55 pt.
    [18, -24.722], [18, -25.278], [10, -24.5], [10, -25.5], [30, -24.833], [30, -25.167],
  ];
  const fonts = ['Carlito', 'Liberation Sans'] as const;
  const rows = fonts.flatMap((font, k) => cases.map(([size, offset], i) => ({ font, size, offset, tag: `${'gh'[k]}${i}` })));
  const boxes: string[][] = [[]];
  let height = 0;
  for (const row of rows) {
    const h = row.size * 1.25;
    if (height + h > 480) { boxes.push([]); height = 0; }
    boxes.at(-1)!.push(para(r(row.tag.toUpperCase(), row.size, row.font) + r(row.tag, row.size, row.font, row.offset)));
    height += h;
  }
  const w = 12.9 / boxes.length;
  return {
    shapes: boxes.map((paras, i) => box(2 + i, (0.2 + w * i) * IN, 0.2 * IN, (w - 0.1) * IN, 7.1 * IN, paras.join(''), FILLS[i % FILLS.length])).join(''),
  };
}

export const subscriptBaselinesFixtures: Record<string, FixtureSlide[]> = {
  'subscript-baselines': [fontsSizesSlide(), spacingSlide(), shrinkTableSlide(), halfPointSlide()],
};
