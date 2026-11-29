// The `line-alignment` fixture: inset and centered outlines (`a:ln/@algn`, ECMA-376 Part 1,
// 20.1.2.2.24 ln, CT_LineProperties; 20.1.10.39 ST_PenAlignment). Each slide has the inset
// outlines (`in`) in its top row and the same shapes with centered outlines (`ctr`) below, so
// a check sees where each stroke lies against its geometry.
//
// 1. Thick solid outlines on closed shapes: a rectangle, a rounded rectangle, an ellipse, a
//    star, a triangle, and a closed custom path.
// 2. Dashed and compound outlines on closed shapes.
// 3. Open paths: a freeform, an arc, a straight line, a freeform with line ends, and joins.
// 4. A turned and a flipped shape, lines wider than the shape, an outline with an outer
//    shadow, and an outline colored from the style (`a:lnRef`).
// 5. Placeholders that inherit an inset outline from the layout, groups that scale their
//    child by 2, and pictures with borders.

import { group, shape, type FixtureOptions } from './builder.ts';
import { adjustmentsPng } from './picture-adjustments.ts';

const IN = 914_400;
const PT = 12_700;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const NAVY = '1F3864';
const FILL = '<a:solidFill><a:srgbClr val="F2E3B8"/></a:solidFill>';

/** An outline of `w` EMU with `algn`, and more attributes and children. */
const ln = (w: number, algn: string, o: { attrs?: string; inner?: string } = {}): string =>
  `<a:ln w="${w}" algn="${algn}"${o.attrs ?? ''}><a:solidFill><a:srgbClr val="${NAVY}"/></a:solidFill>` +
  `${o.inner ?? ''}</a:ln>`;

/** A closed custom path of lines and a cubic curve. */
const CLOSED_PATH =
  '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' +
  '<a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="10" y="20"/></a:moveTo>' +
  '<a:lnTo><a:pt x="70" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="55"/></a:lnTo>' +
  '<a:cubicBezTo><a:pt x="90" y="90"/><a:pt x="50" y="110"/><a:pt x="30" y="90"/></a:cubicBezTo>' +
  '<a:lnTo><a:pt x="0" y="70"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>';

/** An open custom path: a zigzag and a curve, with no close. */
const OPEN_PATH =
  '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' +
  '<a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="80"/></a:moveTo>' +
  '<a:lnTo><a:pt x="25" y="10"/></a:lnTo><a:lnTo><a:pt x="50" y="70"/></a:lnTo>' +
  '<a:cubicBezTo><a:pt x="65" y="110"/><a:pt x="100" y="60"/><a:pt x="100" y="10"/></a:cubicBezTo>' +
  '</a:path></a:pathLst></a:custGeom>';

const PRESET_RECT = '<a:prstGeom prst="rect"><a:avLst></a:avLst></a:prstGeom>';

/** One cell of a slide: a preset or custom geometry, and the line of each row. */
interface Cell {
  readonly prst: string;
  readonly custom?: string;
  readonly line: (algn: string) => string;
  readonly fill?: string;
  readonly avLst?: string;
  readonly cx?: number;
  readonly cy?: number;
  readonly rot?: number;
  readonly flipH?: boolean;
  readonly effects?: string;
  readonly style?: string;
}

/** Six cells across; the top row inset, the bottom row centered. */
function rows(cells: readonly Cell[], firstId = 2): string {
  let id = firstId;
  let out = '';
  for (const [row, algn] of [
    [0, 'in'],
    [1, 'ctr'],
  ] as const)
    cells.forEach((c, col) => {
      const cx = (c.cx ?? 1.7) * IN;
      const cy = (c.cy ?? 1.7) * IN;
      const xml = shape({
        id: id++,
        x: (0.55 + col * 2.1) * IN + (1.7 * IN - cx) / 2,
        y: (0.6 + row * 3.5) * IN + (1.7 * IN - cy) / 2,
        cx,
        cy,
        prst: c.custom ? 'rect' : c.prst,
        fill: c.fill ?? FILL,
        line: c.line(algn),
        ...(c.avLst ? { avLst: c.avLst } : {}),
        ...(c.rot ? { rot: c.rot } : {}),
        ...(c.flipH ? { flipH: true } : {}),
        ...(c.effects ? { effects: c.effects } : {}),
        ...(c.style ? { style: c.style } : {}),
      });
      out += c.custom ? xml.replace(PRESET_RECT, c.custom) : xml;
    });
  return out;
}

const MITER = '<a:miter lim="800000"/>';

function solidSlide(): string {
  const line = (algn: string): string => ln(18 * PT, algn, { inner: MITER });
  return rows([
    { prst: 'rect', line },
    { prst: 'roundRect', line },
    { prst: 'ellipse', line },
    { prst: 'star5', line },
    { prst: 'triangle', line },
    { prst: 'custom', custom: CLOSED_PATH, line },
  ]);
}

function dashCompoundSlide(): string {
  const dashed =
    (dash: string, cap: string) =>
    (algn: string): string =>
      ln(12 * PT, algn, { attrs: ` cap="${cap}"`, inner: `<a:prstDash val="${dash}"/>${MITER}` });
  const compound =
    (cmpd: string) =>
    (algn: string): string =>
      ln(18 * PT, algn, { attrs: ` cmpd="${cmpd}"`, inner: MITER });
  return rows([
    { prst: 'rect', line: dashed('dash', 'flat') },
    { prst: 'ellipse', line: dashed('sysDot', 'rnd') },
    { prst: 'star5', line: dashed('lgDashDot', 'sq') },
    { prst: 'rect', line: compound('dbl') },
    { prst: 'ellipse', line: compound('thickThin') },
    { prst: 'roundRect', line: compound('tri') },
  ]);
}

function openSlide(): string {
  const thick = (algn: string): string => ln(12 * PT, algn, { inner: MITER });
  const ends = (algn: string): string =>
    ln(9 * PT, algn, {
      inner: `${MITER}<a:headEnd type="triangle" w="med" len="med"/><a:tailEnd type="arrow" w="med" len="med"/>`,
    });
  return rows([
    { prst: 'custom', custom: OPEN_PATH, line: thick, fill: '<a:noFill/>' },
    { prst: 'arc', line: thick, fill: '<a:noFill/>' },
    { prst: 'line', line: thick, fill: '<a:noFill/>' },
    { prst: 'custom', custom: OPEN_PATH, line: ends, fill: '<a:noFill/>' },
    { prst: 'pentagon', line: (algn) => ln(18 * PT, algn, { inner: '<a:bevel/>' }) },
    { prst: 'star5', line: (algn) => ln(18 * PT, algn, { inner: '<a:round/>' }) },
  ]);
}

const SHADOW =
  '<a:effectLst><a:outerShdw blurRad="0" dist="190500" dir="2700000" algn="ctr" rotWithShape="0">' +
  '<a:srgbClr val="C00000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>';

/** A style whose `a:lnRef` gives the line's color (accent 2). */
const LN_REF_STYLE =
  '<p:style><a:lnRef idx="2"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>';

function transformSlide(): string {
  const line = (algn: string): string => ln(18 * PT, algn, { inner: MITER });
  return rows([
    { prst: 'rect', line, cx: 1.5, cy: 1.1, rot: 30 * 60_000 },
    { prst: 'rtTriangle', line, flipH: true },
    { prst: 'rect', line: (algn) => ln(54 * PT, algn, { inner: MITER }), cx: 1.7, cy: 0.9 },
    { prst: 'ellipse', line: (algn) => ln(54 * PT, algn), cx: 1.2, cy: 1.2 },
    { prst: 'rect', line, fill: '<a:noFill/>', effects: SHADOW },
    {
      prst: 'roundRect',
      // Only the alignment and width: the color comes from the style's `a:lnRef`.
      line: (algn) => `<a:ln w="${18 * PT}" algn="${algn}"/>`,
      style: LN_REF_STYLE,
    },
  ]);
}

/** Two groups that scale their child star by 2, so its 9 pt line draws 18 pt wide. */
function scaledGroups(firstId: number): string {
  let id = firstId;
  let out = '';
  for (const [row, algn] of [
    [0, 'in'],
    [1, 'ctr'],
  ] as const) {
    const child = shape({
      id: id + 1,
      x: 0,
      y: 0,
      cx: 0.85 * IN,
      cy: 0.85 * IN,
      prst: 'star5',
      fill: FILL,
      line: ln(9 * PT, algn, { inner: MITER }),
    });
    out += group(
      {
        id,
        x: 2.75 * IN,
        y: (0.6 + row * 3.5) * IN,
        cx: 1.7 * IN,
        cy: 1.7 * IN,
        chX: 0,
        chY: 0,
        chCx: 0.85 * IN,
        chCy: 0.85 * IN,
      },
      child
    );
    id += 2;
  }
  return out;
}

/** A picture of 2.5 × 1.5 in at `x`, `y` (in) with `line`. */
const pic = (id: number, x: number, y: number, prst: string, line: string): string =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  '<p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr><a:xfrm><a:off x="${Math.round(x * IN)}" y="${Math.round(y * IN)}"/>` +
  `<a:ext cx="${2.5 * IN}" cy="${1.5 * IN}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${line}</p:spPr></p:pic>`;

/** A layout body placeholder `idx` at `x`, `y` (in), with an inset outline. */
const layoutPh = (id: number, idx: number, x: number, y: number, prst: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" sz="quarter" idx="${idx}"/></p:nvPr></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${Math.round(x * IN)}" y="${Math.round(y * IN)}"/><a:ext cx="${Math.round(1.7 * IN)}" cy="${Math.round(1.7 * IN)}"/></a:xfrm>` +
  `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${FILL}${ln(18 * PT, 'in', { inner: MITER })}</p:spPr>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';

/** A slide placeholder `idx` with only `spPr` of its own and one space of text. */
const slidePh = (id: number, idx: number, spPr = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" sz="quarter" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';

function placeholderSlide(): string {
  const border = (algn: string): string => ln(12 * PT, algn, { inner: MITER });
  return (
    slidePh(2, 13) +
    slidePh(3, 14) +
    scaledGroups(8) +
    pic(4, 5, 0.7, 'rect', border('in')) +
    pic(5, 8.6, 0.7, 'rect', border('ctr')) +
    pic(6, 5, 4.2, 'ellipse', border('in')) +
    pic(7, 8.6, 4.2, 'ellipse', border('ctr'))
  );
}

export function lineAlignmentDeck(): FixtureOptions {
  return {
    layouts: [
      {
        name: 'Inset placeholders',
        shapes: layoutPh(2, 13, 0.55, 0.6, 'rect') + layoutPh(3, 14, 0.55, 4.1, 'ellipse'),
      },
    ],
    slides: [
      { shapes: solidSlide() },
      { shapes: dashCompoundSlide() },
      { shapes: openSlide() },
      { shapes: transformSlide() },
      {
        layoutName: 'Inset placeholders',
        rels: [['rIdImg', R_IMAGE, '../media/image1.png']],
        shapes: placeholderSlide(),
      },
    ],
    media: [{ name: 'image1.png', bytes: adjustmentsPng(), contentType: 'image/png' }],
  };
}
