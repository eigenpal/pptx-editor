// The `picture-shape-fill` fixture: the shape fill of a picture (`p:pic/p:spPr`, ECMA-376
// Part 1, 19.3.1.37 pic and 19.3.1.44 spPr) behind the transparent areas of a PNG. A solid and
// a gradient fill, a fill in an ellipse, a picture with no fill, and pictures that inherit their
// fill from a layout picture placeholder (19.3.1.36 ph). The third slide has the edge cases: a
// turned and a flipped picture, a cropped picture (20.1.8.55 srcRect), a picture in a group with
// `a:grpFill` (20.1.8.35), a pattern fill on a turned picture, and an outline with a shadow.
// Pictures draw at 96 DPI, at their pixel size, so image scaling stays out of the measurement.

import { PNG } from 'pngjs';
import { group, type FixtureOptions } from './builder.ts';

const IN = 914_400;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/** The image size in pixels: 2.5 × 1.5 in at 96 DPI. */
const W = 240;
const H = 144;

/**
 * A deterministic 240 × 144 PNG: a transparent field, an opaque frame with a transparent hole,
 * and a half-transparent bar at the bottom.
 */
export function transparentPng(): Uint8Array {
  const png = new PNG({ width: W, height: H });
  for (let y = 0; y < H; y += 1)
    for (let x = 0; x < W; x += 1) {
      const i = (y * W + x) * 4;
      const frame = x >= 40 && x < 200 && y >= 24 && y < 112;
      const hole = x >= 90 && x < 150 && y >= 48 && y < 88;
      const bar = y >= 124 && y < 140 && x >= 16 && x < 224;
      if (frame && !hole) png.data.set([0xe0, 0x70, 0x20, 0xff], i);
      else if (bar) png.data.set([0x20, 0x80, 0x40, 0x80], i);
      else png.data.set([0xff, 0xff, 0xff, 0x00], i);
    }
  return new Uint8Array(PNG.sync.write(png));
}

const xfrm = (col: number, row: number): string =>
  `<a:xfrm><a:off x="${Math.round((1 + col * 4) * IN)}" y="${Math.round((1 + row * 3) * IN)}"/>` +
  `<a:ext cx="${2.5 * IN}" cy="${1.5 * IN}"/></a:xfrm>`;

const BLIP = '<p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>';

/** A picture at column `col` and row `row` of a 3 × 2 grid, with `fill` in its `p:spPr`. */
const pic = (
  id: number,
  col: number,
  row: number,
  fill: string,
  prst = 'rect',
  o: { attrs?: string; blip?: string } = {}
): string =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  `${o.blip ?? BLIP}<p:spPr>${xfrm(col, row).replace('<a:xfrm>', `<a:xfrm${o.attrs ?? ''}>`)}` +
  `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fill}</p:spPr></p:pic>`;

/** The image cropped by 20 % on the left and 10 % at the bottom. */
const CROPPED_BLIP =
  '<p:blipFill><a:blip r:embed="rIdImg"/><a:srcRect l="20000" b="10000"/>' +
  '<a:stretch><a:fillRect/></a:stretch></p:blipFill>';

/** A picture in the layout's picture placeholder `idx`, with only `spPr` of its own. */
const placedPic = (id: number, idx: number, spPr = ''): string =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture Placeholder ${id}"/>` +
  `<p:cNvPicPr><a:picLocks noGrp="1" noChangeAspect="1"/></p:cNvPicPr>` +
  `<p:nvPr><p:ph type="pic" idx="${idx}"/></p:nvPr></p:nvPicPr>${BLIP}<p:spPr>${spPr}</p:spPr></p:pic>`;

/** A layout picture placeholder `idx` at column `col` and row `row`, with `fill`. */
const layoutPh = (id: number, idx: number, col: number, row: number, fill: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Picture Placeholder ${id}"/>` +
  `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="pic" idx="${idx}"/></p:nvPr></p:nvSpPr>` +
  `<p:spPr>${xfrm(col, row)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';

const solid = (hex: string, alpha = ''): string =>
  `<a:solidFill><a:srgbClr val="${hex}">${alpha}</a:srgbClr></a:solidFill>`;
const pattern = (prst: string, fg: string, bg: string): string =>
  `<a:pattFill prst="${prst}"><a:fgClr><a:srgbClr val="${fg}"/></a:fgClr>` +
  `<a:bgClr><a:srgbClr val="${bg}"/></a:bgClr></a:pattFill>`;
const OUTLINE = '<a:ln w="38100"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln>';
const SHADOW =
  '<a:effectLst><a:outerShdw blurRad="0" dist="76200" dir="2700000" algn="tl" rotWithShape="0">' +
  '<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>';
const linear = (from: string, to: string, ang: number): string =>
  `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${from}"/></a:gs>` +
  `<a:gs pos="100000"><a:srgbClr val="${to}"/></a:gs></a:gsLst><a:lin ang="${ang * 60000}" scaled="1"/></a:gradFill>`;

export function pictureShapeFillDeck(): FixtureOptions {
  const rels = [['rIdImg', R_IMAGE, '../media/image1.png']] as [string, string, string][];
  return {
    media: [{ name: 'image1.png', bytes: transparentPng(), contentType: 'image/png' }],
    layouts: [
      {
        name: 'Picture Fills',
        shapes:
          layoutPh(2, 10, 0, 0, solid('4472C4')) +
          layoutPh(3, 11, 1, 0, linear('FFE699', 'C00000', 0)) +
          layoutPh(4, 12, 2, 0, solid('70AD47')) +
          layoutPh(5, 13, 0, 1, linear('DEEBF7', '1F4E79', 90)) +
          layoutPh(6, 14, 2, 1, solid('70AD47')),
      },
    ],
    slides: [
      {
        // Own fills: solid, linear gradient, half-transparent solid, ellipse, none, and noFill.
        layout: 'blank',
        rels,
        shapes:
          pic(2, 0, 0, solid('4472C4')) +
          pic(3, 1, 0, linear('FFE699', 'C00000', 0)) +
          pic(4, 2, 0, solid('7030A0', '<a:alpha val="50000"/>')) +
          pic(5, 0, 1, solid('4472C4'), 'ellipse') +
          pic(6, 1, 1, '') +
          pic(7, 2, 1, '<a:noFill/>'),
      },
      {
        // Fills inherited from the layout's picture placeholders. The third picture overrides the
        // fill, the fifth is no placeholder and has none, and the sixth turns the fill off.
        layoutName: 'Picture Fills',
        rels,
        shapes:
          placedPic(2, 10) +
          placedPic(3, 11) +
          placedPic(4, 12, solid('FFC000')) +
          placedPic(5, 13) +
          pic(6, 1, 1, '') +
          placedPic(7, 14, '<a:noFill/>'),
      },
      {
        // Edge cases: turned, flipped, cropped, in a group with `a:grpFill`, a pattern on a
        // turned picture, and an outline with a shadow.
        layout: 'blank',
        rels,
        shapes:
          pic(2, 0, 0, solid('4472C4'), 'rect', { attrs: ' rot="1800000"' }) +
          pic(3, 1, 0, linear('FFE699', 'C00000', 0), 'rect', { attrs: ' flipH="1"' }) +
          pic(4, 2, 0, solid('7030A0'), 'roundRect', { blip: CROPPED_BLIP }) +
          group(
            {
              id: 5,
              x: 1 * IN,
              y: 4 * IN,
              cx: 2.5 * IN,
              cy: 1.5 * IN,
              fill: solid('70AD47'),
            },
            pic(6, 0, 1, '<a:grpFill/>')
          ) +
          pic(7, 1, 1, pattern('ltUpDiag', '1F4E79', 'DEEBF7'), 'rect', {
            attrs: ' rot="1200000"',
          }) +
          pic(8, 2, 1, solid('FFC000') + OUTLINE + SHADOW),
      },
    ],
  };
}
