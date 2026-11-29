// The `fill-rotation` fixture: `rotWithShape` of gradient fills (ECMA-376 Part 1, 20.1.8.33
// gradFill, CT_GradientFillProperties) and picture fills (19.3.1.4 and 20.1.8.14 blipFill,
// CT_BlipFillProperties) on turned and flipped shapes. Each slide has `rotWithShape="0"` in the
// top row and `rotWithShape="1"` in the bottom row, at 30°, 90°, and 135°, and flipped. Linear
// (20.1.8.41 lin, with and without `scaled`), circle, rectangle, and shape path gradients
// (20.1.8.46 path), stretched and tiled pictures (20.1.8.56 stretch, 20.1.8.58 tile), a turned and
// a flipped group, and a slide background. The deck has no text, so it names no font.

import { PNG } from 'pngjs';
import { group, shape, type FixtureOptions } from './builder.ts';
import { TILE_FIXTURE_DPI, withResolution } from './fill-fidelity.ts';

const IN = 914_400;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/** The image size in pixels. */
const W = 160;
const H = 100;

/**
 * A deterministic 160 × 100 PNG with no symmetry: four colored quadrants, a white bar along the
 * top edge, and a black square near the top-left corner.
 */
export function orientationPng(): Uint8Array {
  const png = new PNG({ width: W, height: H });
  for (let y = 0; y < H; y += 1)
    for (let x = 0; x < W; x += 1) {
      const i = (y * W + x) * 4;
      const left = x < W / 2;
      const top = y < H / 2;
      let c = left ? (top ? [0xc0, 0x00, 0x00] : [0x00, 0x70, 0xc0]) : top ? [0xff, 0xc0, 0x00] : [0x00, 0xb0, 0x50];
      if (y < 12) c = [0xff, 0xff, 0xff];
      if (x >= 12 && x < 36 && y >= 20 && y < 44) c = [0x00, 0x00, 0x00];
      png.data.set([...c, 0xff], i);
    }
  return new Uint8Array(PNG.sync.write(png));
}

/** Three stops, so the colors interpolate linearly (no two-stop curve). */
const STOPS =
  '<a:gsLst><a:gs pos="0"><a:srgbClr val="C00000"/></a:gs><a:gs pos="50000"><a:srgbClr val="FFC000"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="0070C0"/></a:gs></a:gsLst>';

const rws = (on: boolean): string => `rotWithShape="${on ? 1 : 0}"`;

const linear = (on: boolean, ang = 0, scaled = false): string =>
  `<a:gradFill ${rws(on)}>${STOPS}<a:lin ang="${ang * 60000}" scaled="${scaled ? 1 : 0}"/></a:gradFill>`;

/** A path gradient whose focus is the top-left corner, so its orientation shows. */
const pathFill = (on: boolean, path: 'circle' | 'rect' | 'shape'): string =>
  `<a:gradFill ${rws(on)}>${STOPS}<a:path path="${path}">` +
  '<a:fillToRect r="100000" b="100000"/></a:path></a:gradFill>';

const stretched = (on: boolean): string =>
  `<a:blipFill ${rws(on)}><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;

/** Tiles use the image with a stated resolution (`TILE_FIXTURE_DPI`), as every tiled fixture. */
const tiled = (on: boolean): string =>
  `<a:blipFill ${rws(on)}><a:blip r:embed="rIdDpi"/>` +
  '<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="none" algn="tl"/></a:blipFill>';

interface Turn {
  readonly rot?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/** The four turns of each row: 30°, 90°, 135°, and the last one per slide. */
const TURNS: readonly Turn[] = [{ rot: 30 }, { rot: 90 }, { rot: 135 }];

/** A 2.4 × 1.4 in shape in column `col` (0–3) and row `row` (0–1). */
const cell = (id: number, col: number, row: number, fill: string, turn: Turn, prst = 'rect'): string =>
  shape({
    id,
    x: (0.7 + col * 3.1) * IN,
    y: (1.4 + row * 3.2) * IN,
    cx: 2.4 * IN,
    cy: 1.4 * IN,
    prst,
    rot: (turn.rot ?? 0) * 60000,
    flipH: turn.flipH,
    flipV: turn.flipV,
    fill,
    line: '<a:ln><a:noFill/></a:ln>',
  });

/** Two rows: `rotWithShape="0"` on top, `rotWithShape="1"` below, with `last` as the fourth turn. */
function rows(fill: (on: boolean) => string, last: Turn, prst = 'rect'): string {
  const turns = [...TURNS, last];
  let out = '';
  for (let row = 0; row < 2; row += 1)
    turns.forEach((turn, col) => {
      out += cell(2 + row * 4 + col, col, row, fill(row === 1), turn, prst);
    });
  return out;
}

const FLIP_H_30: Turn = { rot: 30, flipH: true };
const FLIP_V_30: Turn = { rot: 30, flipV: true };

/** A picture (`p:pic`) with `rotWithShape` on its own `p:blipFill`. */
const pic = (id: number, col: number, row: number, on: boolean, turn: Turn): string => {
  const attrs = `${turn.rot ? ` rot="${turn.rot * 60000}"` : ''}${turn.flipH ? ' flipH="1"' : ''}`;
  return (
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill ${rws(on)}><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm${attrs}><a:off x="${Math.round((0.7 + col * 3.1) * IN)}" y="${Math.round((1.4 + row * 3.2) * IN)}"/>` +
    `<a:ext cx="${2.4 * IN}" cy="${1.4 * IN}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
  );
};

/** A 2 × 1.2 in child shape at (`x`, `y`) inches. */
const child = (id: number, x: number, y: number, fill: string, turn: Turn = {}): string =>
  shape({
    id,
    x: x * IN,
    y: y * IN,
    cx: 2 * IN,
    cy: 1.2 * IN,
    rot: (turn.rot ?? 0) * 60000,
    flipH: turn.flipH,
    fill,
    line: '<a:ln><a:noFill/></a:ln>',
  });

/** A group at (`x`, `y`) inches, 4.4 × 1.2 in, holding two children side by side. */
const grp = (id: number, x: number, y: number, turn: Turn, fills: [string, string], childTurn: Turn = {}): string =>
  group(
    {
      id,
      x: x * IN,
      y: y * IN,
      cx: 4.4 * IN,
      cy: 1.2 * IN,
      rot: (turn.rot ?? 0) * 60000,
      flipH: turn.flipH,
    },
    child(id + 1, x, y, fills[0], childTurn) + child(id + 2, x + 2.4, y, fills[1], childTurn)
  );

export function fillRotationDeck(): FixtureOptions {
  const rels = [['rIdImg', R_IMAGE, '../media/image1.png']] as [string, string, string][];
  const tileRels = [['rIdDpi', R_IMAGE, '../media/image2.png']] as [string, string, string][];
  return {
    media: [
      { name: 'image1.png', bytes: orientationPng(), contentType: 'image/png' },
      {
        name: 'image2.png',
        bytes: withResolution(orientationPng(), TILE_FIXTURE_DPI),
        contentType: 'image/png',
      },
    ],
    slides: [
      // Linear gradient, angle 0, not scaled.
      { layout: 'blank', shapes: rows((on) => linear(on), FLIP_H_30) },
      // Linear gradient, 45°, scaled.
      { layout: 'blank', shapes: rows((on) => linear(on, 45, true), FLIP_V_30) },
      // Circle path gradient, focus at the top-left corner.
      { layout: 'blank', shapes: rows((on) => pathFill(on, 'circle'), FLIP_H_30) },
      // Rectangle path gradient.
      { layout: 'blank', shapes: rows((on) => pathFill(on, 'rect'), FLIP_H_30) },
      // Shape path gradient on a right triangle.
      { layout: 'blank', shapes: rows((on) => pathFill(on, 'shape'), FLIP_H_30, 'rtTriangle') },
      // Stretched picture fill in a shape.
      { layout: 'blank', rels, shapes: rows(stretched, FLIP_H_30) },
      // Tiled picture fill in a shape.
      { layout: 'blank', rels: tileRels, shapes: rows(tiled, FLIP_V_30) },
      {
        // Pictures (`p:pic`) with `rotWithShape` on `p:blipFill`, two flipped shapes that are
        // not turned, and a gradient background.
        layout: 'blank',
        rels,
        background: `<p:bg><p:bgPr>${linear(false, 30)}<a:effectLst/></p:bgPr></p:bg>`,
        shapes:
          pic(2, 0, 0, false, { rot: 30 }) +
          pic(3, 1, 0, false, { rot: 135 }) +
          pic(4, 2, 0, false, FLIP_H_30) +
          pic(5, 0, 1, true, { rot: 30 }) +
          pic(6, 1, 1, true, { rot: 135 }) +
          pic(7, 2, 1, true, FLIP_H_30) +
          // Flipped, not turned: a `rotWithShape="0"` fill does not mirror.
          cell(8, 3, 0, linear(false), { flipH: true }) +
          cell(9, 3, 1, linear(false), { flipV: true }),
      },
      {
        // Groups: a turned group, a flipped group, and a turned group with turned children.
        // Each holds a `rotWithShape="0"` and a `rotWithShape="1"` fill.
        layout: 'blank',
        rels,
        shapes:
          grp(2, 0.8, 1.2, { rot: 30 }, [linear(false), linear(true)]) +
          grp(10, 7.4, 1.2, { flipH: true, rot: 20 }, [linear(false), linear(true)]) +
          grp(20, 0.8, 5, { rot: 30 }, [linear(false), linear(true)], { rot: 30 }) +
          grp(30, 7.4, 4.8, { rot: 60 }, [stretched(false), stretched(true)]),
      },
    ],
  };
}
