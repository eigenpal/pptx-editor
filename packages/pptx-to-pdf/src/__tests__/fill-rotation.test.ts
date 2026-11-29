/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/pptx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// `rotWithShape="0"` (ECMA-376 Part 1, 20.1.8.33 gradFill, CT_GradientFillProperties; 19.3.1.4
// and 20.1.8.14 blipFill, CT_BlipFillProperties): the fill draws square to the slide over its
// frame (`unturnedFillFrame`), as in the SVG paint.

import { describe, expect, test } from 'bun:test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { PNG } from 'pngjs';
import { buildPptx, group, shape } from '../../../../scripts/fixtures/builder.ts';
import type { ResolvedFill } from '@pptx-editor.dev/core/cascade';
import {
  boxMatrix,
  invert,
  multiply,
  type GeometryPath,
  type Matrix,
} from '@pptx-editor.dev/core/layout';
import { shapeGradientBands, unturnedFillFrame } from '@pptx-editor.dev/core/output';
import { exportPdf, type PdfExportResult } from '../index.ts';

const BEST = { fidelityPolicy: 'best-effort' } as const;
const IN = 914_400;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/** A 2 × 2 opaque PNG. */
function png(): Uint8Array {
  const p = new PNG({ width: 2, height: 2 });
  p.data.fill(200);
  return new Uint8Array(PNG.sync.write(p));
}

const GRAD = (on: boolean, shade = '<a:lin ang="0" scaled="0"/>'): string =>
  `<a:gradFill rotWithShape="${on ? 1 : 0}"><a:gsLst><a:gs pos="0"><a:srgbClr val="C00000"/></a:gs>` +
  '<a:gs pos="50000"><a:srgbClr val="FFC000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0070C0"/></a:gs>' +
  `</a:gsLst>${shade}</a:gradFill>`;

function deck(shapes: string): Uint8Array {
  return buildPptx({
    slides: [{ layout: 'blank', rels: [['rIdImg', R_IMAGE, '../media/image1.png']], shapes }],
    media: [{ name: 'image1.png', bytes: png(), contentType: 'image/png' }],
  });
}

/**
 * The product of the transforms that apply at the first paint operator `paint` of page 1: the
 * transforms after the last save that is still open there, multiplied in order.
 */
async function transformAt(result: PdfExportResult, paint: number): Promise<number[] | null> {
  return (await transformsAt(result, paint))[0] ?? null;
}

/**
 * The transforms at each paint operator `paint` of page 1, in order. pdf.js folds a path and its
 * paint operator into one `constructPath`, which counts as that operator.
 */
async function transformsAt(result: PdfExportResult, paint: number): Promise<number[][]> {
  const out: number[][] = [];
  const pdf = await getDocument({ data: result.bytes.slice(), useSystemFonts: false }).promise;
  const { fnArray, argsArray } = await (await pdf.getPage(1)).getOperatorList();
  const stack: number[][] = [[1, 0, 0, 1, 0, 0]];
  const mul = (m: number[], n: number[]): number[] => [
    n[0] * m[0] + n[1] * m[2],
    n[0] * m[1] + n[1] * m[3],
    n[2] * m[0] + n[3] * m[2],
    n[2] * m[1] + n[3] * m[3],
    n[4] * m[0] + n[5] * m[2] + m[4],
    n[4] * m[1] + n[5] * m[3] + m[5],
  ];
  for (let i = 0; i < fnArray.length; i += 1) {
    const op = fnArray[i];
    if (op === OPS.save) stack.push([...stack[stack.length - 1]]);
    else if (op === OPS.restore) stack.pop();
    else if (op === OPS.transform)
      stack[stack.length - 1] = mul(stack[stack.length - 1], argsArray[i] as number[]);
    else if (op === paint || (op === OPS.constructPath && (argsArray[i] as [number])[0] === paint))
      out.push(stack[stack.length - 1]);
  }
  return out;
}

/** Slide EMU, y down → page points, y up, for a 16:9 slide (`exportPdf`). */
const PAGE: Matrix = [1 / 12_700, 0, 0, -1 / 12_700, 0, 6_858_000 / 12_700];

/** Expect two transforms to be equal within `eps` on each entry. */
function expectMatrix(got: readonly number[], want: readonly number[], eps = 1e-6): void {
  got.forEach((v, i) => expect(Math.abs(v - want[i]!)).toBeLessThan(i < 4 ? eps : eps * 1e5));
}

/** The frame of `fill` on a 2 × 1 in box at (1 in, 1 in) turned by `rot`, with own flips. */
function frameOf(fill: ResolvedFill, rot: number, flipH = false, paths?: readonly GeometryPath[]) {
  const x = { x: IN, y: IN, cx: 2 * IN, cy: IN, rot, flipH, flipV: false };
  const matrix = boxMatrix(x);
  return { matrix, frame: unturnedFillFrame(fill, { matrix, paths }, 2 * IN, IN)! };
}

/** The `triangle` preset (adjustment 50 %) in a 2 × 1 in box. */
const TRIANGLE = [
  {
    fill: 'norm',
    stroke: true,
    commands: [
      { op: 'M', x: 0, y: IN },
      { op: 'L', x: IN, y: 0 },
      { op: 'L', x: 2 * IN, y: IN },
      { op: 'Z' },
    ],
  },
] as unknown as GeometryPath[];

const LINEAR0: ResolvedFill = {
  type: 'linear',
  stops: [],
  angle: 0,
  scaled: false,
  rotWithShape: false,
};

/** The angle of a transform's x axis on the page, in degrees (y up, as PDF). */
const angleOf = (m: number[]): number => (Math.atan2(m[1], m[0]) * 180) / Math.PI;

const box = (fill: string, rot = 30) =>
  shape({ id: 2, x: IN, y: IN, cx: 2 * IN, cy: IN, rot: rot * 60000, fill });

describe('fills that do not turn with the shape', () => {
  test('a linear gradient shades square to the page; one that turns shades turned', async () => {
    const fixed = await transformAt(await exportPdf(deck(box(GRAD(false))), BEST), OPS.shadingFill);
    expect(angleOf(fixed!)).toBeCloseTo(0, 4);
    const turning = await transformAt(
      await exportPdf(deck(box(GRAD(true))), BEST),
      OPS.shadingFill
    );
    // 30° clockwise on the slide is −30° on the page, whose y axis points up.
    expect(angleOf(turning!)).toBeCloseTo(-30, 4);
  });

  test('a circle path gradient and a shape gradient shade square to the page', async () => {
    const circle = await transformAt(
      await exportPdf(deck(box(GRAD(false, '<a:path path="circle"/>'))), BEST),
      OPS.shadingFill
    );
    expect(angleOf(circle!)).toBeCloseTo(0, 4);
    const rect = await transformAt(
      await exportPdf(deck(box(GRAD(false, '<a:path path="rect"/>'))), BEST),
      OPS.shadingFill
    );
    expect(angleOf(rect!)).toBeCloseTo(0, 4);
  });

  test('a picture fill and a picture draw their image square to the page', async () => {
    const fill = `<a:blipFill rotWithShape="0"><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
    const shaped = await transformAt(await exportPdf(deck(box(fill)), BEST), OPS.paintImageXObject);
    expect(angleOf(shaped!)).toBeCloseTo(0, 4);
    const pic = (on: boolean): string =>
      '<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      `<p:blipFill rotWithShape="${on ? 1 : 0}"><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm rot="1800000"><a:off x="${IN}" y="${IN}"/><a:ext cx="${2 * IN}" cy="${IN}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
    const fixed = await transformAt(await exportPdf(deck(pic(false)), BEST), OPS.paintImageXObject);
    expect(angleOf(fixed!)).toBeCloseTo(0, 4);
    const turning = await transformAt(
      await exportPdf(deck(pic(true)), BEST),
      OPS.paintImageXObject
    );
    expect(angleOf(turning!)).toBeCloseTo(-30, 4);
  });

  test('a group fill, a fill overlay, and a picture shape fill shade square to the page', async () => {
    const g = group(
      { id: 5, x: IN, y: IN, cx: 2 * IN, cy: IN, fill: GRAD(false) },
      box('<a:grpFill/>')
    );
    expect(
      angleOf((await transformAt(await exportPdf(deck(g), BEST), OPS.shadingFill))!)
    ).toBeCloseTo(0, 4);
    const overlay = shape({
      id: 2,
      x: IN,
      y: IN,
      cx: 2 * IN,
      cy: IN,
      rot: 30 * 60000,
      fill: '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
      effects: `<a:effectLst><a:fillOverlay blend="mult">${GRAD(false)}</a:fillOverlay></a:effectLst>`,
    });
    expect(
      angleOf((await transformAt(await exportPdf(deck(overlay), BEST), OPS.shadingFill))!)
    ).toBeCloseTo(0, 4);
    const pic =
      '<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr><a:xfrm rot="1800000"><a:off x="${IN}" y="${IN}"/><a:ext cx="${2 * IN}" cy="${IN}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${GRAD(false)}</p:spPr></p:pic>`;
    expect(
      angleOf((await transformAt(await exportPdf(deck(pic), BEST), OPS.shadingFill))!)
    ).toBeCloseTo(0, 4);
  });

  test('the shading maps the whole frame: place and size; a flip does not mirror it', async () => {
    for (const flipH of [false, true]) {
      const shapes = shape({
        id: 2,
        x: IN,
        y: IN,
        cx: 2 * IN,
        cy: IN,
        rot: 30 * 60000,
        flipH,
        fill: GRAD(false),
      });
      const got = await transformAt(await exportPdf(deck(shapes), BEST), OPS.shadingFill);
      const { matrix, frame } = frameOf(LINEAR0, 30, flipH);
      expectMatrix(got!, multiply(PAGE, multiply(matrix, frame.toBox)));
    }
  });

  test('shape gradient bands trace the outline back in the frame', async () => {
    const tri = shape({
      id: 2,
      x: IN,
      y: IN,
      cx: 2 * IN,
      cy: IN,
      rot: 30 * 60000,
      prst: 'triangle',
      fill: GRAD(false, '<a:path path="shape"/>'),
    });
    const fills = await transformsAt(await exportPdf(deck(tri), BEST), OPS.eoFill);
    const fill: ResolvedFill = {
      type: 'path',
      path: 'shape',
      stops: [
        { pos: 0, color: { r: 192, g: 0, b: 0, a: 1 } },
        { pos: 0.5, color: { r: 255, g: 192, b: 0, a: 1 } },
        { pos: 1, color: { r: 0, g: 112, b: 192, a: 1 } },
      ],
      fillToRect: { l: 0, t: 0, r: 0, b: 0 },
      rotWithShape: false,
    };
    const { matrix, frame } = frameOf(fill, 30, false, TRIANGLE);
    const { cx, cy, bands } = shapeGradientBands(fill, fill.stops, frame.w, frame.h);
    const k = bands[1]!.scale;
    const inv = invert(frame.toBox);
    const want = multiply(
      PAGE,
      multiply(matrix, multiply(frame.toBox, multiply([k, 0, 0, k, cx - k * cx, cy - k * cy], inv)))
    );
    // The second band (the first is the whole outline at scale 1).
    expect(
      fills.some((m) => m.every((v, i) => Math.abs(v - want[i]!) < (i < 4 ? 1e-6 : 0.1)))
    ).toBe(true);
  });

  // The tiles draw as a form at the current transform (`paint-picture.ts`).
  test('a tiled picture fill tiles square to the page', async () => {
    const tile = '<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="none" algn="tl"/>';
    const fill = `<a:blipFill rotWithShape="0"><a:blip r:embed="rIdImg"/>${tile}</a:blipFill>`;
    const got = await transformAt(
      await exportPdf(deck(box(fill)), BEST),
      OPS.paintFormXObjectBegin
    );
    expect(angleOf(got!)).toBeCloseTo(0, 4);
    // The same frame as a gradient's: it depends on the box only.
    const { matrix, frame } = frameOf(LINEAR0, 30);
    expectMatrix(got!, multiply(PAGE, multiply(matrix, frame.toBox)));
  });
});
