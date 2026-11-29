/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/pptx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Inset lines (`a:ln/@algn="in"`, ECMA-376 Part 1, 20.1.2.2.24 ln; 20.1.10.39 ST_PenAlignment),
// as the SVG paint draws them: a stroke twice as wide, clipped to the inside of a closed path.

import { describe, expect, test } from 'bun:test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { resolveSlide } from '@pptx-editor.dev/core/cascade';
import { createFixedMeasurer, layoutSlide } from '@pptx-editor.dev/core/layout';
import { readPptx } from '@pptx-editor.dev/core/store';
import { buildPptx, shape } from '../../../../scripts/fixtures/builder.ts';
import { softEdgeSilhouette } from '../paint-effects.ts';
import { exportPdf } from '../index.ts';

const BEST = { fidelityPolicy: 'best-effort' } as const;
const IN = 914_400;
const W = 228_600;

const ln = (algn: string, inner = ''): string =>
  `<a:ln w="${W}" algn="${algn}"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>${inner}</a:ln>`;

/** The line widths that page 1 sets, and whether it clips even-odd, through pdf.js. */
async function ops(
  prst: string,
  line: string,
  o: { fill?: string; effects?: string } = {}
): Promise<{ widths: number[]; eoClip: boolean; eoClips: number; dashes: unknown[] }> {
  const bytes = buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({
          id: 2,
          x: IN,
          y: IN,
          cx: 2 * IN,
          cy: IN,
          prst,
          fill: o.fill ?? '<a:solidFill><a:srgbClr val="F2E3B8"/></a:solidFill>',
          line,
          ...(o.effects ? { effects: o.effects } : {}),
        }),
      },
    ],
  });
  const result = await exportPdf(bytes, BEST);
  const pdf = await getDocument({ data: result.bytes.slice(), useSystemFonts: false }).promise;
  const { fnArray, argsArray } = await (await pdf.getPage(1)).getOperatorList();
  const widths = fnArray
    .map((op, i) => (op === OPS.setLineWidth ? (argsArray[i] as [number])[0] : undefined))
    .filter((v): v is number => v !== undefined);
  const eoClips = fnArray.filter((op) => op === OPS.eoClip).length;
  const dashes = fnArray.flatMap((op, i) => (op === OPS.setDash ? [argsArray[i]] : []));
  return { widths, eoClip: eoClips > 0, eoClips, dashes };
}

describe('inset lines in the PDF export', () => {
  test('a closed path strokes twice as wide inside an even-odd clip', async () => {
    const inset = await ops('rect', ln('in'));
    expect(inset.eoClip).toBe(true);
    expect(inset.widths.at(-1)).toBeCloseTo(2 * W, 0);
    const centered = await ops('rect', ln('ctr'));
    expect(centered.eoClip).toBe(false);
    expect(centered.widths.at(-1)).toBeCloseTo(W, 0);
  });

  test('an open path keeps the centered stroke', async () => {
    const open = await ops('arc', ln('in'));
    expect(open.eoClip).toBe(false);
    expect(open.widths.at(-1)).toBeCloseTo(W, 0);
  });

  test('an unfilled inset outline casts its shadow from the band inside the path', async () => {
    const shadow =
      '<a:effectLst><a:outerShdw dist="190500" dir="2700000" algn="ctr" rotWithShape="0">' +
      '<a:srgbClr val="C00000"/></a:outerShdw></a:effectLst>';
    const o = { fill: '<a:noFill/>', effects: shadow };
    // The line: twice as wide inside its clip. The shadow: a band of the line's width on the
    // path moved inward, with no clip.
    const insetShadow = await ops('rect', ln('in'), o);
    expect(insetShadow.eoClips).toBe(1);
    expect(insetShadow.widths.some((v) => Math.abs(v - W) < 1)).toBe(true);
    expect(insetShadow.widths.some((v) => Math.abs(v - 2 * W) < 1)).toBe(true);
    expect((await ops('rect', ln('ctr'), o)).eoClips).toBe(0);
  });

  test('a soft edge fades an inset line from the edges of its band inside the path', () => {
    const silhouette = (algn: string, fill: string) => {
      const r = readPptx(
        buildPptx({
          slides: [
            {
              layout: 'blank',
              shapes: shape({ id: 2, x: 0, y: 0, cx: IN, cy: IN, fill, line: ln(algn) }),
            },
          ],
        })
      );
      if (!r.ok) throw new Error('open failed');
      const [item] = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer()).items;
      if (item.kind !== 'shape') throw new Error('no shape');
      return softEdgeSilhouette(item, { sourcePart: 'ppt/slides/slide1.xml' }, 1);
    };
    // Unfilled: the band's center line is the path moved half a width inward.
    const open = silhouette('in', '<a:noFill/>');
    expect(open.outlines).toHaveLength(1);
    const xs = open.outlines[0].flatMap((c) => (c.op === 'Z' ? [] : [c.x]));
    expect(Math.min(...xs)).toBeCloseTo(W / 2, 0);
    expect(Math.max(...xs)).toBeCloseTo(IN - W / 2, 0);
    expect(
      silhouette('ctr', '<a:noFill/>').outlines[0].some((c) => c.op !== 'Z' && c.x === 0)
    ).toBe(true);
    // Filled: the line adds nothing past the fill's edge.
    const filled = silhouette('in', '<a:solidFill><a:srgbClr val="F2E3B8"/></a:solidFill>');
    expect(filled.rimmed).toEqual([false]);
    expect(filled.outlines).toHaveLength(0);
  });

  test('dashes stroke the path moved inward, at the line width, with no clip', async () => {
    const flat = await ops('rect', ln('in', '<a:prstDash val="dash"/>'));
    expect(flat.eoClip).toBe(false);
    expect(flat.widths.at(-1)).toBeCloseTo(W, 0);
    expect(flat.dashes.at(-1)).toEqual([[4 * W, 3 * W], 0]);
    const dots = await ops(
      'rect',
      ln('in', '<a:prstDash val="sysDot"/>').replace('<a:ln ', '<a:ln cap="rnd" ')
    );
    // No clip: a centered stroke of the line's own width, with the centered pattern and phase.
    expect(dots.eoClip).toBe(false);
    expect(dots.widths.at(-1)).toBeCloseTo(W, 0);
    const centered = await ops(
      'rect',
      ln('ctr', '<a:prstDash val="sysDot"/>').replace('<a:ln ', '<a:ln cap="rnd" ')
    );
    expect(dots.dashes.at(-1)).toEqual(centered.dashes.at(-1));
  });
});
