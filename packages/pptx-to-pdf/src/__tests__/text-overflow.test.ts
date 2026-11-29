/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/pptx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Text that does not fit its frame (`a:bodyPr@vertOverflow`, `@horzOverflow`, ECMA-376 Part 1,
// 21.1.2.1.1) in the PDF: the same lines as the SVG paint, cut to the same frame.

import { describe, expect, test } from 'bun:test';
import { getDocument, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { buildPptx, para, run, shape } from '../../../../scripts/fixtures/builder.ts';
import { exportPdf } from '../index.ts';

const IN = 914_400;
const BEST = { fidelityPolicy: 'best-effort' } as const;

function deck(attrs: string, effects = ''): Uint8Array {
  const lines = Array.from({ length: 8 }, (_, i) =>
    para(run(`Row ${i + 1} words`, 'sz="2000"', '<a:latin typeface="Liberation Sans"/>'))
  ).join('');
  return buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({
          id: 2,
          x: IN,
          y: IN,
          cx: 3 * IN,
          cy: IN,
          text: lines,
          effects,
          bodyPr: `<a:bodyPr wrap="square"${attrs}><a:noAutofit/></a:bodyPr>`,
        }),
      },
    ],
  });
}

async function page(attrs: string, effects = ''): Promise<{ text: string; clips: number }> {
  const result = await exportPdf(deck(attrs, effects), BEST);
  const pdf = await getDocument({ data: result.bytes.slice(), useSystemFonts: false }).promise;
  const p = await pdf.getPage(1);
  const content = await p.getTextContent();
  const text = content.items.map((i) => ('str' in i ? i.str : '')).join('|');
  const { fnArray } = await p.getOperatorList();
  const clips = fnArray.filter((op) => op === OPS.clip || op === OPS.eoClip).length;
  return { text, clips };
}

describe('text overflow in the PDF', () => {
  test('overflow draws every line', async () => {
    const { text } = await page('');
    for (let i = 1; i <= 8; i += 1) expect(text).toContain(`Row ${i} words`);
  });

  test('own clip draws the whole lines that fit and leaves out the others', async () => {
    const plain = await page('');
    const clipped = await page(' vertOverflow="clip"');
    // Whole lines only: no line is cut, so no clip path is needed.
    expect(clipped.clips).toBe(plain.clips);
    expect(clipped.text).toContain('Row 1 words');
    expect(clipped.text).not.toContain('Row 8 words');
    expect(clipped.text).not.toContain('\u2026');
  });

  test('horzOverflow clip cuts the text at the sides of the frame', async () => {
    const plain = await page('');
    const clipped = await page(' horzOverflow="clip"');
    expect(clipped.clips).toBe(plain.clips + 1);
  });

  test('a text shadow is cut as the text is: the silhouette enters the same clip', async () => {
    const shadow =
      '<a:effectLst><a:outerShdw blurRad="0" dist="38100" dir="2700000" algn="tl" rotWithShape="0">' +
      '<a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw></a:effectLst>';
    const plain = await page('', shadow);
    const clipped = await page(' horzOverflow="clip"', shadow);
    // One clip for the text, and one for its silhouette, which the shadow fills.
    expect(clipped.clips).toBe(plain.clips + 2);
  });

  test('ellipsis draws the lines that fit and marks the last one', async () => {
    const { text, clips } = await page(' vertOverflow="ellipsis"');
    expect(clips).toBe((await page('')).clips);
    expect(text).toContain('Row 1 words');
    expect(text).toContain('…');
    expect(text).not.toContain('Row 8 words');
  });
});
