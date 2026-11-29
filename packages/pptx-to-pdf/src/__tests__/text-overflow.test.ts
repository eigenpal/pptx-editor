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

function deck(attrs: string): Uint8Array {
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
          bodyPr: `<a:bodyPr wrap="square"${attrs}><a:noAutofit/></a:bodyPr>`,
        }),
      },
    ],
  });
}

async function page(attrs: string): Promise<{ text: string; clips: number }> {
  const result = await exportPdf(deck(attrs), BEST);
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

  test('clip cuts the text to the frame and leaves out the lines below it', async () => {
    const plain = await page('');
    const clipped = await page(' vertOverflow="clip"');
    expect(clipped.clips).toBe(plain.clips + 1);
    expect(clipped.text).toContain('Row 1 words');
    expect(clipped.text).not.toContain('Row 8 words');
  });

  test('ellipsis draws the lines that fit and marks the last one', async () => {
    const { text, clips } = await page(' vertOverflow="ellipsis"');
    expect(clips).toBe((await page('')).clips);
    expect(text).toContain('Row 1 words');
    expect(text).toContain('…');
    expect(text).not.toContain('Row 8 words');
  });
});
