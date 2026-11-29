// Subscript baselines (`a:rPr@baseline` < 0, ECMA-376 Part 1, 21.1.2.3.9). The cases are the
// 13 subscripts of the reference PDFs of `caps-scripts`, `font-effects`, and `text-runs`: the
// unrounded line baseline of the line model, and the drop that the PDF glyph origins show.

import { describe, expect, test } from 'bun:test';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide } from '../../cascade/index.ts';
import { createFixedMeasurer, layoutSlide, type TextLayout } from '../index.ts';
import { roundToWholePoint, subscriptRise } from '../text/line-metrics.ts';

const EMU_PER_PT = 12_700;

/** [unrounded baseline from the text top (pt), exact drop (pt), reference drop (pt)]. */
const REFERENCE: readonly (readonly [number, number, number])[] = [
  // caps-scripts, 10 to 60 pt at -25 %.
  [8.16, 2.5, 2],
  [22.224, 3.5, 3],
  [40.608, 4.5, 3],
  [64.944, 6, 5],
  [97.392, 8, 7],
  [141.744, 11, 10],
  [202.32, 15, 14],
  // caps-scripts, 18 pt at -10 %, -25 %, and -50 %.
  [116.448, 1.8, 1],
  [141.888, 4.5, 3],
  [167.328, 9, 8],
  // font-effects, 18 pt at -25 % and -40 %.
  [34.128, 4.5, 3],
  [34.128, 7.2, 6],
  // text-runs, 18 pt at -25 %.
  [107.568, 4.5, 3],
];

describe('subscript baselines', () => {
  test('every reference subscript drops as the PDF shows', () => {
    for (const [baseline, exact, drop] of REFERENCE)
      expect(subscriptRise(exact * EMU_PER_PT, baseline * EMU_PER_PT)).toBe(-drop * EMU_PER_PT);
  });

  test('the subscript baseline lies on the whole-point grid of the text top', () => {
    for (const [baseline, exact] of REFERENCE) {
      const placed = roundToWholePoint(baseline * EMU_PER_PT);
      const sub = placed - subscriptRise(exact * EMU_PER_PT, baseline * EMU_PER_PT);
      expect(Math.abs(sub % EMU_PER_PT)).toBe(0);
    }
  });

  test('a small offset never raises a subscript', () => {
    expect(subscriptRise(0.1 * EMU_PER_PT, 10.4 * EMU_PER_PT)).toBe(0);
    expect(subscriptRise(0, 10.6 * EMU_PER_PT)).toBe(0);
  });

  test('layout puts a subscript run on the grid, above its exact drop', () => {
    const run = (baseline: number, text: string): string =>
      `<a:r><a:rPr lang="en-US" sz="1800"${baseline ? ` baseline="${baseline}"` : ''}/><a:t>${text}</a:t></a:r>`;
    const shapes =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="4000000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>' +
      `<a:lstStyle/><a:p>${run(0, 'H')}${run(-25000, 'sub')}${run(0, 'O')}</a:p></p:txBody></p:sp>`;
    const r = readPptx(buildPptx({ slides: [{ shapes, layout: 'blank' }] }));
    if (!r.ok) throw new Error('open failed');
    const layout = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer());
    const shape = layout.items.find((it) => it.kind === 'shape');
    const text = (shape as { text?: TextLayout } | undefined)?.text;
    const line = text!.lines[0];
    const sub = line.runs.find((g) => g.text === 'sub')!;
    expect(line.runs.find((g) => g.text === 'H')!.rise).toBe(0);
    // 25 % of 18 pt is 4.5 pt. The subscript drops a whole number of points, less than that.
    expect(Math.abs(sub.rise % EMU_PER_PT)).toBe(0);
    expect(-sub.rise).toBeLessThan(4.5 * EMU_PER_PT);
    expect(-sub.rise).toBeGreaterThanOrEqual(3 * EMU_PER_PT);
  });
});
