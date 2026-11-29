// Subscript baselines (`a:rPr@baseline` < 0, `CT_TextCharacterProperties`, ECMA-376 Part 1,
// 21.1.2.3.9). The cases are drops that the glyph origins of the reference PDFs show:
// `caps-scripts`, `font-effects`, and `text-runs` (Carlito), and `subscript-baselines` (Carlito,
// Liberation Sans, Liberation Serif, and Liberation Mono). Each drop is from the baseline of the
// rest of the line.

import { describe, expect, test } from 'bun:test';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide } from '../../cascade/index.ts';
import { createFixedMeasurer, layoutSlide, type TextLayout } from '../index.ts';
import { scriptRise } from '../text/line-metrics.ts';

const EMU_PER_PT = 12_700;

/** [size (pt), offset (%), reference drop (pt)]: exact drops not within 0.1 pt of a half point. */
const REFERENCE: readonly (readonly [number, number, number])[] = [
  // caps-scripts, font-effects, text-runs.
  [24, -25, 5], [32, -25, 7], [44, -25, 10], [60, -25, 14], [18, -10, 1], [18, -40, 6], [18, -50, 8],
  // subscript-baselines, slide 1: four fonts, 8 to 72 pt.
  [8, -5, 0], [12, -12, 0], [16, -20, 2], [20, -25, 4], [28, -33, 8], [36, -45, 15], [48, -60, 28],
  [72, -80, 57], [8, -25, 1], [12, -33, 3], [16, -45, 6], [20, -60, 11], [28, -80, 21], [36, -5, 1],
  [48, -12, 5], [72, -20, 13], [8, -60, 4], [12, -80, 9], [16, -5, 0], [20, -12, 1], [28, -20, 5],
  [36, -25, 8], [48, -33, 15], [72, -45, 31], [8, -12, 0], [12, -20, 1], [16, -25, 3], [20, -33, 6],
  [28, -45, 12], [36, -60, 21], [48, -80, 37], [72, -5, 3],
  // subscript-baselines, slides 2 and 3: spacing, anchors, columns, and table cells.
  [20, -30, 5], [16, -40, 5], [22, -15, 2], [24, -25, 5], [40, -20, 7], [12, -50, 5], [26, -10, 2],
  [26, -70, 17], [30, -33, 9], [44, -45, 19], [22, -30, 6], [26, -30, 7], [28, -30, 7], [28, -50, 13],
  [14, -8, 0], [24, -33, 7], [36, -60, 21], [16, -45, 6], [22, -20, 3],
]; // prettier-ignore

/** [size (pt), offset (%), reference drop (pt)]: exact drops on a half point (slide 4). */
const HALF_POINTS: readonly (readonly [number, number, number])[] = [
  [6, -25, 0], [10, -25, 2], [14, -25, 3], [18, -25, 3], [22, -25, 5], [26, -25, 5], [30, -25, 7],
  [34, -25, 8], [38, -25, 9], [42, -25, 10],
  [5, -50, 2], [7, -50, 3], [9, -50, 3], [11, -50, 5], [13, -50, 5], [15, -50, 7], [17, -50, 8],
  [19, -50, 9], [21, -50, 10],
  [15, -10, 0], [25, -10, 2], [35, -10, 3], [45, -10, 3],
  [5, -30, 0], [15, -30, 3], [25, -30, 7], [35, -30, 10],
]; // prettier-ignore

function shapeXml(bodyPr: string, size: number): string {
  const run = (baseline: number, text: string): string =>
    `<a:r><a:rPr lang="en-US" sz="${size}"${baseline ? ` baseline="${baseline}"` : ''}/><a:t>${text}</a:t></a:r>`;
  return (
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="4000000"/></a:xfrm>' +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>${bodyPr}` +
    `<a:lstStyle/><a:p>${run(0, 'H')}${run(-25000, 'sub')}${run(0, 'O')}</a:p></p:txBody></p:sp>`
  );
}

const drop = (size: number, offset: number): number => 0 - scriptRise(offset, size) / EMU_PER_PT;

describe('subscript baselines', () => {
  test('a subscript drops its offset rounded to a whole point, less 1 pt, as the PDFs show', () => {
    for (const [size, offset, ref] of REFERENCE)
      expect([size, offset, drop(size, offset)]).toEqual([size, offset, ref]);
  });

  test('at a half point the rule rounds up; the reference does so except at 1.5, 4.5, and 6.5 pt', () => {
    const off = HALF_POINTS.filter(([size, offset, ref]) => drop(size, offset) !== ref);
    const exact = ([size, offset]: readonly [number, number, number]) => (-offset * size) / 100;
    expect([...new Set(off.map(exact))].sort()).toEqual([1.5, 4.5, 6.5]);
    expect(off).toHaveLength(HALF_POINTS.filter((c) => [1.5, 4.5, 6.5].includes(exact(c))).length);
    for (const [size, offset, ref] of off) expect(drop(size, offset) - ref).toBe(1);
  });

  test('a fractional percentage drops as the whole percent (subscript-baselines, slide 4)', () => {
    // [size (pt), offset (%), reference drop (pt)]: Carlito and Liberation Sans agree.
    const cases = [
      [10, -24.5, 2],
      [10, -25.5, 2],
      [30, -24.833, 7],
      [30, -25.167, 7],
    ] as const;
    for (const [size, offset, ref] of cases)
      expect([size, offset, drop(size, offset)]).toEqual([size, offset, ref]);
    // 18 pt at -24.722 % and -25.278 % drop as 18 pt at -25 %: on the 4.5 pt half point, 1 pt low.
    expect(drop(18, -24.722)).toBe(drop(18, -25));
    expect(drop(18, -25.278)).toBe(drop(18, -25));
  });

  test('autofit scales the size first: 24 pt at 62.5 % and -25 % drops 3 pt', () => {
    const r = readPptx(
      buildPptx({
        slides: [
          {
            shapes: shapeXml('<a:bodyPr><a:normAutofit fontScale="62500"/></a:bodyPr>', 2400),
            layout: 'blank',
          },
        ],
      })
    );
    if (!r.ok) throw new Error('open failed');
    const shape = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer()).items.find(
      (it) => it.kind === 'shape'
    );
    const line = (shape as { text?: TextLayout } | undefined)!.text!.lines[0];
    expect(line.runs.find((g) => g.text === 'sub')!.rise).toBe(-3 * EMU_PER_PT);
  });

  test('a half point is exact before it is rounded: 50 pt at -29 % drops 14 pt', () => {
    // 29 / 100 * 50 is 14.499999999999998 in binary floating point; 29 * 50 / 100 is 14.5.
    expect(drop(50, -29)).toBe(14);
    expect(drop(25, -58)).toBe(14);
    expect(scriptRise(29, 50)).toBe(15 * EMU_PER_PT);
  });

  test('a small offset never raises a subscript, and no offset gives no rise', () => {
    expect(scriptRise(-5, 8)).toBe(0);
    expect(scriptRise(-1, 10)).toBe(0);
    expect(Object.is(scriptRise(0, 18), 0)).toBe(true);
    expect(Object.is(scriptRise(-5, 8), 0)).toBe(true);
  });

  test('layout puts a subscript run a whole number of points below the line baseline', () => {
    const run = (baseline: number, text: string): string =>
      `<a:r><a:rPr lang="en-US" sz="2000"${baseline ? ` baseline="${baseline}"` : ''}/><a:t>${text}</a:t></a:r>`;
    const shapes =
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="4000000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/>' +
      `<a:lstStyle/><a:p>${run(0, 'H')}${run(-25000, 'sub')}${run(0, 'O')}</a:p></p:txBody></p:sp>`;
    const r = readPptx(buildPptx({ slides: [{ shapes, layout: 'blank' }] }));
    if (!r.ok) throw new Error('open failed');
    const layout = layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer());
    const shape = layout.items.find((it) => it.kind === 'shape');
    const line = (shape as { text?: TextLayout } | undefined)!.text!.lines[0];
    expect(line.runs.find((g) => g.text === 'H')!.rise).toBe(0);
    // 25 % of 20 pt is 5 pt: the reference drops 4 pt (`subscript-baselines`, slide 1).
    expect(line.runs.find((g) => g.text === 'sub')!.rise).toBe(-4 * EMU_PER_PT);
  });
});
