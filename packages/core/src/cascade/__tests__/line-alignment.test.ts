// The stroke alignment of an outline: `a:ln/@algn` (ECMA-376 Part 1, 20.1.2.2.24 ln,
// CT_LineProperties) with the values of ST_PenAlignment (20.1.10.39): `ctr` and `in`. The
// cascade resolves it like the other line attributes: the direct `a:ln` wins over the style
// line (`a:lnRef`, 20.1.4.2.19), and a placeholder inherits the `a:ln` of its layout.

import { describe, expect, test } from 'bun:test';
import { buildPptx, shape, type FixtureOptions } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { createPptxEditor } from '../../editor/index.ts';
import { resolveSlide, type ResolvedLine } from '../index.ts';

const IN = 914_400;
const NAVY = '<a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>';

const STYLE =
  '<p:style><a:lnRef idx="2"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>';

function linesOf(opts: FixtureOptions): (ResolvedLine | undefined)[] {
  const r = readPptx(buildPptx(opts));
  if (!r.ok) throw new Error('open failed');
  return resolveSlide(r.pkg, 0)!.elements.map((el) => (el.kind === 'shape' ? el.line : undefined));
}

const box = (id: number, line: string, style?: string): string =>
  shape({ id, x: id * IN, y: IN, cx: IN, cy: IN, line, ...(style ? { style } : {}) });

describe('a:ln/@algn', () => {
  test('`in` resolves to an inset line; `ctr`, no value, and other values stay centered', () => {
    const [inset, ctr, none, other] = linesOf({
      slides: [
        {
          layout: 'blank',
          shapes:
            box(2, `<a:ln w="38100" algn="in">${NAVY}</a:ln>`) +
            box(3, `<a:ln w="38100" algn="ctr">${NAVY}</a:ln>`) +
            box(4, `<a:ln w="38100">${NAVY}</a:ln>`) +
            box(5, `<a:ln w="38100" algn="out">${NAVY}</a:ln>`),
        },
      ],
    });
    expect(inset?.align).toBe('in');
    for (const line of [ctr, none, other]) {
      expect(line).toBeDefined();
      expect(line?.align).toBeUndefined();
    }
  });

  test('the direct line wins over the style line, and the style line fills in the rest', () => {
    // The fixture theme's line styles say `algn="ctr"`.
    const [direct, styled] = linesOf({
      slides: [
        {
          layout: 'blank',
          shapes:
            box(2, '<a:ln w="228600" algn="in"/>', STYLE) + box(3, '<a:ln w="228600"/>', STYLE),
        },
      ],
    });
    expect(direct?.align).toBe('in');
    expect(direct?.width).toBe(228_600);
    // The color comes from the style's `a:lnRef` (accent 2).
    expect(direct?.fill).toEqual({ type: 'solid', color: { r: 0xed, g: 0x7d, b: 0x31, a: 1 } });
    expect(styled?.align).toBeUndefined();
  });

  test('a placeholder inherits the inset line of its layout placeholder', () => {
    const ph = (id: number, spPr: string, txt = true): string =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Placeholder ${id}"/><p:cNvSpPr/>` +
      '<p:nvPr><p:ph type="body" idx="13"/></p:nvPr></p:nvSpPr>' +
      `<p:spPr>${spPr}</p:spPr>` +
      (txt
        ? '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>'
        : '') +
      '</p:sp>';
    const [line] = linesOf({
      layouts: [
        {
          name: 'Inset',
          shapes: ph(
            2,
            `<a:xfrm><a:off x="${IN}" y="${IN}"/><a:ext cx="${IN}" cy="${IN}"/></a:xfrm>` +
              `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="228600" algn="in">${NAVY}</a:ln>`
          ),
        },
      ],
      slides: [{ layoutName: 'Inset', shapes: ph(2, '') }],
    });
    expect(line?.align).toBe('in');
    expect(line?.width).toBe(228_600);
  });

  test('an edit of the line keeps `algn` through save and reopen', async () => {
    const editor = createPptxEditor({ fixedMeasurer: true, substitutes: false });
    const bytes = buildPptx({
      slides: [{ layout: 'blank', shapes: box(2, `<a:ln w="38100" algn="in">${NAVY}</a:ln>`) }],
    });
    expect((await editor.load(bytes)).ok).toBe(true);
    const [item] = editor.session!.layout(0)!.items;
    editor.setSelection({ kind: 'shapes', nodeIds: [item.element.nodeId] });
    expect(editor.exec({ type: 'setLineWidth', points: 12 }).ok).toBe(true);
    expect(editor.exec({ type: 'setLineColor', color: '#C00000' }).ok).toBe(true);
    expect(editor.exec({ type: 'setLineDash', dash: 'dash' }).ok).toBe(true);
    const r = readPptx(editor.save()!);
    if (!r.ok) throw new Error('reopen failed');
    const el = resolveSlide(r.pkg, 0)!.elements[0];
    if (el.kind !== 'shape') throw new Error('no shape');
    expect(el.line?.align).toBe('in');
    expect(el.line?.width).toBe(12 * 12_700);
    expect(el.line?.dash).toBe('dash');
  });
});
