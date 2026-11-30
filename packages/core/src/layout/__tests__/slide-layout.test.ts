import { describe, expect, test } from 'bun:test';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide } from '../../cascade/index.ts';
import {
  apply,
  createFixedMeasurer,
  layoutSlide,
  type LayoutItem,
  type Matrix,
  type SlideLayout,
} from '../index.ts';

const text = (id: number, x: number, flip = ''): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm${flip}><a:off x="${x}" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>';

const group = (flip: string, rot = 0, child = text(11, 0)): string =>
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  `<p:grpSpPr><a:xfrm${flip}${rot ? ` rot="${rot}"` : ''}><a:off x="0" y="0"/><a:ext cx="3000000" cy="1000000"/>` +
  '<a:chOff x="0" y="0"/><a:chExt cx="3000000" cy="1000000"/></a:xfrm></p:grpSpPr>' +
  `${child}</p:grpSp>`;

function open(shapes: string): SlideLayout {
  const r = readPptx(buildPptx({ slides: [{ shapes, layout: 'blank' }] }));
  if (!r.ok) throw new Error('open failed');
  return layoutSlide(resolveSlide(r.pkg, 0)!, createFixedMeasurer());
}

function firstShape(items: readonly LayoutItem[]): Extract<LayoutItem, { kind: 'shape' }> {
  for (const it of items) {
    if (it.kind === 'shape') return it;
    if (it.kind === 'group') return firstShape(it.children);
  }
  throw new Error('no shape');
}

const det = (m: Matrix): number => m[0] * m[3] - m[1] * m[2];
const round = (m: Matrix): number[] => m.slice(0, 4).map((v) => Math.round(v * 1000) / 1000 + 0);

describe('text in flipped groups (R2)', () => {
  test('a horizontally flipped group keeps its text upright and readable', () => {
    const shape = firstShape(open(group(' flipH="1"')).items);
    expect(det(shape.textMatrix!)).toBeGreaterThan(0);
    expect(round(shape.textMatrix!)).toEqual([1, 0, 0, 1]);
    // The text sits where the mirrored child is: the right third of the group.
    const c = apply(shape.textMatrix!, 500_000, 500_000);
    expect(c.x).toBeCloseTo(2_500_000, 0);
  });

  test('a vertically flipped group turns its text 180 degrees', () => {
    const shape = firstShape(open(group(' flipV="1"')).items);
    expect(det(shape.textMatrix!)).toBeGreaterThan(0);
    expect(round(shape.textMatrix!)).toEqual([-1, 0, 0, -1]);
  });

  test('flips cancel: a flipV child in a flipV group is upright', () => {
    const shape = firstShape(open(group(' flipV="1"', 0, text(11, 0, ' flipV="1"'))).items);
    expect(round(shape.textMatrix!)).toEqual([1, 0, 0, 1]);
  });

  test('a rotated, mirrored group mirrors the rotation, never the glyphs', () => {
    const shape = firstShape(open(group(' flipH="1"', 30 * 60_000)).items);
    const m = shape.textMatrix!;
    expect(det(m)).toBeGreaterThan(0);
    expect((Math.atan2(m[1], m[0]) * 180) / Math.PI).toBeCloseTo(30, 6);
  });

  test('text in a flipped group matches the same shape flipped on its own', () => {
    // Ungrouping a flipped group gives the child the group's flip: the text must not move.
    const grouped = firstShape(open(group(' flipH="1"', 0, text(11, 2_000_000))).items);
    const alone = firstShape(open(text(11, 0, ' flipH="1"')).items);
    expect(round(grouped.textMatrix!)).toEqual(round(alone.textMatrix!));
    expect(grouped.textMatrix![4]).toBeCloseTo(alone.textMatrix![4], 3);
  });

  test('shapes flipped on their own keep the existing rule', () => {
    expect(round(firstShape(open(text(2, 0, ' flipH="1"')).items).textMatrix!)).toEqual([
      1, 0, 0, 1,
    ]);
    expect(round(firstShape(open(text(2, 0, ' flipV="1"')).items).textMatrix!)).toEqual([
      -1, 0, 0, -1,
    ]);
  });
});

describe('an empty text body', () => {
  // A text box and a placeholder with no character still get one line: the caret of a press
  // in them needs its position and height. The line paints no glyph and no bullet.
  const empty =
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>' +
    '<a:p><a:pPr><a:buChar char="&#8226;"/></a:pPr><a:endParaRPr lang="en-US" sz="2000"/></a:p>' +
    '</p:txBody></p:sp>';

  test('has one line with no glyph run and no bullet', () => {
    const shape = firstShape(open(empty).items);
    expect(shape.element.kind === 'shape' && shape.element.textBox).toBe(true);
    expect(shape.text?.lines.length).toBe(1);
    const line = shape.text!.lines[0];
    expect(line.end).toBe(line.start);
    expect(line.runs.filter((r) => r.kind !== 'bullet' && r.text.length > 0)).toEqual([]);
    expect(line.runs.some((r) => r.kind === 'bullet')).toBe(false);
    expect(line.fontHeight).toBeGreaterThan(0);
  });
});

describe('anchorCtr, just, and dist anchoring (ECMA-376 Part 1, 21.1.2.1.1, 20.1.10.60)', () => {
  const W = 3_000_000;
  const H = 2_000_000;
  const INS = 91_440;
  const p = (t: string, pPr = ''): string =>
    `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${t}</a:t></a:r></a:p>`;
  const sp = (bodyPr: string, paras: string, cx = W, cy = H): string =>
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr wrap="square" lIns="${INS}" tIns="45720" rIns="${INS}" bIns="45720"${bodyPr}><a:noAutofit/></a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`;
  const linesOf = (shapes: string) => firstShape(open(shapes).items).text!.lines;
  const left = (l: { caretX: readonly number[] }): number => l.caretX[0];
  const width = (l: { caretX: readonly number[] }): number => l.caretX.at(-1)! - l.caretX[0];
  const three = p('Short') + p('A much wider line') + p('Mid line');

  test('moves left-aligned lines right by half the room of the widest line', () => {
    const off = linesOf(sp('', three));
    const on = linesOf(sp(' anchorCtr="1"', three));
    const widest = Math.max(...off.map(width));
    const half = (W - 2 * INS - widest) / 2;
    expect(half).toBeGreaterThan(0);
    on.forEach((line, i) => {
      expect(left(line)).toBeCloseTo(left(off[i]) + half, 3);
      expect(line.runs[0].x[0]).toBeCloseTo(off[i].runs[0].x[0] + half, 3);
      expect(line.top).toBe(off[i].top);
    });
    // The widest line is centered in the box.
    const wide = on[1];
    expect(left(wide) + width(wide) / 2).toBeCloseTo(W / 2, 3);
    // anchorCtr="0" is the default, and the value is an xsd:boolean.
    expect(linesOf(sp(' anchorCtr="0"', three)).map(left)).toEqual(off.map(left));
    expect(linesOf(sp(' anchorCtr="false"', three)).map(left)).toEqual(off.map(left));
    expect(linesOf(sp(' anchorCtr="true"', three)).map(left)).toEqual(on.map(left));
  });

  test('moves no line when the lines touch both insets', () => {
    // A right-aligned and a left-aligned line: the text spans the column.
    for (const rtl of ['', ' rtl="1"']) {
      const paras =
        p('Right short', `<a:pPr algn="r"${rtl}/>`) + p('Left short', `<a:pPr algn="l"${rtl}/>`);
      // A width that is not a whole number of points: right-to-left lines end on a whole point.
      const off = linesOf(sp('', paras, W + 3000));
      expect(linesOf(sp(' anchorCtr="1"', paras, W + 3000)).map(left)).toEqual(off.map(left));
    }
  });

  test('moves every line by the same amount: right-aligned and centered lines too', () => {
    const r = '<a:pPr algn="r"/>';
    const c = '<a:pPr algn="ctr"/>';
    const paras = p('Right short', r) + p('A much wider right line', r) + p('Center', c);
    const off = linesOf(sp('', paras));
    const on = linesOf(sp(' anchorCtr="1"', paras));
    const dx = left(on[1]) - left(off[1]);
    expect(dx).toBeLessThan(0);
    on.forEach((line, i) => expect(left(line) - left(off[i])).toBeCloseTo(dx, 3));
    expect(left(on[1]) + width(on[1]) / 2).toBeCloseTo(W / 2, 3);
  });

  test('centers right-to-left text on the box', () => {
    const rtl = '<a:pPr algn="r" rtl="1"/>';
    const paras = p('Short', rtl) + p('A much wider line', rtl);
    const off = linesOf(sp('', paras));
    const on = linesOf(sp(' anchorCtr="1"', paras));
    const dx = left(on[1]) - left(off[1]);
    expect(dx).toBeLessThan(0);
    expect(left(on[0]) - left(off[0])).toBeCloseTo(dx, 3);
    // Right-to-left lines end on a whole point (`rtlLeadingEdge`), less than 1 pt from the inset.
    expect(Math.abs(left(on[1]) + width(on[1]) / 2 - W / 2)).toBeLessThan(12_700);
  });

  test('leading spaces draw nothing, so they do not widen the box', () => {
    // `    T` draws from its fifth caret position; `Short` draws from its first.
    const paras = p('    T') + p('Short');
    const off = linesOf(sp('', paras));
    const on = linesOf(sp(' anchorCtr="1"', paras));
    const lo = Math.min(off[0].caretX[4], left(off[1]));
    const hi = Math.max(off[0].caretX.at(-1)!, off[1].caretX.at(-1)!);
    expect(left(on[1]) - left(off[1])).toBeCloseTo(W / 2 - (lo + hi) / 2, 3);
  });

  test('leading spaces preserve the centered positions of bidirectional text and its carets', () => {
    for (const direction of ['0', '1']) {
      const props = `<a:pPr rtl="${direction}"/>`;
      for (const text of ['שלום', 'A שלום']) {
        const anchored = (value: string) => linesOf(sp(' anchorCtr="1"', p(value, props)))[0];
        const plain = anchored(text);
        const padded = anchored(`    ${text}`);
        expect(padded.caretX.slice(4)).toEqual([...plain.caretX]);
        expect(padded.bidi!.trailingX.slice(4)).toEqual([...plain.bidi!.trailingX]);
      }
    }
  });

  test('a full right-to-left line next to a short left-to-right line does not move', () => {
    const paras =
      p(
        'A justified right to left paragraph that wraps onto two lines here',
        '<a:pPr algn="just" rtl="1"/>'
      ) + p('Short');
    const off = linesOf(sp('', paras, W + 3000));
    expect(linesOf(sp(' anchorCtr="1"', paras, W + 3000)).map(left)).toEqual(off.map(left));
  });

  test('moves a bullet with its line', () => {
    const bullet = '<a:pPr marL="285750" indent="-285750"><a:buChar char="&#8226;"/></a:pPr>';
    const paras = p('Item', bullet) + p('A wider item here', bullet);
    const off = linesOf(sp('', paras));
    const on = linesOf(sp(' anchorCtr="1"', paras));
    const dx = left(on[0]) - left(off[0]);
    expect(dx).toBeGreaterThan(0);
    const marker = (l: (typeof on)[number]) => l.runs.find((r) => r.kind === 'bullet')!;
    expect(marker(on[0]).x[0]).toBeCloseTo(marker(off[0]).x[0] + dx, 3);
  });

  test('centers unwrapped text that is wider than its box', () => {
    const none = (attrs: string) =>
      sp(attrs, p('This line is much wider than the box'), 600_000).replace(
        'wrap="square"',
        'wrap="none"'
      );
    const [line] = linesOf(none(' anchorCtr="1"'));
    expect(width(line)).toBeGreaterThan(600_000);
    expect(left(line) + width(line) / 2).toBeCloseTo(300_000, 3);
  });

  test('keeps a word wider than its wrapped box at the inset', () => {
    const long = p('Short') + p('Unbreakablelongwordwiderthanthebox');
    // The word breaks inside, so its lines fill the box and the text moves little.
    const on = linesOf(sp(' anchorCtr="1"', long, 900_000));
    expect(on.length).toBeGreaterThan(2);
    for (const line of on) {
      expect(left(line)).toBeGreaterThanOrEqual(INS - 1e-6);
      expect(left(line) + width(line)).toBeLessThanOrEqual(900_000 - INS + 1e-6);
    }
  });

  test('moves the pending bullet of an empty item into its column', () => {
    const bullet = '<a:pPr marL="285750" indent="-285750"><a:buChar char="&#8226;"/></a:pPr>';
    const empty = `<a:p>${bullet}<a:endParaRPr lang="en-US" sz="1800"/></a:p>`;
    const paras = p('One') + p('Two') + p('Three') + empty;
    const cy = 2 * 45720 + 2 * 1.2 * 18 * 12_700 + 1000;
    const lines = linesOf(sp(' numCol="2" spcCol="0"', paras, W, cy));
    const last = lines.at(-1)!;
    expect(last.column).toBe(1);
    expect(last.pendingBullet!.x[0]).toBeGreaterThan((W - 2 * INS) / 2);
    expect(last.pendingBullet!.x[0]).toBeLessThan(left(last));
  });

  test('a distributed line that justification does not widen leaves its room', () => {
    // One ideograph has no gap to widen, so the line does not fill its column.
    const paras = p('Short') + p('\u6f22', '<a:pPr algn="dist"/>');
    const off = linesOf(sp('', paras));
    const on = linesOf(sp(' anchorCtr="1"', paras));
    expect(left(on[0])).toBeGreaterThan(left(off[0]));
  });

  test('does not move text in columns', () => {
    const cols = ' numCol="2" spcCol="0"';
    const paras = p('One') + p('Two') + p('Three') + p('Four');
    const off = linesOf(sp(cols, paras));
    expect(linesOf(sp(`${cols} anchorCtr="1"`, paras)).map(left)).toEqual(off.map(left));
  });

  test('centers vertical text along its lines, in the frame they lay out in', () => {
    const off = linesOf(sp(' vert="vert"', three));
    const on = linesOf(sp(' vert="vert" anchorCtr="1"', three));
    // The frame is turned: its width is the box height, and `tIns`, `bIns` are its insets.
    const half = (H - 2 * 45720 - Math.max(...off.map(width))) / 2;
    on.forEach((line, i) => expect(left(line)).toBeCloseTo(left(off[i]) + half, 3));
  });

  test('`just` and `dist` place text as bottom anchoring', () => {
    const one = p('One line');
    for (const [vert, paras] of [
      ['', three],
      ['', one],
      [' vert="vert"', three],
      [' vert="vert270"', one],
    ]) {
      const b = linesOf(sp(`${vert} anchor="b"`, paras)).map((l) => l.top);
      expect(linesOf(sp(`${vert} anchor="t"`, paras)).map((l) => l.top)).not.toEqual(b);
      for (const anchor of ['just', 'dist'])
        expect(linesOf(sp(`${vert} anchor="${anchor}"`, paras)).map((l) => l.top)).toEqual(b);
    }
  });

  test('table cells read `anchorCtr`, and `dist` as bottom anchoring', () => {
    const tc = (attrs: string): string =>
      `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${three}</a:txBody><a:tcPr${attrs}/></a:tc>`;
    const frame = (attrs: string): string =>
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
      `<p:xfrm><a:off x="0" y="0"/><a:ext cx="${W}" cy="${H}"/></p:xfrm>` +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
      `<a:tblGrid><a:gridCol w="${W}"/></a:tblGrid><a:tr h="${H}">${tc(attrs)}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    const cellLines = (attrs: string) => {
      const item = open(frame(attrs)).items.find((it) => it.kind === 'frame');
      if (!item || item.kind !== 'frame' || !item.table) throw new Error('no table');
      return item.table.cells[0].text;
    };
    const off = cellLines('').lines;
    const on = cellLines(' anchorCtr="1"').lines;
    const inner = W - 2 * INS;
    const half = (inner - Math.max(...off.map(width))) / 2;
    on.forEach((line, i) => expect(left(line)).toBeCloseTo(left(off[i]) + half, 3));
    const tops = (attrs: string): number[] => cellLines(attrs).lines.map((l) => l.top);
    expect(tops(' anchor="dist"')).toEqual(tops(' anchor="b"'));
    expect(tops(' anchor="just"')).toEqual(tops(' anchor="b"'));
    expect(tops(' anchor="b"')).not.toEqual(tops(''));
  });
});
