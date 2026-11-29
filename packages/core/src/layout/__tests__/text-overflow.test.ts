// Text that does not fit its frame: `a:bodyPr@vertOverflow` (ST_TextVertOverflowType,
// ECMA-376 Part 1, 20.1.10.84) and `@horzOverflow` (ST_TextHorzOverflowType, 20.1.10.69) of
// CT_TextBodyProperties (21.1.2.1.1), and `a:tcPr@horzOverflow` of CT_TableCellProperties
// (21.1.3.17). The cases are the shapes of the `text-overflow` fixture.

import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import { buildPptx, para, run, shape } from '../../../../../scripts/fixtures/builder.ts';
import { textOverflowDeck } from '../../../../../scripts/fixtures/text-overflow.ts';
import { readPptx, type PptxPackage } from '../../store/index.ts';
import { resolveSlide } from '../../cascade/index.ts';
import { paintSlide } from '../../output/index.ts';
import { editedOverflowPaint } from '../../editor/edited-overflow.ts';
import { hitItem, onGlyph } from '../../editor/surface-hit.ts';
import { commentHighlights, textAnchorPlace } from '../../editor/comment-highlights.ts';
import { pointAt, textFrameMatrix } from '../../editor/surface-geometry.ts';
import { apply } from '../index.ts';
import {
  createFixedMeasurer,
  layoutSlide,
  OVERFLOW_ELLIPSIS,
  paintedLines,
  textClip,
  type LayoutItem,
  type Line,
  type SlideLayout,
  type TextLayout,
} from '../index.ts';

const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());

const IN = 914_400;

function open(bytes: Uint8Array): PptxPackage {
  const r = readPptx(bytes);
  if (!r.ok) throw new Error('open failed');
  return r.pkg;
}

const deck = open(buildPptx(textOverflowDeck()));
const slideLayout = (pkg: PptxPackage, index: number): SlideLayout =>
  layoutSlide(resolveSlide(pkg, index)!, createFixedMeasurer());

function flat(items: readonly LayoutItem[]): LayoutItem[] {
  return items.flatMap((it) => (it.kind === 'group' ? flat(it.children) : [it]));
}

/** The text layout of the slide shape with the drawing id `id`. */
function textOf(layout: SlideLayout, id: number): TextLayout {
  const item = flat(layout.items).find(
    (it) => it.element.layer === 'slide' && it.element.drawingId === String(id)
  );
  if (item?.kind !== 'shape' || !item.text) throw new Error(`no text in shape ${id}`);
  return item.text;
}

const lineText = (line: Line): string => line.runs.map((r) => r.text).join('');

/** The text layout of one 1 in by `cy` in shape with `body` attributes and paragraphs `paras`. */
function oneShape(
  attrs: string,
  paras: string,
  cy = 0.8,
  measurer = createFixedMeasurer()
): TextLayout {
  const pkg = open(
    buildPptx({
      slides: [
        {
          layout: 'blank',
          shapes: shape({
            id: 2,
            x: 0,
            y: 0,
            cx: Math.round(3 * IN),
            cy: Math.round(cy * IN),
            text: paras,
            bodyPr: `<a:bodyPr wrap="square"${attrs}><a:noAutofit/></a:bodyPr>`,
          }),
        },
      ],
    })
  );
  return textOf(layoutSlide(resolveSlide(pkg, 0)!, measurer), 2);
}
const p20 = (t: string, rPr = ''): string => para(run(t, 'sz="2000"', rPr));
/** A run of `t` at 20 pt in the language `lang`. */
const langRun = (t: string, lang: string): string =>
  `<a:r><a:rPr lang="${lang}" sz="2000"/><a:t xml:space="preserve">${t}</a:t></a:r>`;
const inner = (t: TextLayout, tIns: number, bIns: number): [number, number] => [
  tIns * IN,
  t.box.height - bIns * IN,
];

describe('text overflow: parse', () => {
  test('each value reads from a:bodyPr; an unknown value reads as overflow', () => {
    const slide = resolveSlide(deck, 0)!;
    const bodies = slide.elements.map((e) => (e.kind === 'shape' ? e.text?.body : undefined));
    expect(bodies.slice(0, 3).map((b) => b?.vertOverflow)).toEqual([
      undefined,
      undefined,
      undefined,
    ]);
    expect(bodies.slice(3, 6).map((b) => b?.vertOverflow)).toEqual(['clip', 'clip', 'clip']);
    expect(bodies.slice(6, 9).map((b) => b?.vertOverflow)).toEqual([
      'ellipsis',
      'ellipsis',
      'ellipsis',
    ]);
    const odd = open(
      buildPptx({
        slides: [
          {
            layout: 'blank',
            shapes: shape({
              id: 2,
              x: 0,
              y: 0,
              cx: IN,
              cy: IN,
              text: para(run('x')),
              bodyPr: '<a:bodyPr vertOverflow="hide" horzOverflow="ellipsis"/>',
            }),
          },
        ],
      })
    );
    const body = resolveSlide(odd, 0)!.elements[0];
    expect(body.kind === 'shape' && body.text?.body.vertOverflow).toBeUndefined();
    expect(body.kind === 'shape' && body.text?.body.horzOverflow).toBeUndefined();
  });

  test('a placeholder takes the values of its layout placeholder; its own value wins', () => {
    const els = resolveSlide(deck, 3)!.elements.filter((e) => e.layer === 'slide');
    const body = (i: number) => (els[i].kind === 'shape' ? els[i].text?.body : undefined);
    expect(body(0)?.vertOverflow).toBe('ellipsis');
    expect(body(1)?.vertOverflow).toBe('clip');
    expect(body(1)?.anchor).toBe('ctr');
    // The slide sets `overflow`: the layout's `clip` does not apply.
    expect(body(2)?.vertOverflow).toBeUndefined();
    // The values come from the layout, not from the slide's own `a:bodyPr`.
    expect(body(0)?.vertOverflowInherited).toBe(true);
    expect(body(1)?.vertOverflowInherited).toBe(true);
    const own = resolveSlide(deck, 0)!.elements[3];
    expect(own.kind === 'shape' && own.text?.body.vertOverflowInherited).toBeUndefined();
  });

  test('a table cell reads a:tcPr@horzOverflow', () => {
    const frame = resolveSlide(deck, 3)!.elements.find((e) => e.kind === 'graphicFrame');
    if (frame?.kind !== 'graphicFrame' || !frame.table) throw new Error('no table');
    const clips = frame.table.cells.map((c) => c.text.body.horzOverflow);
    expect(clips).toEqual(['clip', undefined, undefined, undefined, 'clip', undefined]);
  });
});

describe('text overflow: layout', () => {
  const layout = slideLayout(deck, 0);

  test('overflow paints every line and clips nothing', () => {
    for (const id of [2, 3, 4]) {
      const t = textOf(layout, id);
      expect(t.overflow).toBeUndefined();
      expect(paintedLines(t)).toBe(t.lines);
      expect(textClip(t)).toBeUndefined();
    }
  });

  // Reference PDF of `text-overflow`, slide 1: with its own `clip` or `ellipsis`, each anchor
  // shows lines 1 to 3, whole, as a block anchored in the text area; nothing cuts a line.
  test('own clip shows the first lines that fit, as a block anchored in the text area', () => {
    const [CLt, CLctr, CLb] = [5, 6, 7].map((id) => textOf(layout, id));
    for (const t of [CLt, CLctr, CLb]) {
      expect(t.lines).toHaveLength(6);
      expect(t.overflow?.clipY).toBe(false);
      expect(textClip(t)).toBeUndefined();
      const painted = paintedLines(t);
      expect(painted.map((l) => l.paragraph)).toEqual([0, 1, 2]);
      const [top, bottom] = inner(t, 0.2, 0.3);
      expect(painted[0].top).toBeGreaterThanOrEqual(top - 1);
      expect(painted.at(-1)!.top + painted.at(-1)!.height).toBeLessThanOrEqual(bottom + 1);
      for (const l of painted) expect(lineText(l)).not.toContain(OVERFLOW_ELLIPSIS);
    }
    // The block anchors: top at the top inset, bottom at the bottom inset, middle between.
    const [top, bottom] = inner(CLt, 0.2, 0.3);
    expect(paintedLines(CLt)[0].top).toBeCloseTo(top, -1);
    const last = paintedLines(CLb).at(-1)!;
    expect(last.top + last.height).toBeCloseTo(bottom, -1);
    const mid = paintedLines(CLctr)[0].top;
    expect(mid).toBeGreaterThanOrEqual(paintedLines(CLt)[0].top);
    expect(mid).toBeLessThanOrEqual(paintedLines(CLb)[0].top);
  });

  test('the shown block is the first of the lines, at their places: an edit does not move them', () => {
    for (const id of [6, 7, 9, 10]) {
      const t = textOf(layout, id);
      const painted = paintedLines(t);
      painted.forEach((l, i) => expect(l.top).toBe(t.lines[i].top));
      // The hidden lines follow the block, below the text area.
      expect(t.lines[painted.length].top).toBeGreaterThanOrEqual(painted.at(-1)!.top);
    }
    // A press on the first line of a bottom-anchored box lands on that line in the cut view and
    // in the edited view alike.
    const it = flat(layout.items).find((x) => x.element.drawingId === '10')!;
    const t = textOf(layout, 10);
    const first = t.lines[0];
    const p = apply(textFrameMatrix(it as never)!, 0.5 * IN, first.top + first.height / 2);
    const editing = {
      kind: 'text',
      nodeId: it.element.nodeId,
      anchor: { paragraph: 0, offset: 0 },
      focus: { paragraph: 0, offset: 0 },
    } as const;
    expect(pointAt(it, p.x, p.y, { kind: 'none' })?.paragraph).toBe(0);
    expect(pointAt(it, p.x, p.y, editing)?.paragraph).toBe(0);
  });

  test('a first line taller than the text area shows alone, cut at the frame', () => {
    const t = oneShape(' vertOverflow="clip"', para(run('Tall', 'sz="7200"')) + p20('Next'), 0.4);
    expect(paintedLines(t).map((l) => l.paragraph)).toEqual([0]);
    expect(t.overflow?.clipY).toBe(true);
  });

  test('own ellipsis shows the same lines and marks the last one', () => {
    for (const id of [8, 9, 10]) {
      const t = textOf(layout, id);
      // The caret still reaches every line.
      expect(t.lines).toHaveLength(6);
      const painted = paintedLines(t);
      expect(painted.map((l) => l.paragraph)).toEqual([0, 1, 2]);
      expect(lineText(painted[2]).endsWith(`line 3 text${OVERFLOW_ELLIPSIS}`)).toBe(true);
      for (const l of painted.slice(0, -1)) expect(lineText(l)).not.toContain(OVERFLOW_ELLIPSIS);
      expect(textClip(t)).toBeUndefined();
    }
  });

  test('the ellipsis follows the last visible character in its run format', () => {
    const t = textOf(layout, 8);
    const last = paintedLines(t).at(-1)!;
    const mark = last.runs.at(-1)!;
    const before = last.runs.at(-2)!;
    expect(mark.text).toBe(OVERFLOW_ELLIPSIS);
    expect(mark.x[0]).toBe(before.x[before.x.length - 1]);
    expect(mark.sizePt).toBe(before.sizePt);
    expect(mark.face).toBe(before.face);
  });

  test('a wrapped line too full for the ellipsis loses characters from its end', () => {
    const h = slideLayout(deck, 1);
    const t = textOf(h, 8);
    const painted = paintedLines(t);
    const last = painted.at(-1)!;
    const all = t.lines.find((l) => l.start === last.start && l.paragraph === last.paragraph)!;
    const mark = last.runs.at(-1)!;
    expect(mark.text).toBe(OVERFLOW_ELLIPSIS);
    // The ellipsis ends inside the text area.
    expect(mark.x[1]).toBeLessThanOrEqual(t.box.width - 0.1 * IN + 1);
    const shownText = lineText(last).slice(0, -1);
    expect(lineText(all).startsWith(shownText.trimEnd())).toBe(true);
  });

  test('an unwrapped line keeps all its characters before the ellipsis', () => {
    const t = textOf(slideLayout(deck, 1), 7);
    const last = paintedLines(t).at(-1)!;
    const all = t.lines.find((l) => l.start === last.start && l.paragraph === last.paragraph)!;
    expect(lineText(last)).toBe(lineText(all).trimEnd() + OVERFLOW_ELLIPSIS);
  });

  test('horzOverflow clip cuts the left and right of the frame', () => {
    const h = slideLayout(deck, 4);
    for (const id of [2, 3, 4]) {
      const t = textOf(h, id);
      const clip = textClip(t)!;
      expect([clip.x, clip.width]).toEqual([0, t.box.width]);
      expect(clip.y).toBeLessThan(-t.box.height);
    }
    expect(textClip(textOf(slideLayout(deck, 1), 3))).toBeUndefined();
    // Both axes: the own vertical clip shows whole lines (2 of 5), cut at the sides.
    expect(paintedLines(textOf(h, 4)).map((l) => l.paragraph)).toEqual([0, 1]);
  });

  test('autofit shrinks first: fewer lines hide at 70 % than at 100 %', () => {
    const t = textOf(slideLayout(deck, 2), 8);
    const shrunk = paintedLines(t).length;
    const full = open(
      buildPptx({
        ...textOverflowDeck(),
        slides: [
          {
            layout: 'blank',
            shapes: shape({
              id: 8,
              x: 0,
              y: 0,
              cx: Math.round(3.4 * IN),
              cy: Math.round(1.4 * IN),
              text: Array.from({ length: 9 }, (_, i) =>
                para(run(`Shrunk ellipsis line ${i + 1} text`, 'sz="1800"'))
              ).join(''),
              bodyPr:
                '<a:bodyPr wrap="square" lIns="137160" tIns="182880" rIns="91440" bIns="274320" vertOverflow="ellipsis"><a:noAutofit/></a:bodyPr>',
            }),
          },
        ],
      })
    );
    const unshrunk = paintedLines(textOf(slideLayout(full, 0), 8)).length;
    expect(shrunk).toBeGreaterThan(unshrunk);
    expect(t.lines[0].runs[0].sizePt).toBeLessThan(18);
  });

  test('vertical text overflows across the shape: its lines stack in the turned frame', () => {
    const v = slideLayout(deck, 2);
    const clip = textOf(v, 4);
    expect(clip.rotation).toBe(90);
    // The turned frame is as tall as the shape is wide.
    expect(clip.box.height).toBeCloseTo(1.4 * IN, -1);
    // Reference PDF, slide 3: 5 of 8 lines show in each vertical shape, whole.
    expect(paintedLines(clip)).toHaveLength(5);
    const ellipsis = textOf(v, 5);
    expect(paintedLines(ellipsis)).toHaveLength(5);
    expect(lineText(paintedLines(ellipsis).at(-1)!)).toBe(
      `Vert ellipsis line 5 text${OVERFLOW_ELLIPSIS}`
    );
    // `vert270` with a middle anchor shows the first 5 lines too.
    const turned = textOf(v, 6);
    expect(turned.rotation).toBe(270);
    expect(paintedLines(turned).map((l) => l.paragraph)).toEqual([0, 1, 2, 3, 4]);
  });

  test('a turned shape keeps its overflow: the frame turns with the shape', () => {
    const v = slideLayout(deck, 2);
    expect(paintedLines(textOf(v, 2)).map((l) => l.paragraph)).toEqual([0, 1, 2]);
    expect(lineText(paintedLines(textOf(v, 3)).at(-1)!)).toBe(
      `Turned ellipsis line 3 text${OVERFLOW_ELLIPSIS}`
    );
  });

  // Reference PDF, slide 4: an inherited value keeps the anchor of all the lines and cuts the
  // text at the frame edge, with no ellipsis, for `clip` and `ellipsis` alike.
  test('a value inherited from a layout placeholder cuts at the frame and keeps the anchor', () => {
    const p = slideLayout(deck, 3);
    for (const id of [2, 3]) {
      const t = textOf(p, id);
      expect(t.overflow).toEqual({ clipX: false, clipY: true });
      expect(paintedLines(t).some((l) => lineText(l).includes(OVERFLOW_ELLIPSIS))).toBe(false);
      expect(textClip(t)).toMatchObject({ y: 0, height: t.box.height });
    }
    // The middle anchor stays: lines 1 and 8 lie wholly outside the frame and paint nothing.
    expect(paintedLines(textOf(p, 3)).map((l) => l.paragraph)).not.toContain(0);
    expect(textOf(p, 4).overflow).toBeUndefined();
  });

  test('a table cell with horzOverflow clip clips its text to the cell', () => {
    const p = slideLayout(deck, 3);
    const frame = p.items.find((it) => it.kind === 'frame');
    if (frame?.kind !== 'frame' || !frame.table) throw new Error('no table');
    const cells = frame.table.cells;
    const clip = textClip(cells[0].text)!;
    expect([clip.x, clip.width]).toEqual([0, cells[0].width]);
    expect(textClip(cells[1].text)).toBeUndefined();
    expect(textClip(cells[4].text)).toBeDefined();
  });
});

describe('text overflow: edge cases', () => {
  test('an empty line after the last line with text takes no ellipsis; that line does', () => {
    const t = oneShape(
      ' vertOverflow="ellipsis"',
      p20('Line one') +
        '<a:p><a:endParaRPr lang="en-US" sz="2000"/></a:p>' +
        p20('Line three') +
        p20('Line four')
    );
    const painted = paintedLines(t);
    expect(painted.map(lineText)).toEqual([`Line one${OVERFLOW_ELLIPSIS}`, '']);
  });

  test('a left-to-right line with a right-to-left run takes the ellipsis at its right end', () => {
    const mixed = para(
      run('Hello ', 'sz="2000"') +
        langRun('\u05e9\u05dc\u05d5\u05dd', 'he-IL') +
        run(' world', 'sz="2000"')
    );
    const t = oneShape(
      ' vertOverflow="ellipsis"',
      mixed + p20('Second row') + p20('Third row') + p20('Fourth row'),
      0.4
    );
    const first = paintedLines(t)[0];
    expect(first.bidi).toBeDefined();
    const mark = first.runs.find((r) => r.text === OVERFLOW_ELLIPSIS)!;
    let right = 0;
    for (const r of first.runs) if (r !== mark) right = Math.max(right, r.x[r.x.length - 1]);
    expect(mark.x[0]).toBeCloseTo(right, 6);
  });

  test('a right-to-left paragraph takes the ellipsis at its left end', () => {
    const he = (t: string): string => para(langRun(t, 'he-IL'), '<a:pPr rtl="1" algn="r"/>');
    const t = oneShape(
      ' vertOverflow="ellipsis"',
      he('\u05d0\u05d1\u05d2') + he('\u05d3\u05d4\u05d5') + he('\u05d6\u05d7\u05d8'),
      0.4
    );
    const first = paintedLines(t)[0];
    const mark = first.runs.find((r) => r.text === OVERFLOW_ELLIPSIS)!;
    for (const r of first.runs) if (r !== mark) expect(mark.x[1]).toBeLessThanOrEqual(r.x[0] + 1);
  });

  test('a cut keeps a character with its combining mark', () => {
    // A long word of "e" + U+0301 pairs, too wide for the ellipsis on its line.
    const word = 'e\u0301'.repeat(40);
    // A measurer that puts a cluster's advance on its first unit, as the interface says.
    const fixed = createFixedMeasurer();
    const measurer = {
      ...fixed,
      advances: (face: Parameters<typeof fixed.advances>[0], text: string) =>
        fixed.advances(face, text).map((a, i) => (text[i] === '\u0301' ? 0 : a)),
    };
    const t = oneShape(' vertOverflow="ellipsis"', p20(word) + p20(word), 0.4, measurer);
    const text = lineText(paintedLines(t)[0]);
    expect(text.endsWith(OVERFLOW_ELLIPSIS)).toBe(true);
    // The character before the ellipsis is a mark: no base letter lost its accent.
    expect(text.at(-2)).toBe('\u0301');
  });

  test('mirrored vertical text judges the fit from its own side of the frame', () => {
    const lines = Array.from({ length: 12 }, (_, i) => p20(`Mirror ${i}`)).join('');
    const t = oneShape(
      ' vert="mongolianVert" vertOverflow="ellipsis" lIns="0" rIns="457200"',
      lines,
      2
    );
    const box = t.box.height;
    expect(paintedLines(t).length).toBeLessThan(t.lines.length);
    // The frame turns, and the mirrored lines stack from its bottom: the shape's left inset (0)
    // is at the frame's bottom, and its right inset (0.5 in) at the frame's top.
    for (const l of paintedLines(t)) {
      expect(l.top).toBeGreaterThanOrEqual(0.5 * IN - 1);
      expect(l.top + l.height).toBeLessThanOrEqual(box + 1);
    }
  });

  test('warped text draws all its lines: the warp spans the whole shape', () => {
    const measurer = {
      ...createFixedMeasurer(),
      glyphOutline: () =>
        [
          { op: 'M', x: 0, y: 0 },
          { op: 'L', x: 0.5, y: 0 },
          { op: 'L', x: 0.5, y: 0.7 },
          { op: 'Z' },
        ] as never,
    };
    const lines = Array.from({ length: 6 }, (_, i) => p20(`Warp ${i}`)).join('');
    const t = oneShape(
      ' vertOverflow="ellipsis"><a:prstTxWarp prst="textWave1"><a:avLst/></a:prstTxWarp',
      lines,
      0.6,
      measurer
    );
    expect(t.warped).toBeDefined();
    expect(t.overflow).toBeUndefined();
  });
});

describe('text overflow: hit test, links, and comment markers', () => {
  const layout = slideLayout(deck, 0);
  const item = flat(layout.items).find((it) => it.element.drawingId === '8')!;
  if (item.kind !== 'shape' || !item.text) throw new Error('no text');
  const text = item.text;
  const hidden = text.lines.at(-1)!;
  const m = textFrameMatrix(item)!;
  const onLine = (l: Line) => {
    const run = l.runs.find((r) => r.kind === 'text')!;
    return apply(m, (run.x[0] + run.x[run.x.length - 1]) / 2, l.top + l.height / 2);
  };

  test('a press on a hidden line misses the shape, unless the shape is being edited', () => {
    expect(paintedLines(text)).not.toContain(hidden);
    expect(onGlyph(item, onLine(hidden))).toBe(false);
    expect(onGlyph(item, onLine(hidden), item.element.nodeId)).toBe(true);
    expect(onGlyph(item, onLine(text.lines[0]))).toBe(true);
  });

  test('a press on clipped text outside the frame misses the shape', () => {
    const clipped = flat(layout.items).find((it) => it.element.drawingId === '5')!;
    if (clipped.kind !== 'shape' || !clipped.text) throw new Error('no text');
    const cm = textFrameMatrix(clipped)!;
    const out = clipped.text.lines.find((l) => l.top > clipped.text!.box.height)!;
    const run = out.runs.find((r) => r.kind === 'text')!;
    const p = apply(cm, run.x[0] + 1000, out.top + out.height / 2);
    expect(onGlyph(clipped, p)).toBe(false);
  });

  const editingSel = {
    kind: 'text',
    nodeId: item.element.nodeId,
    anchor: { paragraph: 0, offset: 0 },
    focus: { paragraph: 0, offset: 0 },
  } as const;

  test('hitItem: a hidden line takes no press unless its shape is edited', () => {
    const p = onLine(hidden);
    const shapes = { kind: 'shapes', nodeIds: [item.element.nodeId] } as const;
    expect(hitItem(layout, p, 1, undefined, shapes)).not.toBe(item.element.nodeId);
    expect(hitItem(layout, p, 1, undefined, editingSel)).toBe(item.element.nodeId);
  });

  test('a press in the box below the last painted line lands on that line, not in hidden text', () => {
    const last = paintedLines(text).at(-1)!;
    const below = apply(m, 0.5 * IN, last.top + last.height + 0.05 * IN);
    const none = { kind: 'none' } as const;
    expect(pointAt(item, below.x, below.y, none)?.paragraph).toBe(last.paragraph);
    // While the shape is edited, the press reaches the next line.
    expect(pointAt(item, below.x, below.y, editingSel)?.paragraph).toBeGreaterThan(last.paragraph);
  });

  test('a press on the ellipsis lands after the last character that shows', () => {
    const t = textOf(slideLayout(deck, 1), 8);
    const it = flat(slideLayout(deck, 1).items).find((x) => x.element.drawingId === '8')!;
    const last = paintedLines(t).at(-1)!;
    const mark = last.runs.at(-1)!;
    const pm = textFrameMatrix(it as never)!;
    const p = apply(pm, (mark.x[0] + mark.x[1]) / 2, last.top + last.height / 2);
    const at = pointAt(it, p.x, p.y, { kind: 'none' })!;
    expect(at.offset).toBe(last.end);
    const full = t.lines.find((l) => l.paragraph === last.paragraph && l.start === last.start)!;
    expect(last.end).toBeLessThan(full.end);
  });

  test('a comment band on hidden text draws nothing, unless the shape is edited', () => {
    const thread = {
      id: 't1',
      anchor: {
        kind: 'text',
        nodeId: item.element.nodeId,
        start: { paragraph: 5, offset: 0 },
        end: { paragraph: 5, offset: 3 },
      },
    };
    const host = { threads: () => [thread], active: () => null, author: () => undefined };
    const bands = (sel: unknown) => {
      const out = commentHighlights(doc, layout, host as never, sel as never, 1);
      return [...out.light, ...out.dark].length;
    };
    expect(bands({ kind: 'none' })).toBe(0);
    expect(bands(editingSel)).toBe(1);
  });

  test('the ellipsis carries no link', () => {
    const linked = oneShape(
      ' vertOverflow="ellipsis"',
      [1, 2, 3, 4]
        .map((i) => para(run(`Row ${i}`, 'sz="2000"', '<a:hlinkClick r:id="rId9"/>')))
        .join(''),
      0.4
    );
    const mark = paintedLines(linked)[0].runs.find((r) => r.text === OVERFLOW_ELLIPSIS)!;
    expect(mark.props.hyperlink).toBeUndefined();
  });

  test('a comment marker on hidden text stands at the last line that paints', () => {
    const anchor = {
      kind: 'text',
      nodeId: item.element.nodeId,
      start: { paragraph: 5, offset: 0 },
      end: { paragraph: 5, offset: 3 },
    } as const;
    const place = textAnchorPlace(layout, anchor as never)!;
    const last = paintedLines(text).at(-1)!;
    expect(place.y).toBeCloseTo(apply(m, 0, last.top).y, 0);
  });

  test('a full right-to-left line keeps the ellipsis inside its column', () => {
    const word = '\u05d0\u05d1\u05d2\u05d3 ';
    const he = para(langRun(word.repeat(30), 'he-IL'), '<a:pPr rtl="1" algn="r"/>');
    const t = oneShape(' vertOverflow="ellipsis"', he, 0.4);
    const mark = paintedLines(t)[0].runs.find((r) => r.text === OVERFLOW_ELLIPSIS)!;
    expect(mark.x[0]).toBeGreaterThanOrEqual(91_440 - 1);
  });
});

describe('text overflow: paint and editing', () => {
  const svgOf = (layout: SlideLayout): SVGSVGElement =>
    paintSlide(doc, layout, { images: () => undefined, idPrefix: 't' });
  const texts = (root: Element): string[] =>
    [...root.querySelectorAll('text')].map((t) => t.textContent ?? '');

  test('the SVG paint leaves out hidden lines and cuts inherited clips with a clip path', () => {
    const layout = slideLayout(deck, 0);
    const root = svgOf(layout);
    expect(root.querySelectorAll('[data-pptx-text-clip]').length).toBe(0);
    const all = texts(root).join('|');
    expect(all).toContain(OVERFLOW_ELLIPSIS);
    for (const tag of ['CLt', 'CLctr', 'CLb', 'ELt', 'ELctr', 'ELb']) {
      expect(all).toContain(`${tag} line 1 text`);
      expect(all).not.toContain(`${tag} line 4 text`);
    }
    const placeholders = svgOf(slideLayout(deck, 3));
    const clips = placeholders.querySelectorAll('[data-pptx-text-clip]');
    // Two inherited placeholder clips and two table cells with `horzOverflow="clip"`.
    expect(clips.length).toBe(4);
    for (const c of clips) expect(c.getAttribute('clip-path')).toMatch(/^url\(#/);
  });

  test('the shape being edited paints all its lines; other shapes stay cut', () => {
    const layout = slideLayout(deck, 0);
    const paint = editedOverflowPaint();
    const shape8 = flat(layout.items).find((it) => it.element.drawingId === '8')!;
    const none = { kind: 'none' } as const;
    expect(paint(layout, none)).toBe(layout);
    const editing = {
      kind: 'text',
      nodeId: shape8.element.nodeId,
      anchor: { paragraph: 0, offset: 0 },
      focus: { paragraph: 0, offset: 0 },
    } as const;
    const out = paint(layout, editing);
    expect(out).not.toBe(layout);
    // The same layout and selection give the same object, so the painter keeps its nodes.
    expect(paint(layout, editing)).toBe(out);
    expect(textOf(out, 8).overflow).toBeUndefined();
    expect(textOf(out, 9).overflow).toBeDefined();
    expect(texts(svgOf(out)).join('|')).toContain('ELt line 6 text');
  });

  test('a diagram node being edited paints all its lines', () => {
    const layout = slideLayout(deck, 0);
    const shape8 = flat(layout.items).find((it) => it.element.drawingId === '8')!;
    if (shape8.kind !== 'shape') throw new Error('no shape');
    const node = { ...shape8, element: { ...shape8.element, diagramNode: 'n1' } };
    const other = { ...shape8, element: { ...shape8.element, diagramNode: 'n2' } };
    const frame = {
      kind: 'frame',
      element: { ...shape8.element, nodeId: 'F' },
      drawing: [node, other],
    };
    const diagram = { ...layout, items: [frame] } as unknown as SlideLayout;
    const at = { paragraph: 0, offset: 0 };
    const out = editedOverflowPaint()(diagram, {
      kind: 'text',
      nodeId: 'F',
      diagramNode: 'n1',
      anchor: at,
      focus: at,
    });
    const drawing = (out.items[0] as unknown as { drawing: { text: TextLayout }[] }).drawing;
    expect(drawing[0].text.overflow).toBeUndefined();
    expect(drawing[1].text.overflow).toBeDefined();
  });
});
