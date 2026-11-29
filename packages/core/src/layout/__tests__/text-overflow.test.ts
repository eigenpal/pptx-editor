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

  test('clip cuts the text at the top and bottom of the frame, not at its sides', () => {
    for (const id of [5, 6, 7]) {
      const t = textOf(layout, id);
      expect(t.lines).toHaveLength(6);
      expect(t.overflow).toEqual({ clipX: false, clipY: true });
      const clip = textClip(t)!;
      expect([clip.y, clip.height]).toEqual([0, t.box.height]);
      expect(clip.x).toBeLessThan(-t.box.width);
      // A line wholly outside the frame does not paint.
      for (const l of paintedLines(t)) {
        expect(l.top).toBeLessThan(t.box.height);
        expect(l.top + l.height).toBeGreaterThan(0);
      }
    }
  });

  test('ellipsis paints the lines inside the text area, and marks the last one', () => {
    const shown = [8, 9, 10].map((id) => {
      const t = textOf(layout, id);
      const painted = paintedLines(t);
      // The caret still reaches every line.
      expect(t.lines).toHaveLength(6);
      expect(painted.length).toBeGreaterThan(0);
      expect(painted.length).toBeLessThan(6);
      const [top, bottom] = inner(t, 0.2, 0.3);
      for (const l of painted) {
        expect(l.top).toBeGreaterThanOrEqual(top - 1);
        expect(l.top + l.height).toBeLessThanOrEqual(bottom + 1);
      }
      const last = painted[painted.length - 1];
      expect(lineText(last).endsWith(OVERFLOW_ELLIPSIS)).toBe(true);
      for (const l of painted.slice(0, -1)) expect(lineText(l)).not.toContain(OVERFLOW_ELLIPSIS);
      // Nothing clips: the lines that show fit.
      expect(textClip(t)).toBeUndefined();
      return painted.map((l) => l.start + l.paragraph * 1000);
    });
    // The anchor keeps the lines in place: top shows the first lines, bottom the last ones.
    const paragraphs = [8, 9, 10].map((id) =>
      paintedLines(textOf(layout, id)).map((l) => l.paragraph)
    );
    expect(paragraphs[0][0]).toBe(0);
    expect(paragraphs[2][paragraphs[2].length - 1]).toBe(5);
    expect(paragraphs[1][0]).toBeGreaterThan(0);
    expect(shown[0]).not.toEqual(shown[2]);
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
    const h = slideLayout(deck, 1);
    for (const id of [2, 4, 5]) {
      const t = textOf(h, id);
      const clip = textClip(t)!;
      expect([clip.x, clip.width]).toEqual([0, t.box.width]);
      expect(clip.y).toBeLessThan(-t.box.height);
    }
    expect(textClip(textOf(h, 3))).toBeUndefined();
    const both = textClip(textOf(h, 6))!;
    expect(both).toEqual({
      x: 0,
      y: 0,
      width: textOf(h, 6).box.width,
      height: textOf(h, 6).box.height,
    });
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
    expect(textClip(clip)!.height).toBe(clip.box.height);
    // The turned frame is as tall as the shape is wide.
    expect(clip.box.height).toBeCloseTo(1.4 * IN, -1);
    const ellipsis = textOf(v, 5);
    expect(paintedLines(ellipsis).length).toBeLessThan(ellipsis.lines.length);
    expect(lineText(paintedLines(ellipsis).at(-1)!).endsWith(OVERFLOW_ELLIPSIS)).toBe(true);
    expect(textOf(v, 6).rotation).toBe(270);
  });

  test('a turned shape keeps its overflow: the frame turns with the shape', () => {
    const v = slideLayout(deck, 2);
    expect(textOf(v, 2).overflow?.clipY).toBe(true);
    expect(paintedLines(textOf(v, 3)).length).toBeLessThan(6);
  });

  test('a layout placeholder ellipsis and clip apply to the slide placeholder', () => {
    const p = slideLayout(deck, 3);
    expect(paintedLines(textOf(p, 2)).length).toBeLessThan(8);
    expect(textOf(p, 3).overflow?.clipY).toBe(true);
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

describe('text overflow: paint and editing', () => {
  const svgOf = (layout: SlideLayout): SVGSVGElement =>
    paintSlide(doc, layout, { images: () => undefined, idPrefix: 't' });
  const texts = (root: Element): string[] =>
    [...root.querySelectorAll('text')].map((t) => t.textContent ?? '');

  test('the SVG paint cuts clipped text to a viewport and leaves out hidden lines', () => {
    const layout = slideLayout(deck, 0);
    const root = svgOf(layout);
    const clips = root.querySelectorAll('[data-pptx-text-clip]');
    expect(clips.length).toBe(3);
    for (const c of clips) expect(c.getAttribute('overflow')).toBe('hidden');
    const all = texts(root).join('|');
    expect(all).toContain(OVERFLOW_ELLIPSIS);
    // Each hidden line of the top-anchored ellipsis shape is gone; its first line paints.
    const top = textOf(layout, 8);
    const hidden = top.lines.filter(
      (l) => !paintedLines(top).some((p) => p.start === l.start && p.paragraph === l.paragraph)
    );
    expect(hidden.length).toBeGreaterThan(0);
    for (const l of hidden) expect(all).not.toContain(lineText(l));
    expect(all).toContain('ELt line 1 text');
  });

  test('the shape being edited paints all its lines; other shapes stay cut', () => {
    const layout = slideLayout(deck, 0);
    const paint = editedOverflowPaint();
    const shape8 = flat(layout.items).find((it) => it.element.drawingId === '8')!;
    const none = { kind: 'none' } as const;
    expect(paint(layout, none, false)).toBe(layout);
    const editing = {
      kind: 'text',
      nodeId: shape8.element.nodeId,
      anchor: { paragraph: 0, offset: 0 },
      focus: { paragraph: 0, offset: 0 },
    } as const;
    const out = paint(layout, editing, false);
    expect(out).not.toBe(layout);
    // The same layout and selection give the same object, so the painter keeps its nodes.
    expect(paint(layout, editing, false)).toBe(out);
    expect(textOf(out, 8).overflow).toBeUndefined();
    expect(textOf(out, 9).overflow).toBeDefined();
    expect(texts(svgOf(out)).join('|')).toContain('ELt line 6 text');
    // Viewing mode edits nothing: the shape stays cut.
    expect(paint(layout, editing, true)).toBe(layout);
  });
});
