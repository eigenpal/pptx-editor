// The shape fill of a picture through the automation host. A picture (ECMA-376 Part 1, 19.3.1.37
// pic, CT_Picture) has an image, `p:blipFill` (19.3.1.4, CT_BlipFillProperties), and shape
// properties, `p:spPr` (19.3.1.44, CT_ShapeProperties), whose fill draws under the image.
// `readFill` and `setFill` both work on the `p:spPr` fill; the image stays as it is.

import { describe, expect, test } from 'bun:test';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import { pictureShapeFillDeck } from '../../../../../scripts/fixtures/picture-shape-fill.ts';
import { attr, child, elements, readPptx, xmlPartOf, type Element } from '../../store/index.ts';
import {
  createServerAutomationHost,
  type AutomationFillWrite,
  type AutomationHost,
  type AutomationOperation,
  type AutomationValue,
} from '../index.ts';

/** A 1 by 1 PNG. */
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

function open(bytes: Uint8Array = buildPptx(pictureShapeFillDeck())): AutomationHost {
  const opened = createServerAutomationHost(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.error));
  return opened.host;
}

function exec(host: AutomationHost, operations: AutomationOperation[]) {
  return host.execute({ operations });
}

function ok(host: AutomationHost, operations: AutomationOperation[]): AutomationValue[] {
  const response = exec(host, operations);
  if (!response.ok) throw new Error(JSON.stringify(response.results));
  return response.results.map((r) => (r.status === 'ok' ? r.value : { kind: 'null' as const }));
}

/** The operations that find shape `id` of slide `slide`: the shape is result 1. */
const at = (slide: number, id: string): AutomationOperation[] => [
  { op: 'getSlide', key: { index: slide } },
  { op: 'getShape', container: { result: 0 }, key: { id } },
];

const readFill = (host: AutomationHost, slide: number, id: string): AutomationValue =>
  ok(host, [...at(slide, id), { op: 'readFill', shape: { result: 1 } }])[2]!;

const setFill = (host: AutomationHost, slide: number, id: string, fill: AutomationFillWrite) =>
  ok(host, [...at(slide, id), { op: 'setFill', shape: { result: 1 }, fill }]);

function reopen(host: AutomationHost): { host: AutomationHost; bytes: Uint8Array } {
  const saved = host.save();
  if (!saved.ok) throw new Error(saved.error.code);
  return { host: open(saved.bytes), bytes: saved.bytes };
}

/** The `p:pic` with `cNvPr/@id` `id` on slide `n` (1-based) of saved bytes. */
function savedPicture(bytes: Uint8Array, n: number, id: string): Element {
  const read = readPptx(bytes);
  if (!read.ok) throw new Error('the saved presentation does not read back');
  const xml = xmlPartOf(read.pkg, `/ppt/slides/slide${n}.xml`);
  if (!xml) throw new Error('no slide part');
  const tree = child(child(xml.root, 'p:cSld'), 'p:spTree');
  const pic = elements(tree).find(
    (e) => e.local === 'pic' && attr(child(child(e, 'p:nvPicPr'), 'p:cNvPr'), 'id') === id
  );
  if (!pic) throw new Error(`no picture ${id}`);
  return pic;
}

const fillNames = (pic: Element): string[] =>
  elements(child(pic, 'p:spPr'))
    .map((c) => c.local)
    .filter((l) => l.endsWith('Fill'));

describe('the shape fill of a picture', () => {
  test('reads the p:spPr fill, not the image', () => {
    const host = open();
    expect(readFill(host, 0, '2')).toEqual({
      kind: 'fill',
      fill: { type: 'solid', foregroundColor: '#4472C4', transparency: 0 },
    });
    expect(readFill(host, 0, '3')).toMatchObject({ fill: { type: 'gradient' } });
    expect(readFill(host, 0, '4')).toMatchObject({
      fill: { type: 'solid', foregroundColor: '#7030A0', transparency: 0.5 },
    });
    // No fill element, and `a:noFill`.
    expect(readFill(host, 0, '6')).toMatchObject({ fill: { type: 'noFill' } });
    expect(readFill(host, 0, '7')).toMatchObject({ fill: { type: 'noFill' } });
    // Inherited from the layout's picture placeholder (19.3.1.36 ph), and an own override.
    expect(readFill(host, 1, '2')).toMatchObject({
      fill: { type: 'solid', foregroundColor: '#4472C4' },
    });
    expect(readFill(host, 1, '4')).toMatchObject({
      fill: { type: 'solid', foregroundColor: '#FFC000' },
    });
    expect(readFill(host, 1, '7')).toMatchObject({ fill: { type: 'noFill' } });
    // A pattern fill, and `a:grpFill` in a group.
    expect(readFill(host, 2, '7')).toMatchObject({
      fill: { type: 'pattern', foregroundColor: '#1F4E79' },
    });
    const [, , , inGroup] = ok(host, [
      ...at(2, '5'),
      { op: 'getShape', container: { result: 1 }, key: { id: '6' } },
      { op: 'readFill', shape: { result: 2 } },
    ]);
    expect(inGroup).toMatchObject({ fill: { type: 'group' } });
  });

  test('a solid color and a transparency read back, and the image stays', () => {
    const host = open();
    setFill(host, 0, '2', { kind: 'solid', color: '#C00000' });
    setFill(host, 0, '2', { kind: 'transparency', transparency: 0.25 });
    // A picture with no fill takes a solid fill.
    setFill(host, 0, '6', { kind: 'solid', color: '#00B050', transparency: 0.5 });
    expect(readFill(host, 0, '2')).toEqual({
      kind: 'fill',
      fill: { type: 'solid', foregroundColor: '#C00000', transparency: 0.25 },
    });
    const { host: again, bytes } = reopen(host);
    expect(readFill(again, 0, '2')).toEqual({
      kind: 'fill',
      fill: { type: 'solid', foregroundColor: '#C00000', transparency: 0.25 },
    });
    expect(readFill(again, 0, '6')).toMatchObject({
      fill: { type: 'solid', foregroundColor: '#00B050', transparency: 0.5 },
    });
    for (const id of ['2', '6']) {
      const pic = savedPicture(bytes, 1, id);
      expect(fillNames(pic)).toEqual(['solidFill']);
      expect(child(child(pic, 'p:blipFill'), 'a:blip')).toBeDefined();
    }
  });

  test('a transparency keeps an inherited color, and clear turns an inherited fill off', () => {
    const host = open();
    setFill(host, 1, '2', { kind: 'transparency', transparency: 0.5 });
    setFill(host, 1, '3', { kind: 'clear' });
    const { host: again, bytes } = reopen(host);
    expect(readFill(again, 1, '2')).toMatchObject({
      fill: { type: 'solid', foregroundColor: '#4472C4', transparency: 0.5 },
    });
    expect(readFill(again, 1, '3')).toMatchObject({ fill: { type: 'noFill' } });
    // `a:noFill` in the picture's own `p:spPr` wins over the placeholder's fill.
    expect(fillNames(savedPicture(bytes, 2, '3'))).toEqual(['noFill']);
    // The layout keeps its fill for the other pictures on it.
    expect(readFill(again, 1, '5')).toMatchObject({ fill: { type: 'gradient' } });
  });

  test('a transparency on a picture with no solid fill refuses', () => {
    const host = open();
    // No fill, `a:noFill`, then a gradient and a pattern, which also read a color.
    for (const [slide, id] of [
      [0, '6'],
      [0, '7'],
      [0, '3'],
      [2, '7'],
    ] as const) {
      const response = exec(host, [
        ...at(slide, id),
        { op: 'setFill', shape: { result: 1 }, fill: { kind: 'transparency', transparency: 0.5 } },
      ]);
      expect(response.results[2]).toMatchObject({
        status: 'error',
        error: { code: 'unsupported-content' },
      });
    }
  });

  test('a picture with no own fill reads the fill of its shape style, and writes over it', () => {
    // A picture with `p:style` and no fill in `p:spPr`: the fill comes from `a:fillRef`
    // (19.3.1.46 style), the theme's first fill style in accent 2.
    const style =
      '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>' +
      '<a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef>' +
      '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>' +
      '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>';
    const deck = pictureShapeFillDeck();
    const first = deck.slides[0]!;
    const styled = first.shapes.replace(
      /(<p:cNvPr id="6" [\s\S]*?<\/p:spPr>)(<\/p:pic>)/,
      `$1${style}$2`
    );
    expect(styled).not.toBe(first.shapes);
    const host = open(buildPptx({ ...deck, slides: [{ ...first, shapes: styled }] }));
    const read = readFill(host, 0, '6');
    expect(read).toMatchObject({ fill: { type: 'solid', transparency: 0 } });
    expect(read.kind === 'fill' && read.fill.foregroundColor).toMatch(/^#[0-9A-F]{6}$/);
    setFill(host, 0, '6', { kind: 'transparency', transparency: 0.4 });
    setFill(host, 0, '2', { kind: 'clear' });
    const { host: again, bytes } = reopen(host);
    expect(readFill(again, 0, '6')).toMatchObject({
      fill: {
        type: 'solid',
        foregroundColor: read.kind === 'fill' ? read.fill.foregroundColor : '',
        transparency: 0.4,
      },
    });
    expect(fillNames(savedPicture(bytes, 1, '6'))).toEqual(['solidFill']);
    // `a:noFill` wins over the style's fill.
    setFill(again, 0, '6', { kind: 'clear' });
    expect(readFill(again, 0, '6')).toMatchObject({ fill: { type: 'noFill' } });
  });

  test('an image fill goes in p:spPr and keeps the picture image', () => {
    const host = open();
    setFill(host, 0, '2', { kind: 'image', base64: PNG });
    expect(readFill(host, 0, '2')).toMatchObject({ fill: { type: 'pictureAndTexture' } });
    const { host: again, bytes } = reopen(host);
    expect(readFill(again, 0, '2')).toMatchObject({ fill: { type: 'pictureAndTexture' } });
    const pic = savedPicture(bytes, 1, '2');
    expect(fillNames(pic)).toEqual(['blipFill']);
    const image = child(child(pic, 'p:blipFill'), 'a:blip');
    expect(attr(image, 'r:embed')).toBe('rIdImg');
  });
});
