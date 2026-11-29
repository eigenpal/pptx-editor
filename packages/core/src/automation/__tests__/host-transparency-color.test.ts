// A transparency write through the automation host keeps the color element. A theme color
// (`a:schemeClr`, CT_SchemeColor, ECMA-376 Part 1, 20.1.2.3.29) and the other color elements
// keep their element, theme link, and color transforms (EG_ColorTransform); the write sets only
// `a:alpha` (20.1.2.3.1, CT_PositiveFixedPercentage). `a:alphaMod` (20.1.2.3.2) and
// `a:alphaOff` (20.1.2.3.3) go, so a read gives back the written value.

import { describe, expect, test } from 'bun:test';
import { buildPptx, cell, shape, table } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx, serializeXmlPart, xmlPartOf } from '../../store/index.ts';
import {
  createServerAutomationHost,
  type AutomationFillRead,
  type AutomationHandle,
  type AutomationHost,
  type AutomationOperation,
  type AutomationValue,
} from '../index.ts';

const IN = 914_400;
const box = { x: IN, y: IN, cx: IN, cy: IN };
const fill = (color: string) => `<a:solidFill>${color}</a:solidFill>`;
const THEMED =
  '<a:schemeClr val="accent2"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr>';
const STYLE =
  '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>' +
  '<a:fillRef idx="1"><a:schemeClr val="accent6"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>' +
  '<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>';

/** The other color elements of EG_ColorChoice, each with one color transform. */
const OTHERS = {
  sys: '<a:sysClr val="windowText" lastClr="000000"><a:tint val="50000"/></a:sysClr>',
  prst: '<a:prstClr val="red"><a:shade val="50000"/></a:prstClr>',
  scrgb: '<a:scrgbClr r="50000" g="20000" b="10000"><a:satMod val="90000"/></a:scrgbClr>',
  hsl: '<a:hslClr hue="3600000" sat="50000" lum="50000"><a:hueOff val="60000"/></a:hslClr>',
};

function deck(): Uint8Array {
  const tc = (tcPr: string) => cell('x', { tcPr });
  return buildPptx({
    slides: [
      {
        layout: 'blank',
        background: `<p:bg><p:bgPr>${fill('<a:schemeClr val="bg2"><a:lumMod val="90000"/><a:alphaMod val="50000"/></a:schemeClr>')}<a:effectLst/></p:bgPr></p:bg>`,
        shapes:
          shape({
            id: 2,
            name: 'Themed',
            ...box,
            fill: fill(THEMED),
            line: `<a:ln w="12700">${fill(THEMED)}</a:ln>`,
          }) +
          shape({
            id: 3,
            name: 'Mods',
            ...box,
            fill: fill(
              '<a:schemeClr val="accent1"><a:alphaMod val="50000"/><a:lumMod val="60000"/><a:alphaOff val="10000"/></a:schemeClr>'
            ),
          }) +
          shape({ id: 4, name: 'Styled', ...box, style: STYLE }) +
          Object.values(OTHERS)
            .map((color, i) => shape({ id: 10 + i, name: `O${i}`, ...box, fill: fill(color) }))
            .join('') +
          table({
            id: 20,
            ...box,
            columns: [IN],
            tblPr: '<a:tblPr/>',
            rows:
              '<a:tr h="370840">' +
              tc(`<a:lnL w="12700">${fill(THEMED)}</a:lnL>${fill(THEMED)}`) +
              '</a:tr>',
          }),
      },
    ],
  });
}

function open(bytes = deck()): AutomationHost {
  const opened = createServerAutomationHost(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.error));
  return opened.host;
}

function ok(host: AutomationHost, operations: AutomationOperation[]): AutomationValue[] {
  const response = host.execute({ operations });
  if (!response.ok) throw new Error(JSON.stringify(response.results));
  return response.results.map((r) => (r.status === 'ok' ? r.value : { kind: 'null' as const }));
}

const shapeOf = (host: AutomationHost, id: string): AutomationHandle => {
  const [, value] = ok(host, [
    { op: 'getSlide', key: { index: 0 } },
    { op: 'getShape', container: { result: 0 }, key: { id } },
  ]);
  if (value?.kind !== 'handle') throw new Error(JSON.stringify(value));
  return value.handle;
};

function saved(host: AutomationHost): { xml: string; bytes: Uint8Array } {
  const out = host.save();
  if (!out.ok) throw new Error(out.error.code);
  const read = readPptx(out.bytes);
  if (!read.ok) throw new Error('the saved presentation does not read back');
  return {
    xml: serializeXmlPart(xmlPartOf(read.pkg, '/ppt/slides/slide1.xml')!),
    bytes: out.bytes,
  };
}

const transparency = (host: AutomationHost, id: string, value: number) =>
  ok(host, [
    {
      op: 'setFill',
      shape: shapeOf(host, id),
      fill: { kind: 'transparency', transparency: value },
    },
  ]);
/** The fill of a `readFill` result. */
function fillOf(value: AutomationValue | undefined): AutomationFillRead {
  if (value?.kind !== 'fill') throw new Error(JSON.stringify(value));
  return value.fill;
}
const readFill = (host: AutomationHost, id: string) =>
  ok(host, [{ op: 'readFill', shape: shapeOf(host, id) }])[0];

describe('a transparency write keeps the color element', () => {
  test('a theme color keeps its transforms, reads back, and survives save and reopen', () => {
    const host = open();
    const before = readFill(host, '2');
    transparency(host, '2', 0.4);
    const { xml, bytes } = saved(host);
    expect(xml).toContain(
      '<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:lumOff val="25000"/><a:alpha val="60000"/></a:schemeClr></a:solidFill>'
    );
    expect(xml).not.toMatch(/<p:spPr>(?:(?!<\/p:spPr>).)*<a:srgbClr/);
    const again = open(bytes);
    for (const h of [host, again])
      expect(fillOf(readFill(h, '2'))).toEqual({ ...fillOf(before), transparency: 0.4 });
    // A second write changes the same `a:alpha`; 0 makes the color opaque again.
    transparency(again, '2', 0);
    expect(readFill(again, '2')).toMatchObject({ fill: { transparency: 0 } });
    expect(saved(again).xml).toContain(
      '<a:lumOff val="25000"/><a:alpha val="100000"/></a:schemeClr>'
    );
  });

  test('alphaMod and alphaOff give way to one alpha, so the read gives the written value', () => {
    const host = open();
    expect(readFill(host, '3')).toMatchObject({ fill: { transparency: 0.4 } });
    transparency(host, '3', 0.25);
    expect(readFill(host, '3')).toMatchObject({ fill: { transparency: 0.25 } });
    expect(saved(host).xml).toContain(
      '<a:schemeClr val="accent1"><a:lumMod val="60000"/><a:alpha val="75000"/></a:schemeClr>'
    );
    // An opaque write removes them and adds no alpha.
    const other = open();
    transparency(other, '3', 0);
    expect(saved(other).xml).toContain(
      '<a:schemeClr val="accent1"><a:lumMod val="60000"/></a:schemeClr>'
    );
  });

  test('a fill from the shape style is copied with its theme color', () => {
    const host = open();
    transparency(host, '4', 0.3);
    expect(saved(host).xml).toContain(
      '<a:solidFill><a:schemeClr val="accent6"><a:alpha val="70000"/></a:schemeClr></a:solidFill>'
    );
    expect(readFill(host, '4')).toMatchObject({ fill: { type: 'solid', transparency: 0.3 } });
  });

  test('system, preset, scRGB, and HSL colors keep their element and transform', () => {
    const host = open();
    Object.values(OTHERS).forEach((_, i) => transparency(host, String(10 + i), 0.5));
    const { xml } = saved(host);
    for (const color of Object.values(OTHERS)) {
      const close = color.lastIndexOf('</');
      expect(xml).toContain(`${color.slice(0, close)}<a:alpha val="50000"/>${color.slice(close)}`);
    }
    Object.values(OTHERS).forEach((_, i) =>
      expect(readFill(host, String(10 + i))).toMatchObject({ fill: { transparency: 0.5 } })
    );
  });

  test('a line transparency keeps the theme line color, and a weight write keeps it too', () => {
    const host = open();
    const box = shapeOf(host, '2');
    ok(host, [{ op: 'setLine', shape: box, line: { transparency: 0.2 } }]);
    ok(host, [{ op: 'setLine', shape: box, line: { weight: 2 } }]);
    const { xml } = saved(host);
    expect(xml).toContain(
      '<a:ln w="25400"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:lumOff val="25000"/><a:alpha val="80000"/></a:schemeClr></a:solidFill></a:ln>'
    );
    expect(ok(host, [{ op: 'readLine', shape: box }])[0]).toMatchObject({
      line: { transparency: 0.2, weight: 2 },
    });
  });

  test('a table cell fill and border transparency keep the theme color', () => {
    const host = open();
    const t = shapeOf(host, '20');
    const at = { row: 0, column: 0 };
    ok(host, [
      { op: 'setFill', shape: t, cell: at, fill: { kind: 'transparency', transparency: 0.5 } },
      { op: 'setTableCellBorder', shape: t, cell: at, side: 'left', line: { transparency: 0.75 } },
    ]);
    const { xml, bytes } = saved(host);
    const kept = (alpha: number) =>
      `<a:schemeClr val="accent2"><a:lumMod val="75000"/><a:lumOff val="25000"/><a:alpha val="${alpha}"/></a:schemeClr>`;
    expect(xml).toContain(`<a:solidFill>${kept(50000)}</a:solidFill></a:tcPr>`);
    expect(xml).toMatch(new RegExp(`<a:lnL [^>]*><a:solidFill>${kept(25000)}</a:solidFill>`));
    const again = open(bytes);
    const u = shapeOf(again, '20');
    expect(ok(again, [{ op: 'readFill', shape: u, cell: at }])[0]).toMatchObject({
      fill: { type: 'solid', transparency: 0.5 },
    });
    const [format] = ok(again, [{ op: 'readTableCellFormat', shape: u, cell: at }]);
    expect(format).toMatchObject({ format: { borders: { left: { transparency: 0.75 } } } });
  });

  test('a background transparency replaces alphaMod and keeps the theme color', () => {
    const host = open();
    const [slide] = ok(host, [{ op: 'getSlide', key: { index: 0 } }]);
    if (slide?.kind !== 'handle') throw new Error('no slide');
    ok(host, [
      {
        op: 'setBackground',
        owner: slide.handle,
        background: { kind: 'solid', transparency: 0.2 },
      },
    ]);
    expect(saved(host).xml).toContain(
      '<a:schemeClr val="bg2"><a:lumMod val="90000"/><a:alpha val="80000"/></a:schemeClr>'
    );
    const [read] = ok(host, [{ op: 'readBackground', owner: slide.handle }]);
    expect(read).toMatchObject({ background: { fill: { type: 'solid', transparency: 0.2 } } });
  });
});

describe('a transparency write on an inherited or unusual color', () => {
  const PH = '<p:nvPr><p:ph type="body" idx="10"/></p:nvPr>';
  const placeholder = (spPr: string): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="P"/><p:cNvSpPr/>${PH}</p:nvSpPr><p:spPr>${spPr}</p:spPr>` +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';
  const STYLED_TABLE = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
  const inherited = (): Uint8Array =>
    buildPptx({
      layouts: [
        {
          name: 'Themed Body',
          shapes: placeholder(
            '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
              fill(
                '<a:schemeClr val="accent4"><a:lumMod val="50000"/><a:alphaMod val="80000"/></a:schemeClr>'
              )
          ),
        },
      ],
      slides: [
        {
          layoutName: 'Themed Body',
          shapes:
            placeholder('') +
            table({
              id: 20,
              ...box,
              columns: [IN],
              tblPr: `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${STYLED_TABLE}</a:tableStyleId></a:tblPr>`,
              rows:
                '<a:tr h="370840">' +
                cell('x', {
                  tcPr: `<a:lnL w="12700">${fill('<a:schemeClr val="accent2"><a:alpha val="33333"/></a:schemeClr>')}</a:lnL>`,
                }) +
                '</a:tr>',
            }),
        },
      ],
    });

  test('a fill from a layout placeholder is copied with its theme color', () => {
    const host = open(inherited());
    transparency(host, '2', 0.3);
    const { xml, bytes } = saved(host);
    expect(xml).toContain(
      '<a:solidFill><a:schemeClr val="accent4"><a:lumMod val="50000"/><a:alpha val="70000"/></a:schemeClr></a:solidFill>'
    );
    expect(readFill(open(bytes), '2')).toMatchObject({
      fill: { type: 'solid', transparency: 0.3 },
    });
  });

  test('a cell fill from the table style takes the color it shows and reads back', () => {
    const host = open(inherited());
    const t = shapeOf(host, '20');
    const at = { row: 0, column: 0 };
    const [before] = ok(host, [{ op: 'readFill', shape: t, cell: at }]);
    expect(before).toMatchObject({ fill: { type: 'solid', transparency: 0 } });
    ok(host, [
      { op: 'setFill', shape: t, cell: at, fill: { kind: 'transparency', transparency: 0.5 } },
    ]);
    const [after] = ok(host, [{ op: 'readFill', shape: t, cell: at }]);
    expect(fillOf(after)).toEqual({ ...fillOf(before), transparency: 0.5 });
  });

  test('a border write without a transparency keeps the alpha as it is', () => {
    const host = open(inherited());
    const t = shapeOf(host, '20');
    const at = { row: 0, column: 0 };
    ok(host, [{ op: 'setTableCellBorder', shape: t, cell: at, side: 'left', line: { weight: 2 } }]);
    expect(saved(host).xml).toMatch(
      /<a:lnL w="25400"[^>]*><a:solidFill><a:schemeClr val="accent2"><a:alpha val="33333"\/><\/a:schemeClr><\/a:solidFill>/
    );
  });
});

test('a background write without a transparency keeps the alpha children as they are', () => {
  const host = open();
  const [slide] = ok(host, [{ op: 'getSlide', key: { index: 0 } }]);
  if (slide?.kind !== 'handle') throw new Error('no slide');
  ok(host, [{ op: 'setBackground', owner: slide.handle, background: { kind: 'solid' } }]);
  expect(saved(host).xml).toContain(
    '<a:schemeClr val="bg2"><a:lumMod val="90000"/><a:alphaMod val="50000"/></a:schemeClr>'
  );
});
