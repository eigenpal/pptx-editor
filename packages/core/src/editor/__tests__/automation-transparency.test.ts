// A transparency write through the live editor's automation host keeps the theme color
// (`a:schemeClr`, CT_SchemeColor, ECMA-376 Part 1, 20.1.2.3.29) and sets only its `a:alpha`
// (20.1.2.3.1, CT_PositiveFixedPercentage), as the format pane does. One batch is one undo step.

import { describe, expect, test } from 'bun:test';
import { buildPptx, shape } from '../../../../../scripts/fixtures/builder.ts';
import type { AutomationOperation } from '../../automation/index.ts';
import { serializeXmlPart, xmlPartOf } from '../../store/index.ts';
import {
  createBrowserAutomationHost,
  createPptxEditor,
  formatFillTransparency,
  type PptxEditorInstance,
} from '../index.ts';

const IN = 914_400;
const THEMED = '<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>';

async function open(): Promise<PptxEditorInstance> {
  const editor = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  const bytes = buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({
          id: 2,
          name: 'Box',
          x: IN,
          y: IN,
          cx: IN,
          cy: IN,
          fill: `<a:solidFill>${THEMED}</a:solidFill>`,
          line: `<a:ln w="12700"><a:solidFill>${THEMED}</a:solidFill></a:ln>`,
        }),
      },
    ],
  });
  expect((await editor.load(bytes)).ok).toBe(true);
  return editor;
}

const xml = (e: PptxEditorInstance) =>
  serializeXmlPart(xmlPartOf(e.session!.store.package, e.session!.info.slides[0]!.partName)!);

function run(e: PptxEditorInstance, ...writes: AutomationOperation[]): void {
  const response = createBrowserAutomationHost(e).execute({
    operations: [
      { op: 'getSlide', key: { index: 0 } },
      { op: 'getShape', container: { result: 0 }, key: { id: '2' } },
      ...writes,
    ],
  });
  if (!response.ok) throw new Error(JSON.stringify(response.results));
}

describe('a transparency write through the live editor host', () => {
  test('keeps the theme fill and line colors, shows in the format pane, and undoes once', async () => {
    const e = await open();
    const before = xml(e);
    run(
      e,
      { op: 'setFill', shape: { result: 1 }, fill: { kind: 'transparency', transparency: 0.4 } },
      { op: 'setLine', shape: { result: 1 }, line: { transparency: 0.1 } }
    );
    const after = xml(e);
    expect(after).toContain(
      '<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:alpha val="60000"/></a:schemeClr></a:solidFill>'
    );
    expect(after).toContain(
      '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:alpha val="90000"/></a:schemeClr></a:solidFill></a:ln>'
    );
    expect(after).not.toContain('srgbClr');
    const id = e.session!.layout(0)!.items.find((i) => i.element.name === 'Box')!.element.nodeId;
    e.setSelection({ kind: 'shapes', nodeIds: [id] });
    expect(formatFillTransparency(e)?.value).toBe(40);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect(xml(e)).toBe(before);
    expect(e.exec({ type: 'redo' }).ok).toBe(true);
    expect(xml(e)).toBe(after);
    e.destroy();
  });
});
