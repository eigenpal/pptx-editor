import { afterEach, describe, expect, test } from 'bun:test';
import { act, cleanup, fireEvent } from '@testing-library/react';
import { createElement } from 'react';
import { h, nextTick, type App } from 'vue';
import { createPptxEditor, type PptxEditorInstance } from '@pptx-editor.dev/core/editor';
import { buildPptx, shape } from '../../../scripts/fixtures/builder.ts';
import { FormatGeometry as ReactGeometry } from '../../react/src/FormatGeometry.tsx';
import { FormatGeometry as VueGeometry } from '../src/FormatGeometry.tsx';
import { mountVue, renderReact } from './toolbar-dom.ts';

// The Format panel's Rotation field on a shape with `a:spLocks noRot="1"` (ECMA-376 Part 1,
// 20.1.2.2.34 spLocks `CT_ShapeLocking`): the engine refuses the turn, and the field says why,
// in React and in Vue. Position and size still change.

const IN = 914_400;
let editor: PptxEditorInstance;
let mounted: { host: HTMLElement; app: App } | undefined;
afterEach(() => {
  cleanup();
  mounted?.app.unmount();
  mounted?.host.remove();
  mounted = undefined;
  editor?.destroy();
});

async function lockedDeck(): Promise<PptxEditorInstance> {
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  const xml = shape({ id: 2, name: 'Locked', x: IN, y: IN, cx: IN, cy: IN }).replace(
    '<p:cNvSpPr/>',
    '<p:cNvSpPr><a:spLocks noRot="1"/></p:cNvSpPr>'
  );
  expect((await e.load(buildPptx({ slides: [{ layout: 'blank', shapes: xml }] }))).ok).toBe(true);
  e.setSelection({ kind: 'shapes', nodeIds: [e.session!.layout(0)!.items[0]!.element.nodeId] });
  return e;
}

const flush = async (): Promise<void> => {
  await act(async () => {
    await nextTick();
    await nextTick();
  });
};

describe('the Format panel Rotation field with a noRot lock', () => {
  for (const adapter of ['react', 'vue'] as const)
    test(`${adapter}: a typed angle is refused with the reason; a move still runs`, async () => {
      editor = await lockedDeck();
      const host =
        adapter === 'react'
          ? renderReact(editor, createElement(ReactGeometry))
          : (mounted = await mountVue(editor, () => h(VueGeometry))).host;
      const field = (p: string): HTMLInputElement =>
        host.querySelector<HTMLInputElement>(`[data-format-property="geometry.${p}"]`)!;
      const geometry = () => editor.snapshot().geometry!;
      act(() => void fireEvent.input(field('rotation'), { target: { value: '45' } }));
      act(() => void fireEvent.keyDown(field('rotation'), { key: 'Enter' }));
      await flush();
      expect(geometry().rot).toBe(0);
      expect(host.querySelector('[role="alert"]')?.textContent).toBe(
        'A selected shape is locked against rotation'
      );
      act(() => void fireEvent.input(field('x'), { target: { value: '2' } }));
      act(() => void fireEvent.keyDown(field('x'), { key: 'Enter' }));
      await flush();
      expect(geometry().x).toBe(2 * IN);
      expect(geometry().rot).toBe(0);
    });
});
