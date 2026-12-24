import { expect, test } from '@playwright/test';
import { PNG } from 'pngjs';
import { buildPptx, shape, solid } from '../scripts/fixtures/builder.ts';

test('the overlay paints both sides of a selection near the right slide edge', async ({ page }) => {
  await page.goto('/?deck=basic');
  await page.waitForSelector('.pptx-surface__slide');
  const deck = buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({
          id: 2,
          x: 7600000,
          y: 2400000,
          cx: 3800000,
          cy: 1100000,
          fill: solid('DEF3E8'),
        }),
      },
    ],
  });
  await page.evaluate(async (bytes) => {
    const editor = window.__pptxEditor;
    await editor.load(new Uint8Array(bytes));
    const item = editor.session!.layout(0)!.items[0]!;
    editor.setSelection({ kind: 'shapes', nodeIds: [item.element.nodeId] });
  }, Array.from(deck));
  // Layout boxes alone survive clipping. Sample the actual handle fill at each center.
  await page.addStyleTag({ content: '.pptx-surface__overlay [data-handle] { fill: #ff00aa; }' });
  for (const direction of ['w', 'e', 'ne', 'se']) {
    const handle = page.locator(`.pptx-surface__overlay [data-handle="${direction}"]`);
    const image = PNG.sync.read(await handle.screenshot({ scale: 'css' }));
    const center = 4 * (Math.floor(image.height / 2) * image.width + Math.floor(image.width / 2));
    expect([...image.data.subarray(center, center + 3)]).toEqual([255, 0, 170]);
  }
});
