import { expect, test } from '@playwright/test';
import { buildPptx, para, run, shape, solid } from '../scripts/fixtures/builder.ts';

test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });

for (const kind of ['text', 'shapes'] as const) {
  test(`touch opens More and the font list without moving focus from ${kind}`, async ({ page }) => {
    await page.goto('/?deck=basic');
    await page.waitForSelector('.pptx-surface__slide');
    const deck = buildPptx({
      slides: [
        {
          layout: 'blank',
          shapes: shape({
            id: 2,
            x: 700000,
            y: 2400000,
            cx: 3800000,
            cy: 1100000,
            fill: solid('DEF3E8'),
            bodyPr: '<a:bodyPr anchor="ctr"/>',
            text: para(
              run('Sample text', 'sz="2400"', '<a:latin typeface="Carlito"/>'),
              '<a:pPr algn="ctr"/>'
            ),
          }),
        },
      ],
    });
    await page.evaluate(async (bytes) => {
      await window.__pptxEditor.load(new Uint8Array(bytes));
    }, Array.from(deck));
    const box = await page
      .locator('.pptx-surface__slide [data-kind="shape"]')
      .first()
      .boundingBox();
    const x = box!.x + (kind === 'text' ? box!.width / 2 : 5),
      y = box!.y + (kind === 'text' ? box!.height / 2 : 5);
    await page.touchscreen.tap(x, y);
    if (kind === 'text') await page.touchscreen.tap(x, y);
    const input = page.locator(kind === 'text' ? '.pptx-surface__input' : '.pptx-surface');
    await expect(input).toBeFocused();
    const selection = await page.evaluate(() => window.__pptxEditor.snapshot().selection);
    expect(selection.kind).toBe(kind);
    const more = page.getByRole('button', { name: 'More', exact: true });
    await more.tap();
    const font = page.locator('.pptx-toolbar__overflow [data-slot="font.family"]');
    await expect(font).toBeVisible();
    await expect(input).toBeFocused();
    await font.tap();
    const search = page.locator('.pptx-font-picker__search');
    await expect(search).toBeVisible();
    await expect(input).toBeFocused();
    expect(await page.evaluate(() => window.__pptxEditor.snapshot().selection)).toEqual(selection);

    // Simulate only the visual viewport shrinking. A layout resize would close the panel.
    await page.evaluate(() => {
      const view = window.visualViewport!;
      Object.defineProperty(view, 'height', { value: 480, configurable: true });
      view.dispatchEvent(new Event('resize'));
    });
    await expect
      .poll(() => search.evaluate((el) => el.closest('.pptx-menu')!.getBoundingClientRect().bottom))
      .toBeLessThanOrEqual(480);
    await page.locator('.pptx-font-picker__option:not(:disabled)').first().tap();
    await expect(input).toBeFocused();
    await expect(search).toHaveCount(0);
    if (!(await font.isVisible())) await more.tap();
    await font.tap();
    await search.tap();
    await expect(search).toBeFocused();
    await page.keyboard.press('Escape');
    await page.keyboard.press('Escape');
    await more.press('Enter');
    await expect(font).toBeFocused();
    await font.press('Enter');
    await expect(search).toBeFocused();
  });
}
