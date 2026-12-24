import { expect, test } from '@playwright/test';

test('host direction leaves painted text at the same slide coordinates', async ({ page }) => {
  await page.goto('/?deck=basic');
  const positions = async (selector: string) => {
    const root = page.locator(selector).first();
    await root.locator('text').first().waitFor();
    return root.evaluate((svg) => {
      // Compare SVG units. Moving the rail changes the client origin and its rounding.
      return [...svg.querySelectorAll('text')].map((text) => {
        const rect = text.getBBox();
        return [rect.x, rect.y, rect.width];
      });
    });
  };
  await page.waitForSelector('.pptx-surface__slide text');
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
  const slide = '.pptx-surface__slide';
  const thumb = '.pptx-rail__thumb svg';
  const before = await positions(slide);
  const thumbnail = await positions(thumb);
  await page.evaluate(() => {
    document.documentElement.dir = 'rtl';
  });
  await expect.poll(() => positions(slide)).toEqual(before);
  await expect.poll(() => positions(thumb)).toEqual(thumbnail);
  await expect(page.locator('.pptx-surface__overlay')).toHaveCSS('direction', 'ltr');
});
