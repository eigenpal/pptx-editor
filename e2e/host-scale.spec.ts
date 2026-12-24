import { expect, test } from '@playwright/test';

test('host scale keeps menus anchored and slide hit testing uses the fitted zoom', async ({
  page,
}) => {
  await page.goto('/?deck=basic');
  const title = page
    .locator('.pptx-surface__slide [data-kind="shape"]', { hasText: 'PPTX Editor' })
    .first();
  await title.waitFor();
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
  const file = page.getByRole('menuitem', { name: 'File', exact: true });
  const bar = page.locator('.pptx-toolbar').first();
  const button = bar.locator('.pptx-toolbar__button').first();
  const menu = page.locator('.pptx-menu').first();
  const setScale = (scale: number) =>
    page.evaluate((value) => {
      const style = document.documentElement.style;
      style.setProperty('--doc-ui-scale', '1.25');
      if (value === 1.25) style.removeProperty('--pptx-ui-scale');
      else style.setProperty('--pptx-ui-scale', String(value));
    }, scale);
  const original = await button.boundingBox();
  await file.click();
  // A pointer over the bar opens the next menu when the layout shifts.
  await page.mouse.move(0, 0);
  const font = await menu.evaluate((el) => parseFloat(getComputedStyle(el).fontSize));
  for (const scale of [1.25, 1.5, 2, 1]) {
    await setScale(scale);
    await expect(button).toHaveCSS('width', original!.width * scale + 'px');
    // Ask the browser to resolve the same fractional pixel size on an independent element.
    const expected = await page.evaluate((size) => {
      const sample = document.createElement('span');
      sample.style.fontSize = size + 'px';
      document.body.append(sample);
      const result = getComputedStyle(sample).fontSize;
      sample.remove();
      return result;
    }, font * scale);
    await expect(menu).toHaveCSS('font-size', expected);
    await expect
      .poll(async () => {
        const anchor = await file.boundingBox();
        const panel = await menu.boundingBox();
        return Math.abs(panel!.x - anchor!.x);
      })
      .toBeLessThan(1);
    await expect
      .poll(() => menu.evaluate((el) => el.getBoundingClientRect().bottom))
      .toBeLessThanOrEqual(900);
  }
  await setScale(1.5);
  await page.getByRole('menuitem', { name: 'Page setup…' }).click();
  const dialog = page.getByRole('dialog', { name: 'Page setup' });
  await expect(dialog).toBeVisible();
  await expect(dialog).toHaveCSS('font-size', '19.5px');
  await page.keyboard.press('Escape');
  await expect(dialog).toBeHidden();

  for (const scale of [1.25, 1.5, 2, 1]) {
    await setScale(scale);
    await expect(button).toHaveCSS('width', original!.width * scale + 'px');
    const zoom = await page.evaluate(() => {
      const editor = window.__pptxEditor;
      editor.setFitScale(1);
      editor.setZoom('fit');
      const fit = editor.snapshot().zoom;
      editor.setFitScale(1.25);
      return { fit, displayed: editor.snapshot().zoom };
    });
    expect(zoom.displayed).toBeCloseTo(zoom.fit * 1.25);
    const text = await title.locator('text').first().boundingBox();
    await page.mouse.click(text!.x + text!.width / 2, text!.y + text!.height / 2);
    const selection = await page.evaluate(() => window.__pptxEditor.snapshot().selection);
    expect(selection).toMatchObject({
      kind: 'text',
      nodeId: await title.getAttribute('data-node-id'),
    });
    await expect
      .poll(() => bar.evaluate((el) => el.scrollWidth - el.clientWidth))
      .toBeLessThanOrEqual(1);
    await page.evaluate(() => window.__pptxEditor.setSelection({ kind: 'none' }));
  }
});
