import { expect, test, type Page } from '@playwright/test';
import { selectionScript } from '../src/editor/previewSelection';

/** v0.7 Phase 1: click-to-select in the preview, undo coalescing and the unsaved-edits warning. */
const canvas = (page: Page) => page.frameLocator('iframe[title="Exported page preview"]');
const inspectorTitle = (page: Page) => page.getByTestId('inspector-panel').getByRole('heading', { level: 2 });

async function openDemo(page: Page) {
  await page.goto('/');
  await page.getByRole('button', { name: 'Use “Technical Preview Demo”' }).click();
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-hero"]')).toBeVisible({ timeout: 15_000 });
}

test('clicking blocks in the preview selects them; links do not navigate and summaries do not toggle', async ({ page }) => {
  await openDemo(page);
  const frameSandbox = await page.locator('iframe[title="Exported page preview"]').getAttribute('sandbox');
  expect(frameSandbox).toBe('allow-scripts');

  await canvas(page).locator('.sphs-hero__subtitle').click();
  await expect(inspectorTitle(page)).toContainText('Inspector: hero');
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-hero"]')).toHaveAttribute('data-sphs-selected', '1');

  // a CTA inside the hero is a link: selecting must not navigate the frame
  await canvas(page).locator('.sphs-hero__actions a').first().click();
  await expect(inspectorTitle(page)).toContainText('Inspector: hero');
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-hero"]')).toBeVisible();

  // a link card inside a section selects the link cards component (the innermost block), not the section
  await canvas(page).locator('.sphs-linkcard').first().click();
  await expect(inspectorTitle(page)).toContainText('Inspector: linkCards');
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-links"]')).toHaveAttribute('data-sphs-selected', '1');
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-more"]')).not.toHaveAttribute('data-sphs-selected', '1');

  // a summary selects the accordion without toggling it
  const details = canvas(page).locator('[data-sphs-editor-id="tp-faq"] details').first();
  const wasOpen = await details.evaluate((d) => (d as HTMLDetailsElement).open);
  await canvas(page).locator('[data-sphs-editor-id="tp-faq"] summary').first().click();
  await expect(inspectorTitle(page)).toContainText('Inspector: accordion');
  expect(await details.evaluate((d) => (d as HTMLDetailsElement).open)).toBe(wasOpen);

  // a section's own area selects the section
  await canvas(page).locator('[data-sphs-editor-id="tp-timeline-sec"]').click({ position: { x: 4, y: 4 } });
  await expect(inspectorTitle(page)).toContainText('Inspector: section');

  // selecting in the Outline outlines the block in the preview; another tab switches back to Page
  await page.getByTestId('outline-panel').getByRole('button', { name: /^info: Static Safe/ }).click();
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-callout"]')).toHaveAttribute('data-sphs-selected', '1');
  await page.getByRole('tab', { name: 'Theme' }).click();
  await canvas(page).locator('[data-sphs-editor-id="tp-hero"]').click({ position: { x: 4, y: 4 } });
  await expect(page.getByRole('tab', { name: 'Page' })).toHaveAttribute('aria-selected', 'true');
  await expect(inspectorTitle(page)).toContainText('Inspector: hero');
});

test('the export carries no editor attribute, style or script', async ({ page }) => {
  await openDemo(page);
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const { readFileSync } = await import('node:fs');
  const html = readFileSync((await download.path()) ?? '', 'utf8');
  for (const bad of ['data-sphs-editor', 'data-sphs-selected', 'sphs-select', '<script']) expect(html).not.toContain(bad);
});

test('the selection script leaves form controls alone and prevents only link navigation and summary toggles', async ({ page }) => {
  const nonce = '0123456789abcdef0123456789abcdef';
  await page.setContent(
    `<!doctype html><html><head>${selectionScript(nonce)}</head><body>` +
      '<div data-sphs-editor-id="b1"><a id="a" href="#moved">link</a><details><summary id="s">S</summary><p>x</p></details>' +
      '<input id="q" type="search"><label><input id="cb" type="checkbox"> check</label><select id="sel"><option>1</option><option>2</option></select>' +
      '<button id="btn" type="button" onclick="window.__clicked=(window.__clicked||0)+1">Next page</button></div></body></html>',
  );
  await page.evaluate(() => {
    const w = window as unknown as { __msgs: unknown[] };
    w.__msgs = [];
    window.addEventListener('message', (e) => w.__msgs.push(e.data));
  });
  await page.locator('#a').click();
  expect(await page.evaluate(() => location.hash)).toBe('');
  await page.locator('#s').click();
  expect(await page.locator('details').evaluate((d) => (d as HTMLDetailsElement).open)).toBe(false);
  await page.locator('#q').click();
  await page.keyboard.type('abc');
  await expect(page.locator('#q')).toHaveValue('abc');
  await page.locator('#cb').click();
  await expect(page.locator('#cb')).toBeChecked();
  await page.locator('#sel').selectOption('2');
  await expect(page.locator('#sel')).toHaveValue('2');
  await page.locator('#btn').click();
  expect(await page.evaluate(() => (window as unknown as { __clicked: number }).__clicked)).toBe(1);
  await expect.poll(() => page.evaluate(() => (window as unknown as { __msgs: unknown[] }).__msgs.length)).toBeGreaterThanOrEqual(5);
  const msgs = await page.evaluate(() => (window as unknown as { __msgs: { kind: string; nonce: string; id: string }[] }).__msgs);
  for (const m of msgs) expect(m).toEqual({ kind: 'sphs-select', nonce, id: 'b1' });
});

test('typing a sentence is one undo step, and leaving with unsaved edits asks first', async ({ page }) => {
  await openDemo(page);
  await canvas(page).locator('[data-sphs-editor-id="tp-callout"]').click();
  await expect(inspectorTitle(page)).toContainText('Inspector: callout');
  const body = page.getByTestId('inspector-panel').getByRole('textbox', { name: 'Text', exact: true });
  const before = await body.inputValue();
  await body.click();
  await body.press('Control+End');
  await body.pressSequentially(' Typed as one step.', { delay: 20 });
  await expect(canvas(page).locator('[data-sphs-editor-id="tp-callout"]')).toContainText('Typed as one step.');
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(body).toHaveValue(before);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(body).toHaveValue(`${before} Typed as one step.`);

  let dialogType = '';
  page.on('dialog', async (d) => {
    dialogType = d.type();
    await d.dismiss();
  });
  await page.close({ runBeforeUnload: true });
  await expect.poll(() => dialogType).toBe('beforeunload');
});
