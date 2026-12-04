import { expect, test, type Browser, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { renderPage } from '../src/core/export/render';
import { THEME_PRESETS } from '../src/core/theme/schema';
import { visualShowcase } from '../tests/visualFixtures';

/** v0.6 Phase 2 in a real browser: Hero, Link Cards, Accordion, icons, KPI/callout extras, 2:1 layouts. */
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+e2e' };
const srcdoc = (page: Page) => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc');
const canvas = (page: Page) => page.frameLocator('iframe[title="Exported page preview"]');

async function axe(page: Page, root = 'document') {
  await page.addScriptTag({ content: AXE });
  return page.evaluate(async (sel) => {
    const w = window as unknown as { axe: { run: (c: Element | Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    const el = sel === 'document' ? document : (document.querySelector(sel) as Element);
    const r = await w.axe.run(el, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } });
    return r.violations.map((v) => `${v.id}: ${v.nodes.slice(0, 2).map((n) => n.html.slice(0, 140)).join(' | ')}`);
  }, root);
}

async function exportCheck(browser: Browser, html: string, width: number) {
  const context = await browser.newContext({ bypassCSP: true });
  const page = await context.newPage();
  await page.setViewportSize({ width, height: 900 });
  await page.setContent(html);
  const overflow = await page.evaluate(() => (document.documentElement.scrollWidth > document.documentElement.clientWidth ? `${document.documentElement.scrollWidth}` : null));
  const violations = await axe(page);
  await context.close();
  return { overflow, violations };
}

test('author a Hero, Link Cards and an Accordion in the editor; icons come from the picker', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Hero' }).first().click();
  await page.getByRole('button', { name: /^Hero: Welcome/ }).click();
  await page.getByLabel('Title', { exact: true }).fill('Finance Portal');
  await expect.poll(() => srcdoc(page)).toContain('Finance Portal</h1>');
  expect(await srcdoc(page)).toMatch(/sphs-btn sphs-btn--primary[\s\S]*sphs-btn sphs-btn--secondary/);
  // icon picker: search and choose
  const picker = page.getByRole('group', { name: 'Hero icon (optional)' });
  await picker.getByText(/Choose an icon/).click();
  await picker.getByLabel('Search icons').fill('wallet');
  await picker.getByRole('radio', { name: 'Wallet' }).check();
  await expect(picker).toContainText('Wallet');
  await expect.poll(() => srcdoc(page)).toContain('<span class="sphs-hero__icon"><svg class="sphs-icon"');

  await page.getByRole('button', { name: 'Add Link cards' }).first().click();
  await page.getByRole('button', { name: /^Link cards: Quick links/ }).click();
  await page.getByLabel('Card 1 target').fill('javascript:alert(1)');
  await expect(page.getByText('Use a root-relative path', { exact: false }).first()).toBeVisible();
  await page.getByLabel('Card 1 target').fill('https://learn.microsoft.com/');
  await expect.poll(() => srcdoc(page)).toContain('(external site)');

  await page.getByRole('button', { name: 'Add Accordion' }).first().click();
  // the accordion works with the keyboard and without script in the preview
  const summary = canvas(page).getByText('Who can see this page?');
  await summary.focus();
  await page.keyboard.press('Enter');
  await expect(canvas(page).getByText('Everyone with access to this SharePoint site.')).toBeVisible();
  await page.keyboard.press('Enter');
  await expect(canvas(page).getByText('Everyone with access to this SharePoint site.')).toBeHidden();
  await expect(page.getByText('Static Safe', { exact: false }).first()).toBeVisible();
});

test('axe: the Inspector with the Hero editor and icon picker open has no violations', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Hero' }).first().click();
  await page.getByRole('button', { name: /^Hero: Welcome/ }).click();
  await page.getByRole('group', { name: 'Hero icon (optional)' }).getByText(/Choose an icon/).click();
  const v = await axe(page, '.layout');
  expect(v).toEqual([]);
});

for (const preset of THEME_PRESETS) {
  test(`axe + 320 px: the Phase 2 showcase in the "${preset}" theme`, async ({ browser }) => {
    const html = renderPage(visualShowcase({ preset }), ctx);
    for (const width of [320, 768, 1280]) {
      const r = await exportCheck(browser, html, width);
      expect(r.overflow, `@${width}`).toBeNull();
      expect(r.violations, `@${width}`).toEqual([]);
    }
  });
}

test('Static Safe export of the showcase runs with JavaScript disabled: accordion and links still work', async ({ browser }) => {
  const context = await browser.newContext({ javaScriptEnabled: false });
  const page = await context.newPage();
  await page.setContent(renderPage(visualShowcase({ preset: 'fluent-light' }), ctx));
  await expect(page.getByText('Under Policies.')).toBeHidden();
  await page.getByText('Where is the employee handbook?').click();
  await expect(page.getByText('Under Policies.')).toBeVisible();
  await expect(page.getByRole('link', { name: /Policies/ }).first()).toHaveAttribute('href', '/sites/hr/SitePages/Policies.aspx');
  await expect(page.getByRole('heading', { level: 1 })).toHaveText('Contoso Employee Hub');
  await context.close();
});
