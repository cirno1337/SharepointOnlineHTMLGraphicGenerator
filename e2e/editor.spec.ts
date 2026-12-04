import { expect, test, type Browser, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { renderPage } from '../src/core/export/render';
import { TEMPLATE_CATALOG, buildTemplateProject } from '../src/core/templates/catalog';

/** v0.6 Phase 4: editor layout (tabs, Canvas Focus), section presets, templates, accessibility, overflow and performance. */
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const WIDTHS = [320, 768, 1024, 1440];
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+e2e' };
const srcdoc = (page: Page) => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc');

async function axe(page: Page, selector?: string): Promise<string[]> {
  if (!(await page.evaluate(() => 'axe' in window))) await page.addScriptTag({ content: AXE });
  return page.evaluate(async (sel) => {
    const w = window as unknown as { axe: { run: (c: Element | Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    const root = sel ? (document.querySelector(sel) as Element) : document;
    const r = await w.axe.run(root, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } });
    return r.violations.map((v) => `${v.id}: ${v.nodes[0]?.html.slice(0, 140) ?? ''}`);
  }, selector);
}
const overflow = (page: Page) => page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);

test('side tabs follow the ARIA tabs pattern and keep panel state', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Hide start guide' }).click();
  const tabs = page.getByRole('tablist', { name: 'Editor panels' });
  await expect(tabs.getByRole('tab')).toHaveText(['Page', 'Theme', 'Images', 'Data', 'All']);
  await expect(page.getByRole('tab', { name: 'Page' })).toHaveAttribute('aria-selected', 'true');
  await expect(page.getByTestId('outline-panel')).toBeVisible();
  await expect(page.getByTestId('theme-panel')).toBeHidden();
  await page.getByRole('tab', { name: 'Page' }).focus();
  await page.keyboard.press('ArrowRight');
  await expect(page.getByRole('tab', { name: 'Theme' })).toBeFocused();
  await expect(page.getByTestId('theme-panel')).toBeVisible();
  await expect(page.getByTestId('outline-panel')).toBeHidden();
  await page.keyboard.press('End');
  await expect(page.getByRole('tab', { name: 'All' })).toHaveAttribute('aria-selected', 'true');
  await expect(page.getByTestId('outline-panel')).toBeVisible();
  await expect(page.getByTestId('theme-panel')).toBeVisible();
  await expect(page.getByTestId('data-panel')).toBeVisible();
  await page.keyboard.press('Home');
  await expect(page.getByRole('tab', { name: 'Page' })).toBeFocused();
  // only the active tab is in the tab order; Tab moves into the panel
  await page.keyboard.press('Tab');
  await expect(page.locator(':focus')).not.toHaveAttribute('role', 'tab');
  // state is kept across tabs (panels stay mounted)
  await page.getByRole('tab', { name: 'Theme' }).click();
  await page.getByTestId('theme-panel').getByRole('radio', { name: /Slate/ }).check();
  await page.getByRole('tab', { name: 'Data' }).click();
  await page.getByRole('tab', { name: 'Theme' }).click();
  await expect(page.getByTestId('theme-panel').getByRole('radio', { name: /Slate/ })).toBeChecked();
  // the Start screen's "Connect SharePoint List" opens the Data tab and focuses the URL field
  await page.getByRole('button', { name: 'Start / Templates' }).click();
  await page.getByRole('button', { name: 'Connect SharePoint List' }).click();
  await expect(page.getByRole('tab', { name: 'Data' })).toHaveAttribute('aria-selected', 'true');
  await expect(page.locator('#ds-url')).toBeFocused();
});

test('Canvas Focus hides the side panels, widens the preview and works with the viewport switcher', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto('/');
  await page.getByRole('button', { name: 'Hide start guide' }).click();
  const preview = page.locator('iframe[title="Exported page preview"]');
  const before = (await preview.boundingBox())?.width ?? 0;
  const focus = page.getByTestId('canvas-focus');
  await focus.click();
  await expect(focus).toHaveAttribute('aria-pressed', 'true');
  await expect(page.getByTestId('outline-panel')).toBeHidden();
  await expect(page.getByRole('heading', { name: 'Ready to export?' })).toBeHidden();
  const after = (await preview.boundingBox())?.width ?? 0;
  expect(after).toBeGreaterThan(before + 400);
  for (const w of [320, 768, 1024]) {
    await page.getByRole('button', { name: `${w} px` }).click();
    await expect.poll(async () => Math.round((await preview.boundingBox())?.width ?? 0)).toBe(w);
  }
  await page.getByRole('button', { name: '1440 px' }).click();
  await page.getByRole('button', { name: 'Fit' }).click();
  expect(await axe(page)).toEqual([]);
  expect(await overflow(page)).toBeLessThanOrEqual(0);
  await focus.click();
  await expect(focus).toHaveAttribute('aria-pressed', 'false');
  await expect(page.getByTestId('outline-panel')).toBeVisible();
});

test('section presets insert valid blocks; no duplicate h1; keyboard reachable', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Hide start guide' }).click();
  const presets = page.getByTestId('section-presets');
  await presets.getByRole('button', { name: 'Show blocks' }).focus();
  await page.keyboard.press('Enter');
  for (const name of ['Hero banner + CTA', 'KPI summary row', 'Quick links grid', 'FAQ accordion', '2:1 highlight split', 'Milestone timeline']) {
    await presets.getByRole('button', { name: new RegExp(`^${name.replace(/[+:]/g, (m) => `\\${m}`)}`) }).click();
  }
  const html = (await srcdoc(page)) ?? '';
  expect(html.match(/<h1[\s>]/g)?.length).toBe(1);
  expect(html).toContain('<h2 class="sphs-hero__title"');
  for (const cls of ['sphs-hero', 'sphs-kpi--rich', 'sphs-linkcards', 'sphs-accordion', 'sphs-section--columns-2-1', 'sphs-timeline']) expect(html).toContain(cls);
  await expect(page.getByRole('heading', { name: 'Ready to export?' })).toBeVisible();
  await expect(page.locator('.readiness-status')).not.toContainText('Not ready');
  expect(await axe(page, '.layout')).toEqual([]);
});

test('axe and overflow: every editor tab and the Start screen at 320, 768, 1024 and 1440 px', async ({ page }) => {
  test.setTimeout(180_000);
  await page.goto('/');
  for (const width of WIDTHS) {
    await page.setViewportSize({ width, height: 900 });
    expect(await overflow(page), `start @${width}`).toBeLessThanOrEqual(0);
    expect(await axe(page), `start @${width}`).toEqual([]);
  }
  await page.getByRole('button', { name: 'Hide start guide' }).click();
  for (const tab of ['Page', 'Theme', 'Images', 'Data', 'All']) {
    await page.getByRole('tab', { name: tab }).click();
    for (const width of WIDTHS) {
      await page.setViewportSize({ width, height: 900 });
      expect(await overflow(page), `${tab} @${width}`).toBeLessThanOrEqual(0);
    }
    await page.setViewportSize({ width: 1440, height: 900 });
    expect(await axe(page), tab).toEqual([]);
  }
});

async function exportCheck(browser: Browser, html: string, width: number) {
  const context = await browser.newContext({ bypassCSP: true });
  const p = await context.newPage();
  await p.setViewportSize({ width, height: 900 });
  await p.setContent(html);
  const o = await overflow(p);
  const v = await axe(p);
  await context.close();
  return { o, v };
}

test('every shipped template export: axe WCAG 2.1 AA and no overflow at 320, 768, 1024 and 1440 px', async ({ browser }) => {
  test.setTimeout(240_000);
  for (const t of TEMPLATE_CATALOG) {
    const html = renderPage(buildTemplateProject(t.id), ctx);
    for (const width of WIDTHS) {
      const r = await exportCheck(browser, html, width);
      expect(r.o, `${t.id} @${width}`).toBeLessThanOrEqual(0);
      expect(r.v, `${t.id} @${width}`).toEqual([]);
    }
  }
});

test('the Team / Department Hub template loads from the Start screen and exports cleanly', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Use “Team / Department Hub”' }).click();
  await expect.poll(() => srcdoc(page)).toContain('Contoso Employee Hub');
  await expect(page.locator('.readiness-status')).toContainText('Ready');
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const html = readFileSync((await download.path()) ?? '', 'utf8');
  expect(html).not.toMatch(/<script/i);
  expect(html.match(/<h1[\s>]/g)?.length).toBe(1);
});

test('performance: a project with about 5 MB of embedded images keeps typing responsive', async ({ page }) => {
  test.setTimeout(120_000);
  const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg';
  const pad = (n: number, seed: string) => `${png}${seed.repeat(Math.ceil(n / seed.length))}`.slice(0, Math.floor(n / 4) * 4);
  const assets = Array.from({ length: 6 }, (_, i) => ({ id: `a_${String(i + 1).padStart(16, '0')}`, mime: 'image/png', width: 1280, height: 720, base64: pad(800 * 1024, `Qk${i}x`), label: `image-${i + 1}.png` }));
  const project = {
    schemaVersion: 1,
    name: 'Heavy',
    page: {
      title: 'Heavy page',
      lang: 'en',
      accent: '#0f6cbd',
      theme: { preset: 'fluent-light' },
      exportProfile: 'static-safe',
      assets,
      components: [{ id: 'h1', type: 'heading', level: 1, text: 'Heavy page' }, ...assets.map((a, i) => ({ id: `img${i}`, type: 'image', assetId: a.id, alt: `Image ${i + 1}`, aspect: '16:9', fit: 'cover', maxWidth: 'full' }))],
    },
  };
  await page.goto('/');
  await page.getByTestId('open-project').setInputFiles({ name: 'heavy.studio.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(project)) });
  await expect(page.locator('.banner.ok')).toContainText('Opened Heavy');
  await expect(page.getByTestId('size-breakdown')).toContainText('Embedded images');
  const title = page.getByLabel('Page title');
  await title.click();
  await title.press('End');
  const text = ' with twenty chars!!';
  const t0 = Date.now();
  await page.keyboard.type(text);
  await expect(title).toHaveValue(`Heavy page${text}`);
  const perKey = (Date.now() - t0) / text.length;
  console.log(`typing with ${(assets.length * 800) / 1024} MB of images: ${perKey.toFixed(1)} ms per keystroke`);
  expect(perKey).toBeLessThan(150);
});
