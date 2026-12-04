import { expect, test, type Browser, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { renderPage } from '../src/core/export/render';
import type { Project } from '../src/core/project';
import { TEMPLATE_CATALOG, buildTemplateProject } from '../src/core/templates/catalog';
import { THEME_PRESETS, type ThemePreset } from '../src/core/theme/schema';

/** v0.6 Phase 1: theme engine in the real editor and in real-browser exports (axe WCAG 2.1 AA, 320 px). */
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const canvasHtml = (page: Page) => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc');
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+e2e' };

async function axeAndOverflow(browser: Browser, html: string, width: number) {
  const context = await browser.newContext({ bypassCSP: true });
  const page = await context.newPage();
  await page.setViewportSize({ width, height: 800 });
  await page.setContent(html);
  const overflow = await page.evaluate(() => {
    const d = document.documentElement;
    return d.scrollWidth > d.clientWidth ? `${d.scrollWidth} > ${d.clientWidth}` : null;
  });
  await page.addScriptTag({ content: AXE });
  const violations = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    const r = await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } });
    return r.violations.map((v) => `${v.id}: ${v.nodes.slice(0, 2).map((n) => n.html.slice(0, 120)).join(' | ')}`);
  });
  await context.close();
  return { overflow, violations };
}

const themed = (p: Project, preset: ThemePreset): Project => ({ ...p, page: { ...p.page, theme: { preset } } });

test('new projects start in Fluent Light; choosing a preset restyles the preview and keeps the export valid', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('tab', { name: 'Theme' }).click();
  const panel = page.getByTestId('theme-panel');
  await expect(panel.getByRole('radio', { name: /Fluent Light/ })).toBeChecked();
  expect(await canvasHtml(page)).toContain('--ink:#242424');

  await panel.getByRole('radio', { name: /Slate/ }).check();
  await expect.poll(() => canvasHtml(page)).toContain('--ink:#1f2933');
  // the untouched default accent follows the preset's suggested accent
  await expect(page.getByLabel('Accent', { exact: true })).toHaveValue('#334e68');
  await expect(panel.getByTestId('theme-contrast')).toContainText('All text meets WCAG AA');

  await panel.getByLabel('Body font').selectOption('serif');
  await panel.getByLabel('Corners').selectOption('large');
  await expect.poll(() => canvasHtml(page)).toContain('font-family:Charter');
  expect(await canvasHtml(page)).toContain('border-radius:12px');

  // a light accent is reported by the contrast guard and in Export Readiness, not exported as unreadable links
  await page.getByLabel('Accent', { exact: true }).fill('#ffcc00');
  await expect(panel.getByTestId('theme-contrast')).toContainText('contrast guard adjusted');
  await expect(page.getByText('theme contrast guard changed', { exact: false }).first()).toBeVisible();

  // Classic is the v0.5 look
  await panel.getByRole('radio', { name: /Classic/ }).check();
  await expect.poll(() => canvasHtml(page)).toContain('--ink:#1b1b1b');
  await expect(panel.getByTestId('theme-contrast')).toContainText('Classic keeps the original v0.5 look');
});

test('axe: the editor with the Theme panel has no WCAG 2.1 AA violations and no overflow at 320 px', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 800 });
  await page.goto('/?panel=theme');
  expect(await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth)).toBe(false);
  await page.addScriptTag({ content: AXE });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string }[] }> } };
    const el = document.querySelector('[data-testid="theme-panel"]') as Element;
    return (await w.axe.run(el, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
  });
  expect(v).toEqual([]);
});

for (const preset of THEME_PRESETS) {
  test(`axe + 320 px: every template exported with the "${preset}" theme`, async ({ browser }) => {
    for (const t of TEMPLATE_CATALOG) {
      const html = renderPage(themed(buildTemplateProject(t.id), preset), ctx);
      for (const width of [320, 1024]) {
        const r = await axeAndOverflow(browser, html, width);
        expect(r.overflow, `${t.id} @${width}`).toBeNull();
        expect(r.violations, `${t.id} @${width}`).toEqual([]);
      }
    }
  });
}
