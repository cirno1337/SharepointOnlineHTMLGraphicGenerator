import { expect, test, type Browser, type Page } from '@playwright/test';
import { mkdirSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join } from 'node:path';

/**
 * v0.7 Phase 2 in a real browser: the Split Hero (Static Safe, stacks at 320 px), Section image overlays (light, dark,
 * auto) and focal points with text, cards, KPI and table children, Replace image and the 1-click WebP conversion
 * (one Undo each). Every exported page: 0 scripts, 0 inline styles, 0 axe WCAG 2.1 AA violations, no horizontal overflow.
 * Set SHOT_DIR to also save review screenshots (deviceScaleFactor 2).
 */
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const WIDTHS = [320, 768, 1024, 1440];
const srcdoc = (page: Page) => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc');

/** A photo-like JPEG drawn in the browser: dark (luminance well under 0.6) or light. */
async function drawPhoto(browser: Browser, tone: 'dark' | 'light', w = 1600, h = 1000): Promise<string> {
  const context = await browser.newContext();
  const page = await context.newPage();
  const b64 = await page.evaluate(
    ({ t, w, h }) => {
      const c = document.createElement('canvas');
      c.width = w;
      c.height = h;
      const x = c.getContext('2d') as CanvasRenderingContext2D;
      const g = x.createLinearGradient(0, 0, w, h);
      g.addColorStop(0, t === 'dark' ? '#0b1d3a' : '#f4f8ff');
      g.addColorStop(1, t === 'dark' ? '#1f4f7a' : '#cfe3f7');
      x.fillStyle = g;
      x.fillRect(0, 0, w, h);
      for (let i = 0; i < 120; i += 1) {
        x.fillStyle = `hsla(${(i * 47) % 360},55%,${t === 'dark' ? 25 + (i % 20) : 70 + (i % 20)}%,.5)`;
        x.beginPath();
        x.arc((i * 211) % w, (i * 97) % h, 20 + (i % 60), 0, Math.PI * 2);
        x.fill();
      }
      return c.toDataURL('image/jpeg', 0.8).split(',')[1] ?? '';
    },
    { t: tone, w, h },
  );
  await context.close();
  return b64;
}

async function openProject(page: Page, project: object) {
  await page.getByLabel('Open project').setInputFiles({ name: 'v07.studio.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(project), 'utf8') });
  await expect(page.locator('.banner.ok')).toContainText('Opened');
}

async function exportHtml(page: Page): Promise<string> {
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeEnabled();
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  return readFileSync((await download.path()) ?? '', 'utf8');
}

/** Static Safe shape, then axe + overflow at every width; optional screenshots. */
async function auditExport(browser: Browser, html: string, shots: { name: string; widths: number[] } | null = null) {
  expect(html).not.toMatch(/<script\b/i);
  expect(html).not.toMatch(/\son[a-z]+=/i);
  expect(html).not.toMatch(/\sstyle="/);
  expect(html).not.toContain('Content-Security-Policy');
  for (const width of WIDTHS) {
    const ctx = await browser.newContext({ bypassCSP: true });
    const p = await ctx.newPage();
    await p.setViewportSize({ width, height: 900 });
    await p.setContent(html);
    expect(await p.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth), `overflow @${width}`).toBe(false);
    await p.addScriptTag({ content: AXE });
    const v = await p.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
      return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => `${x.id}: ${x.nodes[0]?.html.slice(0, 160)}`);
    });
    expect(v, `axe @${width}`).toEqual([]);
    await ctx.close();
  }
  const dir = process.env.SHOT_DIR;
  if (dir && shots) {
    mkdirSync(dir, { recursive: true });
    for (const width of shots.widths) {
      const ctx = await browser.newContext({ deviceScaleFactor: 2, viewport: { width, height: 800 } });
      const p = await ctx.newPage();
      await p.setContent(html);
      await p.screenshot({ path: join(dir, `${shots.name}-${width}.png`), fullPage: true });
      await ctx.close();
    }
  }
}

const baseProject = (components: object[], assets: object[]) => ({
  schemaVersion: 1,
  name: 'v0.7 authoring',
  page: { title: 'v0.7 authoring', lang: 'en', accent: '#0f6cbd', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], assets, components },
});

test('Split Hero: built in the Inspector, alt text required, Static Safe export that stacks at 320 px', async ({ page, browser }) => {
  test.setTimeout(120_000);
  const photo = Buffer.from(await drawPhoto(browser, 'light', 1600, 1100), 'base64');
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Hero' }).first().click();
  await page.getByRole('button', { name: /^Hero: Welcome/ }).click();
  const layout = page.getByTestId('hero-layout');
  await layout.getByRole('combobox', { name: 'Hero layout' }).selectOption('split');
  await layout.getByLabel(/Upload an image/).setInputFiles({ name: 'team.jpg', mimeType: 'image/jpeg', buffer: photo });
  await expect(layout.getByText(/Added \d+×\d+ JPEG/)).toBeVisible({ timeout: 15000 });
  await expect.poll(() => srcdoc(page)).toContain('sphs-hero--split');
  // Missing alt text blocks export until it is filled (or the image is marked decorative).
  await expect(page.getByTestId('export-readiness-panel')).toContainText(/alternative text/i);
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
  await layout.getByLabel('Hero image alternative text').fill('Colleagues planning the quarter around a whiteboard');
  await expect.poll(() => srcdoc(page)).toContain('alt="Colleagues planning the quarter around a whiteboard"');
  const html = await exportHtml(page);
  expect(html).toMatch(/<figure class="sphs-hero__media"><img class="sphs-hero__img" src="data:image\/jpeg;base64,/);

  // Two columns on desktop, one column (image under the text) at 320 px.
  const ctx = await browser.newContext({ bypassCSP: true });
  const p = await ctx.newPage();
  const boxes = async (width: number) => {
    await p.setViewportSize({ width, height: 900 });
    await p.setContent(html);
    return p.evaluate(() => {
      const r = (s: string) => (document.querySelector(s) as Element).getBoundingClientRect();
      return { text: r('.sphs-hero--split .sphs-hero__inner'), media: r('.sphs-hero__media') };
    });
  };
  const wide = await boxes(1440);
  expect(wide.media.left).toBeGreaterThan(wide.text.left + wide.text.width / 2);
  expect(Math.abs(wide.media.top - wide.text.top)).toBeLessThan(wide.text.height);
  const narrow = await boxes(320);
  expect(narrow.media.top).toBeGreaterThanOrEqual(narrow.text.bottom - 1);
  await ctx.close();

  await auditExport(browser, html, { name: 'split-hero', widths: [1440, 320] });

  // Image on the left of the text.
  await layout.getByRole('combobox', { name: 'Image side' }).selectOption('start');
  await expect.poll(() => srcdoc(page)).toContain('sphs-hero--media-start');
  await auditExport(browser, await exportHtml(page), { name: 'split-hero-start', widths: [1440] });
});

test('Section overlays (light, dark, auto) and focal points keep every child readable', async ({ page, browser }) => {
  test.setTimeout(180_000);
  const dark = await drawPhoto(browser, 'dark');
  const light = await drawPhoto(browser, 'light');
  const assets = [
    { id: 'a_00000000000000d1', mime: 'image/jpeg', width: 1600, height: 1000, base64: dark, label: 'night.jpg', luminance: 0.18 },
    { id: 'a_00000000000000e1', mime: 'image/jpeg', width: 1600, height: 1000, base64: light, label: 'morning.jpg', luminance: 0.86 },
  ];
  const children = (p: string) => [
    { id: `${p}-h`, type: 'heading', level: 2, text: 'Quarter at a glance' },
    { id: `${p}-t`, type: 'text', text: 'Delivery stayed on plan; two risks moved to monitoring.' },
    { id: `${p}-l`, type: 'link', text: 'Read the full report', href: 'https://contoso.sharepoint.com/sites/x/SitePages/report.aspx' },
    { id: `${p}-k`, type: 'kpi', label: 'Projects on track', value: '18', prefix: '', suffix: '', trend: 'up', trendLabel: '+3 vs Q3', progress: 72 },
    { id: `${p}-c`, type: 'callout', tone: 'info', text: 'Figures are as of the last steering meeting.' },
    { id: `${p}-lc`, type: 'linkCards', columns: 'auto', items: [{ title: 'Roadmap', description: 'Next two quarters', href: '/sites/x/SitePages/roadmap.aspx' }, { title: 'Risks', href: '/sites/x/SitePages/risks.aspx' }] },
    { id: `${p}-tb`, type: 'table', caption: 'Milestones', columns: ['Milestone', 'Status'], rows: [['Pilot', 'Done'], ['Rollout', 'In progress']] },
    { id: `${p}-ac`, type: 'accordion', items: [{ summary: 'What changed?', body: 'Scope was trimmed for the rollout.' }] },
    { id: `${p}-tl`, type: 'timeline', caption: 'Plan', steps: [{ title: 'Pilot', status: 'complete', date: 'Oct', description: '' }, { title: 'Rollout', status: 'in-progress', date: 'Dec', description: '' }] },
  ];
  const section = (id: string, title: string, assetId: string, extra: object) => ({ id, type: 'section', title, layout: 'stack', gap: 'normal', maxWidth: 'medium', align: 'left', background: 'image', border: 'none', padding: 'normal', backgroundAssetId: assetId, children: children(id), ...extra });
  const variants: [string, object[]][] = [
    ['section-light-default', [section('s1', 'Light overlay (default, centred)', assets[0].id, {})]],
    ['section-dark-top', [section('s2', 'Dark overlay, top focal point', assets[0].id, { overlay: 'dark', focal: 'top' })]],
    ['section-auto-dark-bottom', [section('s3', 'Auto overlay on a dark photo, bottom focal point', assets[0].id, { overlay: 'auto', focal: 'bottom' })]],
    ['section-auto-light', [section('s4', 'Auto overlay on a light photo', assets[1].id, { overlay: 'auto' })]],
  ];
  await page.goto('/');
  for (const [name, components] of variants) {
    await openProject(page, baseProject(components, assets));
    const html = await exportHtml(page);
    if (name === 'section-light-default') {
      expect(html).toContain('sphs-imgbg sphs-imgbg--light sphs-bg-a_00000000000000d1"');
      expect(html).not.toContain('sphs-imgbg--f-');
    }
    if (name === 'section-dark-top') expect(html).toContain('sphs-imgbg--dark sphs-bg-a_00000000000000d1 sphs-imgbg--f-top"');
    if (name === 'section-auto-dark-bottom') expect(html).toContain('sphs-imgbg--dark sphs-bg-a_00000000000000d1 sphs-imgbg--f-bottom"');
    if (name === 'section-auto-light') expect(html).toContain('sphs-imgbg--light sphs-bg-a_00000000000000e1"');
    await auditExport(browser, html, { name, widths: [1440, 320] });
    if (/class="[^"]*sphs-imgbg--dark/.test(html)) {
      // Short tables inside dark-section panels fit at 320 px (no clipped cells, no horizontal scroll).
      const ctx = await browser.newContext({ bypassCSP: true, viewport: { width: 320, height: 900 } });
      const p = await ctx.newPage();
      await p.setContent(html);
      const scrolls = await p.evaluate(() => [...document.querySelectorAll('.sphs-imgbg--dark .sphs-scroll')].map((e) => e.scrollWidth - e.clientWidth));
      expect(scrolls.length, name).toBeGreaterThan(0);
      expect(scrolls, `${name} table overflow @320`).toEqual(scrolls.map(() => 0));
      await ctx.close();
    }
  }

  // The Inspector controls write the same fields.
  await openProject(page, baseProject([section('s9', 'Edited', assets[0].id, {})], assets));
  await page.getByRole('button', { name: /^Section \(stack\): Edited/ }).click();
  await page.getByRole('combobox', { name: /overlay/i }).selectOption('dark');
  await page.getByRole('combobox', { name: 'Image focal point' }).selectOption('top');
  await expect.poll(() => srcdoc(page)).toContain('sphs-imgbg--dark sphs-bg-a_00000000000000d1 sphs-imgbg--f-top"');
});

test('Replace image and 1-click WebP conversion: every use updated, WebP block cleared, one Undo each', async ({ page, browser }) => {
  test.setTimeout(120_000);
  const replacement = Buffer.from(await drawPhoto(browser, 'dark', 900, 600), 'base64');
  const webp = 'UklGRiIAAABXRUJQVlA4IBYAAAAwAQCdASoBAAEADsD+JaQAA3AAAAAA';
  const old = 'a_0000000000000001';
  await page.goto('/');
  await openProject(
    page,
    baseProject(
      [
        { id: 'img1', type: 'image', assetId: old, alt: 'Old banner', aspect: 'auto', fit: 'cover', maxWidth: 'full' },
        { id: 'hero1', type: 'hero', title: 'Welcome', level: 1, cta: [], background: 'image', align: 'left', assetId: old, overlay: 'dark', layout: 'split', mediaAssetId: old, mediaAlt: 'Banner' },
        { id: 'sec1', type: 'section', title: 'Area', layout: 'stack', gap: 'normal', maxWidth: 'medium', align: 'left', background: 'image', border: 'none', padding: 'normal', backgroundAssetId: old, children: [{ id: 't1', type: 'text', text: 'Hello' }] },
      ],
      [{ id: old, mime: 'image/webp', width: 1, height: 1, base64: webp, label: 'old-banner.webp' }],
    ),
  );
  const readiness = page.getByTestId('export-readiness-panel');
  await expect(readiness).toContainText('uses WebP, which SharePoint Online does not support');
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();

  await page.getByRole('tab', { name: /Images/ }).click();
  await page.getByRole('button', { name: 'Convert old-banner.webp to JPEG/PNG' }).click();
  await expect(readiness).not.toContainText('uses WebP', { timeout: 15000 });
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeEnabled();
  const converted = (await srcdoc(page)) ?? '';
  expect(converted).not.toContain(old);
  expect(converted).not.toContain('data:image/webp');
  expect(converted).toContain('src="data:image/jpeg;base64,');
  await expect(page.getByTestId('assets-panel').getByRole('listitem')).toHaveCount(1);

  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect(readiness).toContainText('uses WebP');
  await expect.poll(() => srcdoc(page)).not.toContain('data:image/jpeg'); // the editor preview shows a placeholder for WebP
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await expect(readiness).not.toContainText('uses WebP');

  // Replace with a new photo: every use moves to the new image in one step.
  const before = ((await srcdoc(page)) ?? '').match(/sphs-bg-(a_[0-9a-f]{16})/)?.[1] ?? '';
  expect(before).not.toBe('');
  await page.getByLabel('Replace old-banner.webp').setInputFiles({ name: 'new-banner.jpg', mimeType: 'image/jpeg', buffer: replacement });
  await expect.poll(async () => ((await srcdoc(page)) ?? '').includes(before), { timeout: 15000 }).toBe(false);
  const replaced = (await srcdoc(page)) ?? '';
  const after = replaced.match(/sphs-bg-(a_[0-9a-f]{16})/)?.[1] ?? '';
  expect(after).not.toBe(before);
  expect(replaced.match(/<img class="sphs-(?:img|hero__img)[^"]*" src="data:image\/jpeg;base64,[^"]+"/g)?.length).toBe(2);
  await expect(page.getByTestId('assets-panel').getByRole('listitem')).toHaveCount(1);
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect.poll(() => srcdoc(page)).toContain(before);
  expect((await srcdoc(page)) ?? '').not.toContain(after);
  await page.getByRole('button', { name: 'Redo', exact: true }).click();
  await auditExport(browser, await exportHtml(page));
});
