import { expect, test, type Browser, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';

/**
 * v0.6 Phase 3 + F-V06-1 in a real browser: the editor's Canvas compressor (resize, JPEG for opaque / PNG for
 * transparency, never WebP, metadata removal, luminance), the image component, a Hero image background,
 * the Export Readiness size breakdown & Site Assets notice, legacy WebP project load, and the exported file
 * (no Studio CSP meta on image-bearing exports, 0 network requests, 0 CSP violations, 0 axe violations, no overflow at 320 px).
 */
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const MARKER = 'GPS-SECRET-MARKER-51.5007N-0.1246W';
const srcdoc = (page: Page) => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc');

/** A 2400x1600 photo-like JPEG drawn in the browser, with an EXIF APP1 segment carrying a GPS-like marker. */
async function photoWithExif(browser: Browser): Promise<Buffer> {
  const context = await browser.newContext();
  const page = await context.newPage();
  const b64 = await page.evaluate(() => {
    const c = document.createElement('canvas');
    c.width = 2400;
    c.height = 1600;
    const x = c.getContext('2d') as CanvasRenderingContext2D;
    const g = x.createLinearGradient(0, 0, 2400, 1600);
    g.addColorStop(0, '#0b3d91');
    g.addColorStop(1, '#3aa0d8');
    x.fillStyle = g;
    x.fillRect(0, 0, 2400, 1600);
    for (let i = 0; i < 400; i += 1) {
      x.fillStyle = `hsla(${(i * 37) % 360},60%,${30 + (i % 40)}%,.35)`;
      x.beginPath();
      x.arc((i * 211) % 2400, (i * 97) % 1600, 20 + (i % 90), 0, Math.PI * 2);
      x.fill();
    }
    return c.toDataURL('image/jpeg', 0.95).split(',')[1] ?? '';
  });
  await context.close();
  const jpeg = Buffer.from(b64, 'base64');
  const payload = Buffer.concat([Buffer.from('Exif\0\0', 'binary'), Buffer.from(MARKER, 'ascii')]);
  const app1 = Buffer.concat([Buffer.from([0xff, 0xe1, (payload.length + 2) >> 8, (payload.length + 2) & 0xff]), payload]);
  return Buffer.concat([jpeg.subarray(0, 2), app1, jpeg.subarray(2)]);
}

/** Draw a synthetic opaque WebP or PNG or transparent PNG in the browser. */
async function drawRaster(browser: Browser, mime: 'image/webp' | 'image/png', transparent: boolean): Promise<Buffer> {
  const context = await browser.newContext();
  const page = await context.newPage();
  const b64 = await page.evaluate(
    ({ m, t }) => {
      const c = document.createElement('canvas');
      c.width = 400;
      c.height = 300;
      const x = c.getContext('2d') as CanvasRenderingContext2D;
      if (!t) {
        x.fillStyle = '#0b3d91';
        x.fillRect(0, 0, 400, 300);
      }
      x.fillStyle = '#e81123';
      x.beginPath();
      x.arc(200, 150, 90, 0, Math.PI * 2);
      x.fill();
      return c.toDataURL(m, 0.9).split(',')[1] ?? '';
    },
    { m: mime, t: transparent },
  );
  await context.close();
  return Buffer.from(b64, 'base64');
}

test('upload is compressed in the browser: JPEG for opaque, resized, metadata removed, smaller; image + hero background export without Studio CSP meta', async ({ page, browser }) => {
  test.setTimeout(120_000);
  const original = await photoWithExif(browser);
  expect(original.includes(Buffer.from(MARKER))).toBe(true);
  const requests: string[] = [];
  page.on('request', (r) => {
    if (!r.url().startsWith('http://localhost:4173') && !r.url().startsWith('data:') && !r.url().startsWith('blob:')) requests.push(r.url());
  });
  await page.goto('/');
  await expect(page.getByTestId('readiness-site-assets-notice')).toHaveCount(0);

  // Image component
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'team-offsite.jpg', mimeType: 'image/jpeg', buffer: original });
  await expect(page.getByText(/Added \d+×\d+ JPEG/)).toBeVisible({ timeout: 15000 });
  await page.getByLabel(/Alternative text/).fill('The team at the autumn offsite');
  await page.getByLabel('Caption (optional, visible)').fill('Autumn offsite 2026');
  await expect.poll(() => srcdoc(page)).toContain('alt="The team at the autumn offsite"');
  const html = (await srcdoc(page)) ?? '';
  const m = /<img class="sphs-img[^"]*" src="data:image\/jpeg;base64,([A-Za-z0-9+/=]+)" alt="[^"]*" width="(\d+)" height="(\d+)"/.exec(html);
  expect(m).not.toBeNull();
  const encoded = Buffer.from(m?.[1] ?? '', 'base64');
  expect(encoded[0]).toBe(0xff);
  expect(encoded[1]).toBe(0xd8);
  expect(encoded[2]).toBe(0xff);
  expect(encoded.includes(Buffer.from(MARKER))).toBe(false);
  expect(encoded.includes(Buffer.from('Exif'))).toBe(false);
  expect(Math.max(Number(m?.[2]), Number(m?.[3]))).toBeLessThanOrEqual(1280);
  expect(Number(m?.[2]) / Number(m?.[3])).toBeCloseTo(1.5, 1);
  expect((m?.[1] ?? '').length).toBeLessThan(original.length);
  expect((m?.[1] ?? '').length).toBeLessThanOrEqual(300 * 1024);

  // Hero with the same image as background (stored once, emitted once as a CSS class)
  await page.getByRole('button', { name: 'Add Hero' }).first().click();
  await page.getByRole('button', { name: /^Hero: Welcome/ }).click();
  await page.getByRole('combobox', { name: 'Background', exact: true }).selectOption('image');
  await page.getByRole('radiogroup', { name: /Hero background image: uploaded images/ }).getByRole('radio').first().check();
  await expect.poll(() => srcdoc(page)).toMatch(/sphs-hero--image sphs-imgbg sphs-imgbg--(dark|light) sphs-bg-a_[0-9a-f]{16}/);
  await page.getByRole('tab', { name: /Images/ }).click();
  await expect(page.getByTestId('assets-panel')).toContainText('Used in 1 image + background');
  await expect(page.getByTestId('assets-site-assets-notice')).toContainText('Site Assets');
  await expect(page.getByTestId('assets-site-assets-notice')).toContainText('CSP');
  await page.getByRole('tab', { name: 'Page' }).click();

  // Export Readiness size breakdown & Site Assets notice
  const breakdown = page.getByTestId('size-breakdown');
  await expect(breakdown).toContainText('Embedded images');
  await expect(breakdown).toContainText('background, embedded once');
  await expect(page.getByTestId('readiness-site-assets-notice')).toContainText('Site Assets');
  await expect(page.getByTestId('readiness-site-assets-notice')).toContainText('deleting the page later does not automatically delete');

  // Export and open the real file
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const exported = readFileSync((await download.path()) ?? '', 'utf8');
  expect(exported.match(/data:image\/jpeg;base64,/g)?.length).toBe(2);
  expect(exported).not.toContain('data:image/webp');
  expect(exported).not.toContain('Content-Security-Policy');
  expect(exported).not.toContain(MARKER);
  expect(requests).toEqual([]);

  // strict: real CSP, JavaScript disabled, count requests and CSP violations
  const strict = await browser.newContext({ javaScriptEnabled: false });
  const sp = await strict.newPage();
  const net: string[] = [];
  const csp: string[] = [];
  sp.on('request', (r) => {
    if (!r.url().startsWith('data:') && r.url() !== 'about:blank') net.push(r.url());
  });
  sp.on('console', (msg) => {
    if (/Content Security Policy/i.test(msg.text())) csp.push(msg.text());
  });
  await sp.setViewportSize({ width: 320, height: 900 });
  await sp.setContent(exported, { waitUntil: 'load' });
  expect(await sp.evaluate(() => [...document.images].every((i) => i.complete && i.naturalWidth > 0))).toBe(true);
  expect(net).toEqual([]);
  expect(csp).toEqual([]);
  await strict.close();

  // axe and overflow at 320 and 1280 px
  for (const width of [320, 1280]) {
    const ctx = await browser.newContext({ bypassCSP: true });
    const p = await ctx.newPage();
    await p.setViewportSize({ width, height: 900 });
    await p.setContent(exported);
    expect(await p.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth), `overflow @${width}`).toBe(false);
    await p.addScriptTag({ content: AXE });
    const v = await p.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string }[] }> } };
      return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
    });
    expect(v, `axe @${width}`).toEqual([]);
    await ctx.close();
  }
});

test('uploads that are not raster images are refused with a clear message', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'logo.svg', mimeType: 'image/svg+xml', buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" onload="alert(1)"/>') });
  await expect(page.getByText('Use a PNG, JPEG or WebP image. SVG and other formats are not supported.')).toBeVisible();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'fake.png', mimeType: 'image/png', buffer: Buffer.from('not an image at all') });
  await expect(page.getByText('The file is not a readable image.')).toBeVisible();
  expect(await srcdoc(page)).not.toContain('data:image');
});

test('opaque WebP/PNG uploads convert to JPEG; transparent PNG preserves PNG alpha; legacy WebP draft blocks cleanly', async ({ page, browser }) => {
  test.setTimeout(120_000);
  const opaqueWebp = await drawRaster(browser, 'image/webp', false);
  const opaquePng = await drawRaster(browser, 'image/png', false);
  const transparentPng = await drawRaster(browser, 'image/png', true);

  await page.goto('/');
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();

  // Opaque WebP -> JPEG
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'photo.webp', mimeType: 'image/webp', buffer: opaqueWebp });
  await expect(page.getByText(/Added 400×300 JPEG/)).toBeVisible({ timeout: 15000 });
  await expect.poll(() => srcdoc(page)).toContain('src="data:image/jpeg;base64,');

  // Opaque PNG -> JPEG
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'opaque.png', mimeType: 'image/png', buffer: opaquePng });
  await expect(page.getByText(/Added 400×300 JPEG/)).toBeVisible({ timeout: 15000 });

  // Transparent PNG -> PNG
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'logo.png', mimeType: 'image/png', buffer: transparentPng });
  await expect(page.getByText(/Added 400×300 PNG/)).toBeVisible({ timeout: 15000 });
  await expect.poll(() => srcdoc(page)).toContain('src="data:image/png;base64,');

  // Legacy project JSON containing an image/webp asset loads without crashing and surfaces asset-unsupported-format
  const legacyProject = {
    schemaVersion: 1,
    name: 'Legacy WebP Draft',
    page: {
      title: 'Legacy WebP Page',
      lang: 'en',
      accent: '#0f6cbd',
      theme: { preset: 'fluent-light' },
      exportProfile: 'static-safe',
      liveSources: [],
      dataSources: [],
      assets: [{ id: 'a_0000000000000001', mime: 'image/webp', width: 1, height: 1, base64: 'UklGRiIAAABXRUJQVlA4IBYAAAAwAQCdASoBAAEADsD+JaQAA3AAAAAA', label: 'old-banner.webp' }],
      components: [
        { id: 'h1', type: 'heading', level: 1, text: 'Legacy WebP Page' },
        { id: 'img1', type: 'image', assetId: 'a_0000000000000001', alt: 'Old banner', aspect: 'auto', fit: 'cover', maxWidth: 'full' },
      ],
    },
  };
  await page.getByLabel('Open project').setInputFiles({
    name: 'legacy-webp.studio.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(legacyProject), 'utf8'),
  });
  await expect(page.locator('.banner.ok')).toContainText('Opened Legacy WebP Draft');
  await expect(page.getByTestId('export-readiness-panel')).toContainText('uses WebP, which SharePoint Online does not support');
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
});

test('axe: the Inspector with the image editor, Export Readiness, and the Images panel have no violations', async ({ page, browser }) => {
  const original = await photoWithExif(browser);
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'photo.jpg', mimeType: 'image/jpeg', buffer: original });
  await expect(page.getByText(/Added \d+×\d+ JPEG/)).toBeVisible({ timeout: 15000 });
  await expect(page.getByTestId('readiness-site-assets-notice')).toBeVisible();
  await page.getByRole('tab', { name: 'All' }).click();
  await expect(page.getByTestId('assets-site-assets-notice')).toBeVisible();
  await page.addScriptTag({ content: AXE });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    return (await w.axe.run(document.querySelector('.layout') as Element, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => `${x.id}: ${x.nodes[0]?.html.slice(0, 120)}`);
  });
  expect(v).toEqual([]);
});
