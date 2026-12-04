import { expect, test, type Browser, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';

/**
 * v0.6 Phase 3 in a real browser: the editor's Canvas compressor (resize, re-encode, metadata removal, luminance),
 * the image component, a Hero image background, the Export Readiness size breakdown, and the exported file
 * (0 network requests, 0 CSP violations, 0 axe violations, no overflow at 320 px).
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

test('upload is compressed in the browser: WebP, resized, metadata removed, smaller; image + hero background export cleanly', async ({ page, browser }) => {
  test.setTimeout(120_000);
  const original = await photoWithExif(browser);
  expect(original.includes(Buffer.from(MARKER))).toBe(true);
  const requests: string[] = [];
  page.on('request', (r) => {
    if (!r.url().startsWith('http://localhost:4173') && !r.url().startsWith('data:') && !r.url().startsWith('blob:')) requests.push(r.url());
  });
  await page.goto('/');

  // Image component
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'team-offsite.jpg', mimeType: 'image/jpeg', buffer: original });
  await expect(page.getByText(/Added \d+×\d+ WEBP/)).toBeVisible({ timeout: 15000 });
  await page.getByLabel(/Alternative text/).fill('The team at the autumn offsite');
  await page.getByLabel('Caption (optional, visible)').fill('Autumn offsite 2026');
  await expect.poll(() => srcdoc(page)).toContain('alt="The team at the autumn offsite"');
  const html = (await srcdoc(page)) ?? '';
  const m = /<img class="sphs-img[^"]*" src="data:image\/webp;base64,([A-Za-z0-9+/=]+)" alt="[^"]*" width="(\d+)" height="(\d+)"/.exec(html);
  expect(m).not.toBeNull();
  const encoded = Buffer.from(m?.[1] ?? '', 'base64');
  expect(encoded.subarray(0, 4).toString('ascii')).toBe('RIFF');
  expect(encoded.subarray(8, 12).toString('ascii')).toBe('WEBP');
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
  await page.getByRole('tab', { name: 'Page' }).click();

  // Export Readiness size breakdown
  const breakdown = page.getByTestId('size-breakdown');
  await expect(breakdown).toContainText('Embedded images');
  await expect(breakdown).toContainText('background, embedded once');

  // Export and open the real file
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const exported = readFileSync((await download.path()) ?? '', 'utf8');
  expect(exported.match(/data:image\/webp;base64,/g)?.length).toBe(2);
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

test('axe: the Inspector with the image editor and the Images panel has no violations', async ({ page, browser }) => {
  const original = await photoWithExif(browser);
  await page.goto('/');
  await page.getByRole('button', { name: 'Add Image' }).first().click();
  await page.getByRole('button', { name: /^Image: no alt text/ }).click();
  await page.getByLabel(/Upload an image/).first().setInputFiles({ name: 'photo.jpg', mimeType: 'image/jpeg', buffer: original });
  await expect(page.getByText(/Added \d+×\d+/)).toBeVisible({ timeout: 15000 });
  await page.getByRole('tab', { name: 'All' }).click();
  await page.addScriptTag({ content: AXE });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    return (await w.axe.run(document.querySelector('.layout') as Element, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => `${x.id}: ${x.nodes[0]?.html.slice(0, 120)}`);
  });
  expect(v).toEqual([]);
});
