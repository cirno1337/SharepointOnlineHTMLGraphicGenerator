import { describe, expect, it } from 'vitest';
import { AssetSchema, CSP_OMITTED_REASON, MAX_ASSET_ENCODED_BYTES, sniffMime, type Asset } from '../src/core/assets/schema';
import { renderPage } from '../src/core/export/render';
const LEGACY_CSP = "default-src 'none'; style-src 'unsafe-inline'; img-src data:"; // a Studio meta CSP up to v0.7 (now refused, D-051)
import { assetBudget } from '../src/core/export/renderImage';
import { computeExportReadiness } from '../src/core/exportReadiness';
import { parseProject, type Component, type Project } from '../src/core/project';
import { createTenantTestExport, ValidationReportSchema } from '../src/core/tenant/report';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';

/** Real 1x1 images; padded variants only exercise size rules (the validator never decodes pixels). */
const PNG_1PX = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const JPEG_1PX = '/9j/4AAQSkZJRgABAQAA';
const WEBP_1PX = 'UklGRiIAAABXRUJQVlA4IBYAAAAwAQCdASoBAAEADsD+JaQAA3AAAAAA';
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+test' };
const XSS = '"><img src=x onerror=alert(1)>';

function asset(id: string, base64 = PNG_1PX, extra: Partial<Asset> = {}): Asset {
  const mime = base64.startsWith('UklGR') ? 'image/webp' : base64.startsWith('/9j/') ? 'image/jpeg' : 'image/png';
  return { id: `a_${id.padStart(16, '0')}`, mime, width: 800, height: 450, base64, ...extra };
}
/** A PNG-signed base64 string of about n encoded bytes. */
const pngOfSize = (n: number) => `${PNG_1PX.replace(/=+$/, '')}${'A'.repeat(Math.max(0, n - PNG_1PX.length + 2))}`.slice(0, Math.floor(n / 4) * 4);
const page = (components: Component[], assets: Asset[] = []): Project => ({
  schemaVersion: 1,
  name: 't',
  page: { title: 'T', lang: 'en', accent: '#0f6cbd', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components: [{ id: 'h1', type: 'heading', level: 1, text: 'T' }, ...components], ...(assets.length ? { assets } : {}) },
});
const img = (assetId: string, extra: Partial<Extract<Component, { type: 'image' }>> = {}): Component => ({ id: `i${Math.random().toString(36).slice(2, 8)}`, type: 'image', assetId, alt: 'A team photo', aspect: 'auto', fit: 'cover', maxWidth: 'full', ...extra });

describe('asset schema (D-043/D-044)', () => {
  it('accepts PNG, JPEG and WebP whose file signature matches the declared type', () => {
    expect(sniffMime(PNG_1PX)).toBe('image/png');
    expect(sniffMime(WEBP_1PX)).toBe('image/webp');
    expect(sniffMime('/9j/4AAQSkZJRgABAQ')).toBe('image/jpeg');
    expect(AssetSchema.safeParse(asset('1')).success).toBe(true);
    expect(AssetSchema.safeParse(asset('2', WEBP_1PX)).success).toBe(true);
  });
  it('rejects SVG, mislabelled data, non-base64, oversize data and malformed ids', () => {
    expect(AssetSchema.safeParse({ ...asset('1'), mime: 'image/svg+xml' }).success).toBe(false);
    expect(AssetSchema.safeParse({ ...asset('1'), mime: 'image/jpeg' }).success).toBe(false);
    expect(AssetSchema.safeParse({ ...asset('1'), base64: 'PHN2ZyBvbmxvYWQ9YWxlcnQoMSk+' }).success).toBe(false);
    expect(AssetSchema.safeParse({ ...asset('1'), base64: `${PNG_1PX}<script>` }).success).toBe(false);
    expect(AssetSchema.safeParse({ ...asset('1'), base64: pngOfSize(MAX_ASSET_ENCODED_BYTES + 8) }).success).toBe(false);
    expect(AssetSchema.safeParse({ ...asset('1'), id: 'a_../../x' }).success).toBe(false);
  });
  it('keeps no extra keys and older projects have no assets', () => {
    const parsed = AssetSchema.parse({ ...asset('1'), rows: [['secret']], exif: 'GPS' });
    expect(Object.keys(parsed).sort()).toEqual(['base64', 'height', 'id', 'mime', 'width']);
    const r = parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [] } });
    expect(r.ok && r.project.page.assets).toBeUndefined();
  });
  it('round-trips a project with images', () => {
    const p = page([img(asset('1').id)], [asset('1', PNG_1PX, { label: 'team.png', luminance: 0.42 })]);
    const r = parseProject(JSON.parse(JSON.stringify(p)));
    expect(r.ok && r.project.page.assets?.[0]?.luminance).toBe(0.42);
    // editor-only metadata (file name, luminance) never reaches the export
    const html = renderPage(p, ctx);
    expect(html).not.toContain('team.png');
    expect(html).not.toContain('0.42');
  });
});

describe('image component', () => {
  it('renders a figure with an embedded data URI, escaped alt text, intrinsic size, and has no Studio CSP meta (D-051)', () => {
    const a = asset('1');
    const html = renderPage(page([img(a.id, { alt: XSS, caption: XSS, aspect: '16:9', maxWidth: 'medium' })], [a]), ctx);
    expect(html).toContain(`<figure class="sphs-figure sphs-figure--mw-medium"><img class="sphs-img sphs-img--cover sphs-img--r-16-9" src="data:image/png;base64,${PNG_1PX}" alt="&quot;&gt;&lt;img src=x onerror=alert(1)&gt;" width="800" height="450" decoding="async"><figcaption>&quot;`);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(html).not.toContain('Content-Security-Policy');
    const cleanHtml = renderPage(page([img(a.id, { alt: 'Team photo', aspect: '16:9', maxWidth: 'medium' })], [a]), ctx);
    expect(scanExport(cleanHtml)).toMatchObject({ cspMetaPresent: false, embeddedImageCount: 1, scriptCount: 0, resourceReferenceCount: 0 });
  });
  it('emits no CSP meta with or without images, in both profiles, and reports csp: null (D-051)', async () => {
    const noImg = page([]);
    const noImgHtml = renderPage(noImg, ctx);
    expect(noImgHtml).not.toContain('Content-Security-Policy');
    expect(scanExport(noImgHtml).cspMetaPresent).toBe(false);
    expect(validateHtml(noImgHtml, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);

    const a = asset('1', JPEG_1PX);
    const withImg = page([img(a.id)], [a]);
    const report = await createTenantTestExport(withImg, ctx);
    expect(ValidationReportSchema.safeParse(report.report).success).toBe(true);
    expect(report.report.html.csp).toBeNull();
    expect(report.report.html.cspOmittedReason).toBe(CSP_OMITTED_REASON);
    expect(report.report.validation.errorCount).toBe(0);

    const interactiveNoImg = { ...noImg, page: { ...noImg.page, exportProfile: 'interactive-safe' as const } };
    expect(renderPage(interactiveNoImg, ctx)).not.toContain('Content-Security-Policy');
  });
  it('legacy draft projects with image/webp load without crashing, block export with asset-unsupported-format, and never emit data:image/webp', () => {
    const webp = asset('1', WEBP_1PX, { label: 'legacy.webp' });
    const draft = page([img(webp.id)], [webp]);
    const loaded = parseProject(JSON.parse(JSON.stringify(draft)));
    expect(loaded.ok).toBe(true);
    if (!loaded.ok) return;
    const issues = validateProject(loaded.project);
    const err = issues.find((i) => i.code === 'asset-unsupported-format');
    expect(err?.severity).toBe('error');
    expect(err?.message).toContain('WebP');
    expect(err?.message).toContain('SharePoint Online');
    const html = renderPage(loaded.project, ctx);
    expect(html).not.toContain('data:image/webp');
  });
  it('decorative images have empty alt; missing images and missing alt are errors; the editor shows a placeholder', () => {
    const a = asset('1');
    expect(renderPage(page([img(a.id, { decorative: true, alt: 'ignored', caption: 'ignored' })], [a]), ctx)).toMatch(/alt="" width/);
    const missing = page([img('')]);
    expect(validateProject(missing).map((i) => i.code)).toContain('image-asset-missing');
    expect(renderPage(missing, ctx)).not.toContain('<img');
    expect(renderPage(missing, undefined, { target: 'editor', previews: {}, connected: [] })).toContain('data-sphs-editor-only');
    expect(validateProject(page([img(a.id, { alt: ' ' })], [a])).map((i) => i.code)).toContain('image-alt');
  });
});

describe('image backgrounds', () => {
  const hero = (extra: Partial<Extract<Component, { type: 'hero' }>>): Component => ({ id: 'hero', type: 'hero', title: 'Welcome', level: 2, cta: [{ text: 'Go', href: '/a' }], background: 'image', align: 'left', ...extra });
  it('hero picks the dark scrim for dark or unmeasured images and the light scrim for light ones; overrides win', () => {
    const dark = asset('1', PNG_1PX, { luminance: 0.2 });
    const light = asset('2', PNG_1PX, { luminance: 0.85 });
    expect(renderPage(page([hero({ assetId: dark.id })], [dark]), ctx)).toContain(`sphs-hero sphs-hero--image sphs-imgbg sphs-imgbg--dark sphs-bg-${dark.id}`);
    expect(renderPage(page([hero({ assetId: light.id })], [light]), ctx)).toContain('sphs-imgbg--light');
    expect(renderPage(page([hero({ assetId: light.id, overlay: 'dark' })], [light]), ctx)).toContain('sphs-imgbg--dark');
  });
  it('a background image is emitted once as a CSS class, even when used by a hero and a section', () => {
    const a = asset('1');
    const section: Component = { id: 's', type: 'section', title: 'S', layout: 'stack', gap: 'normal', maxWidth: 'medium', align: 'left', background: 'image', border: 'none', padding: 'normal', backgroundAssetId: a.id, children: [{ id: 't', type: 'text', text: 'x' }] };
    const html = renderPage(page([hero({ assetId: a.id }), section], [a]), ctx);
    expect(html.split(`.sphs-bg-${a.id}{background-image:url("data:image/png;base64,`).length - 1).toBe(1);
    expect(html).toMatch(new RegExp(`<section class="sphs-section [^"]*sphs-section--bg-image[^"]* sphs-imgbg sphs-imgbg--light sphs-bg-${a.id}"`));
    expect(html).toMatch(/\.sphs-imgbg--dark\{background-color:#2b2b2b;color:#fff\}/);
    expect(scanExport(html)).toMatchObject({ resourceReferenceCount: 0, embeddedImageCount: 1, scriptCount: 0 });
  });
  it('a missing background image falls back to the gradient and is an error', () => {
    const p = page([hero({ assetId: undefined })]);
    expect(renderPage(p, ctx)).toContain('sphs-hero--gradient');
    expect(validateProject(p).map((i) => i.code)).toContain('hero-image-missing');
  });
});

describe('budget: encoded bytes, per usage (D-044)', () => {
  it('counts each <img> usage and each background once; reports unused images', () => {
    const a = asset('1');
    const b = asset('2');
    const unused = asset('3');
    const p = page([img(a.id), img(a.id), { id: 'hero', type: 'hero', title: 'H', level: 2, cta: [], background: 'image', align: 'left', assetId: b.id }], [a, b, unused]);
    const budget = assetBudget(p);
    const uri = `data:image/png;base64,${PNG_1PX}`.length;
    expect(budget.entries.find((e) => e.id === a.id)).toMatchObject({ imageUses: 2, background: false, embeddedBytes: 2 * uri });
    expect(budget.entries.find((e) => e.id === b.id)).toMatchObject({ imageUses: 0, background: true, embeddedBytes: uri });
    expect(budget.unused.map((e) => e.id)).toEqual([unused.id]);
    const html = renderPage(p, ctx);
    expect(scanExport(html)).toMatchObject({ embeddedImageCount: 3, embeddedImageBytes: 3 * uri, resourceReferenceCount: 0 });
    expect(validateProject(p).map((i) => i.code)).toContain('asset-unused');
    const r = computeExportReadiness(p, html, validateProject(p));
    expect(r.sizeBreakdown).toMatchObject({ embeddedImageCount: 3, embeddedImageBytes: 3 * uri, unusedImageCount: 1, textAndMarkupBytes: r.htmlBytes - 3 * uri });
  });
  it('warns over 300 KB per image and 2.5 MB in total, and blocks over 5 MB in total', () => {
    const big = asset('1', pngOfSize(400 * 1024));
    expect(validateProject(page([img(big.id)], [big])).map((i) => `${i.severity}:${i.code}`)).toContain('warning:asset-large');
    const three = page([img(big.id), img(big.id), img(big.id), img(big.id), img(big.id), img(big.id), img(big.id)], [big]);
    expect(validateProject(three).map((i) => `${i.severity}:${i.code}`)).toContain('warning:asset-budget-warning');
    const many = Array.from({ length: 6 }, (_, i) => asset(String(i + 1), pngOfSize(950 * 1024)));
    const over = page(many.map((m) => img(m.id)), many);
    expect(validateProject(over).map((i) => `${i.severity}:${i.code}`)).toContain('error:asset-budget');
  });
});

describe('export validator and scanExport with images (D-043, D-046)', () => {
  const shell = (bodyHtml: string, css = '', withCsp = false) =>
    `<!doctype html><html lang="en"><head><meta charset="utf-8">${withCsp ? `<meta http-equiv="Content-Security-Policy" content="${LEGACY_CSP}">` : ''}<title>t</title><style>${css}</style></head><body><main>${bodyHtml}</main></body></html>`;
  it.each([
    ['svg data URI in <img>', shell('<img src="data:image/svg+xml;base64,PHN2Zz4=" alt="x">')],
    ['webp data URI in <img>', shell(`<img src="data:image/webp;base64,${WEBP_1PX}" alt="x">`, '', false)],
    ['webp data URI in CSS', shell('', `.x{background:url("data:image/webp;base64,${WEBP_1PX}")}`, false)],
    ['html data URI', shell('<img src="data:text/html;base64,PGI+" alt="x">')],
    ['non-base64 image', shell('<img src="data:image/png,abc" alt="x">')],
    ['svg data URI in CSS', shell('', '.x{background:url("data:image/svg+xml;utf8,<svg/>")}')],
    ['data URI link', shell('<a href="data:text/html,hi">x</a>')],
  ])('rejects %s', (_, html) => {
    expect(validateHtml(html, { profile: 'static-safe' }).map((i) => i.code)).toContain('data-uri-type');
  });
  it('detects real inline handlers but not escaped author text inside attribute values', () => {
    expect(validateHtml(shell('<img src="data:image/png;base64,'+PNG_1PX+'" alt="x onerror=alert(1)">')).map((i) => i.code)).not.toContain('inline-handler');
    expect(validateHtml(shell('<img src="data:image/png;base64,'+PNG_1PX+'" alt="x" onerror="alert(1)">')).map((i) => i.code)).toContain('inline-handler');
    expect(validateHtml(shell('<p onclick=alert(1)>x</p>')).map((i) => i.code)).toContain('inline-handler');
    expect(validateHtml(shell('<img alt="x"onerror=alert(1) src="data:image/png;base64,'+PNG_1PX+'">')).map((i) => i.code)).toContain('inline-handler');
    expect(validateHtml(shell('<svg/onload=alert(1)>')).map((i) => i.code)).toContain('inline-handler');
  });
  it('rejects images that are not embedded by Studio and still counts external references', () => {
    const html = shell('<img src="/sites/a/logo.png" alt="x">');
    expect(validateHtml(html, { profile: 'static-safe' }).map((i) => i.code)).toContain('image-source');
    expect(scanExport(html)).toMatchObject({ resourceReferenceCount: 1, embeddedImageCount: 0 });
    expect(scanExport(shell('', '.x{background:url(https://evil.example/a.png)}')).resourceReferenceCount).toBe(1);
  });
  it('accepts allow-listed PNG/JPEG images without CSP meta, rejects any CSP meta (D-051), and warns above 8 MB of HTML', () => {
    const ok = shell(`<img src="data:image/png;base64,${PNG_1PX}" alt="x">`, `.b{background-image:url("data:image/jpeg;base64,${JPEG_1PX}")}`, false);
    expect(validateHtml(ok, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(scanExport(ok)).toMatchObject({ resourceReferenceCount: 0, embeddedImageCount: 2, cspMetaPresent: false });
    const withCsp = shell(`<img src="data:image/png;base64,${PNG_1PX}" alt="x">`, `.b{background-image:url("data:image/jpeg;base64,${JPEG_1PX}")}`, true);
    expect(validateHtml(withCsp, { profile: 'static-safe' }).map((i) => i.code)).toContain('csp-meta-present');
    expect(validateHtml(shell('<p>x</p>', '', true), { profile: 'static-safe' }).map((i) => i.code)).toContain('csp-meta-present');
    const huge = shell(`<p>${'x'.repeat(8.2 * 1024 * 1024)}</p>`);
    expect(validateHtml(huge).map((i) => `${i.severity}:${i.code}`)).toContain('warning:size-warning');
  });
});
