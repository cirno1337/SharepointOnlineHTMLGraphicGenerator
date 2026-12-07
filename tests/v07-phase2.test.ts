import { describe, expect, it } from 'vitest';
import { assetReferenceCount, replaceAsset } from '../src/core/assets/replace';
import type { Asset } from '../src/core/assets/schema';
import { isDataComponent } from '../src/core/data/binding';
import { applySourceRebind, planSourceRebind, stripTemplateMarkers, TEMPLATE_MARKERS } from '../src/core/data/rebind';
import { createDataSource } from '../src/core/data/source';
import { renderPage } from '../src/core/export/render';
import { assetBudget, IMAGE_FOCAL_CSS, SECTION_DARK_CSS } from '../src/core/export/renderImage';
import { emptyProject, flattenComponents, parseProject, type Component, type Project } from '../src/core/project';
import { normalizeListSchema } from '../src/core/sharepoint/native';
import { buildTemplateProject, TEMPLATE_CATALOG } from '../src/core/templates/catalog';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';
import { historyReducer, initHistory } from '../src/editor/state';
import { fixtureNativeSchema } from './dataFixtures';

const PNG_1PX = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const JPEG_1PX = '/9j/4AAQSkZJRgABAQAA';
const WEBP_1PX = 'UklGRiIAAABXRUJQVlA4IBYAAAAwAQCdASoBAAEADsD+JaQAA3AAAAAA';
const ctx = { exportedAt: '2026-12-07T09:00:00.000Z', studioBuild: '0.7.0+test' };
const XSS = '"><img src=x onerror=alert(1)>';

function asset(id: string, base64 = PNG_1PX, extra: Partial<Asset> = {}): Asset {
  const mime = base64.startsWith('UklGR') ? 'image/webp' : base64.startsWith('/9j/') ? 'image/jpeg' : 'image/png';
  return { id: `a_${id.padStart(16, '0')}`, mime, width: 800, height: 450, base64, ...extra };
}
type Hero = Extract<Component, { type: 'hero' }>;
type Section = Extract<Component, { type: 'section' }>;
const hero = (extra: Partial<Hero> = {}): Hero => ({ id: 'h1', type: 'hero', title: 'Welcome', level: 1, cta: [{ text: 'Start', href: '/sites/x/SitePages/a.aspx' }], background: 'surface', align: 'left', ...extra });
const section = (extra: Partial<Section> = {}, children: Section['children'] = []): Section => ({
  id: 's1',
  type: 'section',
  title: 'Area',
  layout: 'stack',
  gap: 'normal',
  maxWidth: 'medium',
  align: 'left',
  background: 'none',
  border: 'none',
  padding: 'normal',
  children,
  ...extra,
});
function page(components: Component[], assets: Asset[] = []): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, title: 'T', components, assets } };
}

describe('v0.7 replace image', () => {
  const A = asset('1');
  const B = asset('2', JPEG_1PX);
  const project = () =>
    page(
      [
        { id: 'i1', type: 'image', assetId: A.id, alt: 'x', aspect: 'auto', fit: 'cover', maxWidth: 'full' },
        hero({ background: 'image', assetId: A.id, layout: 'split', mediaAssetId: A.id, mediaAlt: 'Team' }),
        section({ background: 'image', backgroundAssetId: A.id }, [{ id: 'i2', type: 'image', assetId: A.id, alt: 'y', aspect: 'auto', fit: 'cover', maxWidth: 'full' }]),
      ],
      [A],
    );

  it('rewrites all four reference kinds and removes the old asset', () => {
    const p = project();
    expect(assetReferenceCount(p, A.id)).toBe(5);
    const next = replaceAsset(p, A.id, B);
    expect(assetReferenceCount(next, A.id)).toBe(0);
    expect(assetReferenceCount(next, B.id)).toBe(5);
    expect(next.page.assets?.map((a) => a.id)).toEqual([B.id]);
    const h = next.page.components[1] as Hero;
    expect([h.assetId, h.mediaAssetId]).toEqual([B.id, B.id]);
    expect((next.page.components[2] as Section).backgroundAssetId).toBe(B.id);
    expect(validateProject(next).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('is one undo step, a no-op for an unknown id, and never duplicates an existing asset', () => {
    let h = initHistory(project());
    h = historyReducer(h, { type: 'replace-asset', fromId: A.id, asset: B });
    expect(h.past).toHaveLength(1);
    h = historyReducer(h, { type: 'undo' });
    expect(assetReferenceCount(h.present, A.id)).toBe(5);
    const p = project();
    expect(replaceAsset(p, 'a_ffffffffffffffff', B)).toBe(p);
    const withB = { ...p, page: { ...p.page, assets: [A, B] } };
    expect(replaceAsset(withB, A.id, B).page.assets?.map((a) => a.id)).toEqual([B.id]);
  });

  it('converting a legacy WebP asset clears asset-unsupported-format', () => {
    const W = asset('3', WEBP_1PX, { label: 'legacy.webp' });
    const p = page([{ id: 'i1', type: 'image', assetId: W.id, alt: 'x', aspect: 'auto', fit: 'cover', maxWidth: 'full' }], [W]);
    expect(validateProject(p).map((i) => i.code)).toContain('asset-unsupported-format');
    const converted = replaceAsset(p, W.id, asset('4', JPEG_1PX, { label: 'legacy.webp' }));
    expect(validateProject(converted).map((i) => i.code)).not.toContain('asset-unsupported-format');
    expect(renderPage(converted, ctx)).toContain('src="data:image/jpeg;base64,');
  });
});

describe('v0.7 split hero', () => {
  const M = asset('5', JPEG_1PX, { width: 1200, height: 800 });

  it('renders text and an <img> side by side with escaped alt text, no script and no inline style', () => {
    const html = renderPage(page([hero({ layout: 'split', mediaAssetId: M.id, mediaAlt: XSS })], [M]), ctx);
    expect(html).toContain('class="sphs-hero sphs-hero--surface sphs-hero--left sphs-hero--split"');
    expect(html).toMatch(/<figure class="sphs-hero__media"><img class="sphs-hero__img" src="data:image\/jpeg;base64,[^"]+" alt="&quot;&gt;&lt;img src=x onerror=alert\(1\)&gt;" width="1200" height="800" decoding="async"><\/figure><\/section>/);
    expect(html).toContain('.sphs-hero--split{display:grid');
    expect(html).toContain('@media (max-width:40rem){.sphs-hero--split{grid-template-columns:minmax(0,1fr)');
    const scan = scanExport(html);
    expect(scan.scriptCount).toBe(0);
    expect(html).not.toMatch(/\sstyle="/);
    expect(html).not.toContain('Content-Security-Policy'); // image-bearing page (D-046)
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('decorative images get alt="", the image can sit on the start side, and the budget counts it', () => {
    const p = page([hero({ layout: 'split', mediaAssetId: M.id, mediaDecorative: true, mediaAlt: 'ignored', mediaSide: 'start' })], [M]);
    const html = renderPage(p, ctx);
    expect(html).toContain('sphs-hero--split sphs-hero--media-start');
    expect(html).toContain('alt="" width="1200"');
    expect(assetBudget(p).entries.map((e) => [e.id, e.imageUses])).toEqual([[M.id, 1]]);
  });

  it('without an image the hero stays byte-identical to the stacked hero and validation explains why', () => {
    const stacked = renderPage(page([hero()]), ctx);
    expect(renderPage(page([hero({ layout: 'split' })]), ctx)).toBe(stacked);
    expect(renderPage(page([hero({ layout: 'stacked', mediaAssetId: M.id })], [M]), ctx)).toBe(renderPage(page([hero()], [M]), ctx));
    expect(stacked).not.toContain('sphs-hero--split');
    expect(validateProject(page([hero({ layout: 'split' })])).map((i) => [i.code, i.severity])).toContainEqual(['hero-media-missing', 'warning']);
    expect(validateProject(page([hero({ layout: 'split', mediaAssetId: M.id })], [M])).map((i) => [i.code, i.severity])).toContainEqual(['hero-media-alt', 'error']);
    expect(validateProject(page([hero({ layout: 'split', mediaAssetId: M.id, mediaDecorative: true })], [M])).map((i) => i.code)).not.toContain('hero-media-alt');
  });

  it('old projects load unchanged and unknown layout values fall back safely', () => {
    const raw = JSON.parse(JSON.stringify(page([hero({ layout: 'mosaic' as never, mediaSide: 'top' as never })])));
    const r = parseProject(raw);
    expect(r.ok).toBe(true);
    if (r.ok) {
      const h = r.project.page.components[0] as Hero;
      expect(h.layout).toBeUndefined();
      expect(h.mediaSide).toBeUndefined();
    }
  });
});

describe('v0.7 section overlay and focal point', () => {
  const dark = asset('6', JPEG_1PX, { luminance: 0.2 });
  const light = asset('7', JPEG_1PX, { luminance: 0.9 });
  const kids: Section['children'] = [
    { id: 'hd', type: 'heading', level: 2, text: 'Inside' },
    { id: 'kp', type: 'kpi', label: 'Open', value: '3', prefix: '', suffix: '' },
  ];
  const render = (extra: Partial<Section>, a = dark) => renderPage(page([section({ background: 'image', backgroundAssetId: a.id, ...extra }, kids)], [a]), ctx);

  it('omitted fields keep the v0.6 output: light scrim, centred, no extra CSS', () => {
    const base = render({});
    expect(base).toContain(`sphs-imgbg sphs-imgbg--light sphs-bg-${dark.id}"`);
    expect(base).not.toContain('sphs-imgbg--f-');
    expect(base).not.toContain(IMAGE_FOCAL_CSS.slice(0, 30));
    expect(base).not.toContain('.sphs-section.sphs-imgbg--dark');
    expect(render({ overlay: 'light', focal: 'center' })).toBe(base);
  });

  it('dark and auto overlays, and top/bottom focal points, add classes and their CSS only when used', () => {
    const d = render({ overlay: 'dark', focal: 'top' });
    expect(d).toContain(`sphs-imgbg sphs-imgbg--dark sphs-bg-${dark.id} sphs-imgbg--f-top"`);
    expect(d).toContain('.sphs-imgbg--f-top{background-position:center top}');
    expect(d).toContain('.sphs-section.sphs-imgbg--dark{--muted:#e6e6e6}');
    expect(d).toContain('.sphs-section.sphs-imgbg--dark>* table{min-width:0}'); // short tables fit dark panels at 320 px
    expect(d).not.toMatch(/__[A-Z_]+__/); // every theme token resolved
    expect(SECTION_DARK_CSS).toContain('__INK__');
    expect(render({ overlay: 'auto' })).toContain('sphs-imgbg--dark');
    expect(render({ overlay: 'auto' }, light)).toContain(`sphs-imgbg--light sphs-bg-${light.id}"`);
    expect(render({ focal: 'bottom' })).toContain('sphs-imgbg--f-bottom');
    expect(scanExport(d).scriptCount).toBe(0);
    expect(d).not.toMatch(/\sstyle="/);
  });

  it('a section without an image ignores overlay and focal', () => {
    const plain = renderPage(page([section({}, kids)]), ctx);
    expect(renderPage(page([section({ overlay: 'dark', focal: 'top' }, kids)]), ctx)).toBe(plain);
  });
});

describe('v0.7 template labels after rebind (v0.5 P0, D-048)', () => {
  it('strips only the synthetic markers', () => {
    expect(stripTemplateMarkers('Q4 delivery portfolio (synthetic snapshot)')).toBe('Q4 delivery portfolio');
    expect(stripTemplateMarkers('List items (Synthetic)')).toBe('List items');
    expect(stripTemplateMarkers('Budget (synthetic data)')).toBe('Budget');
    expect(stripTemplateMarkers('My table (snapshot)')).toBe('My table (snapshot)');
    expect(stripTemplateMarkers('Synthetic list overview')).toBe('Synthetic list overview');
  });

  it('every "(synthetic …)" caption or label in the templates is covered by a marker', () => {
    for (const t of TEMPLATE_CATALOG) {
      for (const c of flattenComponents(buildTemplateProject(t.id).page.components)) {
        if (!isDataComponent(c)) continue;
        const label = c.type === 'dataKpi' ? c.label : c.caption;
        if (/\(synthetic/i.test(label)) expect(TEMPLATE_MARKERS.some((m) => m.test(label)), `${t.id}/${c.id}: ${label}`).toBe(true);
      }
    }
  });

  it('rebinding away from the synthetic source removes the marker; other captions are untouched', () => {
    const base = buildTemplateProject('technical-preview-demo');
    const target = createDataSource({ id: 'ds-real', schema: normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'edge session' }), connector: 'browser-bridge', profileAlias: 'edge session', siteAlias: 'con***/sites/P', listTitle: 'Issues', listServerRelativeUrl: '/sites/P/Lists/Issues', listId: fixtureNativeSchema().list.Id });
    const project = { ...base, page: { ...base.page, dataSources: [...base.page.dataSources, target] } };
    const before = flattenComponents(project.page.components).filter(isDataComponent);
    expect(before.some((c) => c.type !== 'dataKpi' && c.caption.includes('(synthetic snapshot)'))).toBe(true);
    const next = applySourceRebind(project, planSourceRebind(project, 'ds-demo-delivery', target));
    const after = flattenComponents(next.page.components).filter(isDataComponent);
    for (const c of after) expect(c.type === 'dataKpi' ? c.label : c.caption).not.toMatch(/\(synthetic/i);
    const tbl = after.find((c) => c.id === 'tp-tbl');
    expect(tbl && tbl.type === 'dataTable' ? tbl.caption : '').toBe('Q4 delivery portfolio');
    // captions without a marker keep their text
    for (const c of before) {
      const label = c.type === 'dataKpi' ? c.label : c.caption;
      if (/\(synthetic/i.test(label)) continue;
      const a = after.find((x) => x.id === c.id);
      expect(a && (a.type === 'dataKpi' ? a.label : a.caption)).toBe(label);
    }
  });
});
