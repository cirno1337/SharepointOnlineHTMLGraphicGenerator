import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { ICON_NOTICE, renderPage, STATIC_CSP } from '../src/core/export/render';
import { ICON_NAMES, isIconName, renderIcon } from '../src/core/icons/catalog';
import { LUCIDE_ICONS, LUCIDE_VERSION } from '../src/core/icons/lucide.generated';
import { newComponent, parseProject, type Component, type Project } from '../src/core/project';
import { THEME_PRESETS } from '../src/core/theme/schema';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';
import { visualShowcase } from './visualFixtures';

const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+test' };
const XSS = '"><img src=x onerror=alert(1)><script>alert(1)</script>';
const page = (components: Component[], theme?: Project['page']['theme']): Project => ({
  schemaVersion: 1,
  name: 't',
  page: { title: 'T', lang: 'en', accent: '#0f6cbd', ...(theme ? { theme } : {}), exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
});
const body = (html: string) => /<main>([\s\S]*)<\/main>/.exec(html)?.[1] ?? '';
const css = (html: string) => /<style>([\s\S]*?)<\/style>/.exec(html)?.[1] ?? '';

describe('Lucide icon catalog (D-041)', () => {
  it('ships a curated subset of 60-80 icons from a pinned lucide-static version', () => {
    expect(ICON_NAMES.length).toBeGreaterThanOrEqual(60);
    expect(ICON_NAMES.length).toBeLessThanOrEqual(80);
    expect(LUCIDE_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(readFileSync('THIRD_PARTY_NOTICES.md', 'utf8')).toMatch(/Lucide[\s\S]*ISC License[\s\S]*Copyright \(c\) 2013-present Cole Bemis/);
  });
  it('contains geometry only (allow-listed elements and attributes)', () => {
    const allowed: Record<string, string[]> = { path: ['d'], circle: ['cx', 'cy', 'r'], ellipse: ['cx', 'cy', 'rx', 'ry'], rect: ['x', 'y', 'width', 'height', 'rx', 'ry'], line: ['x1', 'y1', 'x2', 'y2'], polyline: ['points'], polygon: ['points'] };
    for (const [name, nodes] of Object.entries(LUCIDE_ICONS)) {
      expect(name).toMatch(/^[a-z0-9-]+$/);
      for (const [tag, attrs] of nodes) {
        expect(Object.keys(allowed), name).toContain(tag);
        for (const [k, v] of Object.entries(attrs)) {
          expect([...(allowed[tag] ?? []), 'fill'], `${name} ${tag}.${k}`).toContain(k);
          expect(v, `${name} ${tag}.${k}`).toMatch(k === 'fill' ? /^currentColor$/ : /^[MmLlHhVvCcSsQqTtAaZz0-9.,\s-]+$/);
        }
      }
    }
  });
  it('renders one fixed SVG template with Lucide stroke attributes, decorative unless labelled', () => {
    const svg = renderIcon('calendar');
    expect(svg).toMatch(/^<svg class="sphs-icon" viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true" focusable="false">/);
    expect(svg).not.toMatch(/<use|xlink|<style|<script|\son[a-z]+=|href=|id=/i);
    expect(renderIcon('calendar', { label: XSS })).toContain('aria-label="&quot;&gt;&lt;img');
    expect(renderIcon('not-an-icon')).toBe('');
    expect(renderIcon(XSS)).toBe('');
    expect(isIconName('__proto__')).toBe(false);
    expect(isIconName('constructor')).toBe(false);
  });
});

describe('schema: backward compatible, hostile values dropped', () => {
  it('legacy KPI and callout objects gain no new keys', () => {
    const r = parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [{ id: 'k', type: 'kpi', label: 'L', value: '1' }, { id: 'c', type: 'callout', tone: 'info', text: 'T' }] } });
    if (!r.ok) throw new Error(r.error);
    const [k, c] = r.project.page.components;
    expect(Object.keys(k ?? {}).sort()).toEqual(['id', 'label', 'prefix', 'suffix', 'type', 'value']);
    expect(Object.keys(c ?? {}).sort()).toEqual(['id', 'text', 'tone', 'type']);
  });
  it('a malformed icon value or trend is dropped instead of failing the load; a well-formed unknown icon is a validation error', () => {
    const r = parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [{ id: 'h', type: 'heading', level: 1, text: 'T' }, { id: 'k', type: 'kpi', label: 'L', value: '1', icon: XSS, trend: 'sideways', progress: 'lots' }, { id: 'c', type: 'callout', tone: 'info', text: 'T', icon: 'rocket-ship' }] } });
    if (!r.ok) throw new Error(r.error);
    const k = r.project.page.components[1] as Extract<Component, { type: 'kpi' }>;
    expect(k.icon).toBeUndefined();
    expect(k.trend).toBeUndefined();
    expect(k.progress).toBeUndefined();
    expect(validateProject(r.project).filter((i) => i.code === 'icon-unknown').map((i) => i.componentId)).toEqual(['c']);
    expect(renderPage(r.project, ctx)).not.toContain('rocket-ship');
  });
  it('limits: at most 2 hero buttons, 12 link cards, 20 accordion items; unsafe hrefs rejected by the schema', () => {
    const hero = { id: 'h', type: 'hero', title: 'T', cta: [1, 2, 3].map((i) => ({ text: `b${i}`, href: '/a' })) };
    expect(parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [hero] } }).ok).toBe(false);
    const cards = { id: 'l', type: 'linkCards', items: Array.from({ length: 13 }, (_, i) => ({ title: `t${i}`, href: '/a' })) };
    expect(parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [cards] } }).ok).toBe(false);
    const acc = { id: 'a', type: 'accordion', items: Array.from({ length: 21 }, (_, i) => ({ summary: `q${i}` })) };
    expect(parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [acc] } }).ok).toBe(false);
    for (const href of ['javascript:alert(1)', 'data:text/html,x', '//evil.example', 'http://x.example']) {
      expect(parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [{ id: 'l', type: 'linkCards', items: [{ title: 't', href }] }] } }).ok, href).toBe(false);
      expect(parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [{ id: 'h', type: 'hero', title: 'T', cta: [{ text: 't', href }] }] } }).ok, href).toBe(false);
    }
  });
  it('new components round-trip and the editor defaults are valid', () => {
    const p = page([newComponent('hero'), newComponent('linkCards'), newComponent('accordion')]);
    const r = parseProject(JSON.parse(JSON.stringify(p)));
    expect(r.ok).toBe(true);
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
  });
});

describe('Hero', () => {
  it('renders the page heading, primary and secondary buttons, and escapes every text', () => {
    const p = page([{ id: 'h', type: 'hero', title: XSS, level: 1, eyebrow: XSS, subtitle: XSS, cta: [{ text: XSS, href: '/sites/a' }, { text: 'Second', href: 'https://example.com/x' }], background: 'gradient', align: 'center', icon: 'rocket' }]);
    const html = renderPage(p, ctx);
    const b = body(html);
    expect(b).toContain('<h1 class="sphs-hero__title" id="sphs-h-t">&quot;&gt;&lt;img');
    expect(b).toMatch(/<a class="sphs-btn sphs-btn--primary" href="\/sites\/a"[^>]*>&quot;/);
    expect(b).toMatch(/<a class="sphs-btn sphs-btn--secondary" href="https:\/\/example.com\/x"/);
    expect(b).not.toMatch(/<img|<script/);
    expect(b).toContain('sphs-hero--gradient sphs-hero--center');
    expect(scanExport(html)).toMatchObject({ scriptCount: 0, resourceReferenceCount: 0, inlineHandlerCount: 0 });
  });
  it('counts as the page h1 for heading validation', () => {
    const only = page([{ ...(newComponent('hero') as Extract<Component, { type: 'hero' }>), title: 'Hub' }]);
    expect(validateProject(only).some((i) => i.code === 'no-h1')).toBe(false);
    const two = page([newComponent('hero'), { id: 'h1', type: 'heading', level: 1, text: 'Another' }]);
    expect(validateProject(two).some((i) => i.code === 'multi-h1')).toBe(true);
    const empty = page([{ ...(newComponent('hero') as Extract<Component, { type: 'hero' }>), title: ' ', cta: [{ text: '', href: '/a' }] }]);
    expect(validateProject(empty).map((i) => i.code)).toEqual(expect.arrayContaining(['hero-title', 'hero-cta-text']));
  });
});

describe('Link Cards', () => {
  it('renders each card as one link with escaped text, marks external links for screen readers, and never links an unsafe href', () => {
    const p = page([{ id: 'h', type: 'heading', level: 1, text: 'T' }, { id: 'l', type: 'linkCards', title: 'Links', columns: '3', items: [{ title: XSS, description: XSS, href: '/sites/a', icon: 'book-open' }, { title: 'Ext', href: 'https://learn.microsoft.com/' }] }]);
    const html = renderPage(p, ctx);
    const b = body(html);
    expect(b).toContain('sphs-linkcards--c3');
    expect((b.match(/<a class="sphs-linkcard"/g) ?? []).length).toBe(2);
    expect(b).toContain('<span class="sphs-vh">(external site)</span>');
    expect(b).not.toMatch(/<img|<script/);
    expect(validateHtml(html, { profile: 'static-safe' }).some((i) => i.code === 'external-link' && i.severity === 'warning')).toBe(true);
    // defense in depth: a project object that bypassed the schema still never emits the link
    const bad = page([{ id: 'l', type: 'linkCards', columns: 'auto', items: [{ title: 'x', href: 'javascript:alert(1)' }] }]);
    expect(renderPage(bad, ctx)).not.toContain('javascript:');
    expect(validateProject(page([{ id: 'l', type: 'linkCards', columns: 'auto', items: [{ title: ' ', href: '/a' }] }])).some((i) => i.code === 'link-cards-title')).toBe(true);
  });
});

describe('Accordion', () => {
  it('uses native details/summary with no script and escaped content', () => {
    const p = page([{ id: 'h', type: 'heading', level: 1, text: 'T' }, { id: 'a', type: 'accordion', title: 'FAQ', items: [{ summary: XSS, body: XSS, open: true }, { summary: 'Q2' }] }]);
    const html = renderPage(p, ctx);
    const b = body(html);
    expect(b).toContain('<details class="sphs-accordion__item" open><summary class="sphs-accordion__summary">&quot;&gt;&lt;img');
    expect(b).toContain('<details class="sphs-accordion__item"><summary class="sphs-accordion__summary">Q2</summary></details>');
    expect(b).not.toMatch(/<img|<script/);
    expect(scanExport(html).scriptCount).toBe(0);
    expect(validateProject(page([{ id: 'a', type: 'accordion', items: [{ summary: '' }] }])).some((i) => i.code === 'accordion-summary')).toBe(true);
  });
});

describe('KPI and callout extras', () => {
  it('a legacy KPI keeps its exact v0.5 markup', () => {
    const b = body(renderPage(page([{ id: 'k', type: 'kpi', label: 'L', value: '1', prefix: '$', suffix: 'k' }]), ctx));
    expect(b.trim()).toBe('<div class="sphs-kpi"><span class="sphs-kpi__label">L</span><strong class="sphs-kpi__value">$1k</strong></div>');
  });
  it('trend and progress always carry visible text (never colour only)', () => {
    const b = body(renderPage(page([{ id: 'k', type: 'kpi', label: 'L', value: '1', prefix: '', suffix: '', trend: 'up', progress: 63, badge: XSS, icon: 'target' }]), ctx));
    expect(b).toContain('sphs-kpi__trend--up');
    expect(b).toContain('<span>Up</span>');
    expect(b).toContain('sphs-p-65');
    expect(b).toContain('63% complete');
    expect(b).toContain('&quot;&gt;&lt;img');
    expect(b).toMatch(/<span class="sphs-kpi__bar" aria-hidden="true">/);
  });
  it('callouts with a title or icon get a hidden tone prefix; new tones add CSS only when used', () => {
    const plain = renderPage(page([{ id: 'c', type: 'callout', tone: 'info', text: 'x' }]), ctx);
    expect(css(plain)).not.toMatch(/sphs-callout--error|sphs-callout--rich|sphs-vh|sphs-hero|sphs-linkcard|sphs-accordion|columns-2-1/);
    const rich = renderPage(page([{ id: 'c', type: 'callout', tone: 'error', title: 'Heads up', text: 'x', icon: 'circle-x' }]), ctx);
    expect(body(rich)).toContain('<span class="sphs-vh">Error: </span>Heads up');
    expect(css(rich)).toContain('.sphs-callout--error{border-left-color:');
  });
});

describe('asymmetric section layouts', () => {
  it('2:1 and 1:2 add their grid rules only when used and stack on narrow screens', () => {
    const s = (layout: 'columns-2-1' | 'columns-1-2') => page([{ ...(newComponent('section') as Extract<Component, { type: 'section' }>), layout, children: [{ id: 'a', type: 'text', text: 'a' }] }]);
    const c21 = css(renderPage(s('columns-2-1'), ctx));
    expect(c21).toContain('.sphs-section--columns-2-1{grid-template-columns:minmax(0,2fr) minmax(0,1fr)}');
    expect(c21).toContain('.sphs-section--columns-2-1,.sphs-section--columns-1-2{align-items:start}');
    expect(c21).toContain('@media (max-width:44rem){.sphs-section--columns-2-1,.sphs-section--columns-1-2{grid-template-columns:minmax(0,1fr)}}');
    expect(body(renderPage(s('columns-1-2'), ctx))).toContain('sphs-section--columns-1-2');
  });
});

describe.each(THEME_PRESETS)('showcase page in the "%s" theme', (preset) => {
  it('is a valid Static Safe export: no script, no external resource, no unresolved token, CSP unchanged, icon notice present', () => {
    const p = visualShowcase({ preset });
    const html = renderPage(p, ctx);
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(scanExport(html)).toMatchObject({ scriptCount: 0, resourceReferenceCount: 0, inlineHandlerCount: 0, linkTagCount: 0 });
    expect(html).toContain(`content="${STATIC_CSP}"`);
    expect(css(html)).not.toMatch(/__[A-Z_]+__|url\(|@import|@font-face|color-mix|oklch/);
    expect(html).toContain(ICON_NOTICE);
  });
});

describe('Phase 1 review fixes (non-classic themes only)', () => {
  const html = (preset: (typeof THEME_PRESETS)[number]) => renderPage(visualShowcase({ preset }), ctx);
  it('accent strips are inset shadows over a 1px border (no tapered thick borders on rounded cards); KPI cards have no strip', () => {
    for (const p of ['fluent-light', 'warm', 'slate', 'teal', 'contrast'] as const) {
      const c = css(html(p));
      expect(c).toMatch(/\.sphs-kpi,\.sphs-callout[^{]*\{position:relative;overflow:hidden;border-left-width:1px;border-left-color:var\(--line\)\}/);
      expect(c).toMatch(/\.sphs-kpi::before,\.sphs-callout::before[^{]*\{content:"";position:absolute;inset:0 auto 0 0;width:4px;background:var\(--sphs-strip,transparent\)\}/);
      expect(c).not.toContain('inset 4px');
      expect(c).toContain('.sphs-section--columns-3>.sphs-kpi');
      expect(c).toContain('.sphs-callout{--sphs-strip:var(--accent)}');
      expect(c).not.toMatch(/\.sphs-kpi\{--sphs-strip/);
    }
    expect(css(renderPage(visualShowcase(), ctx))).not.toContain('--sphs-strip');
  });
  it('Fluent Light and Slate drop the h1 rule and tint the page canvas; Classic keeps both v0.5 rules', () => {
    for (const p of ['fluent-light', 'slate'] as const) {
      const c = css(html(p));
      expect(c).toContain('h1{border-bottom:0;padding-bottom:0}');
      expect(c).toMatch(/body\{background:#f[0-9a-f]{5}\}/);
    }
    const classic = css(renderPage(visualShowcase(), ctx));
    expect(classic).toContain('h1{font-size:2rem;border-bottom:4px solid var(--accent)');
    expect(classic).not.toContain('h1{border-bottom:0');
  });
  it('Warm pairs serif headings with a sans-serif body', () => {
    const c = css(html('warm'));
    expect(c).toMatch(/body\{margin:0;font-family:"Segoe UI Variable Text"/);
    expect(c).toMatch(/h1,h2,h3\{font-family:Charter/);
  });
});
