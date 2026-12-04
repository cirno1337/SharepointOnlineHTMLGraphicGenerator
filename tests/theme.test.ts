import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { renderPage, STATIC_CSP } from '../src/core/export/render';
import { emptyProject, parseProject, type Project } from '../src/core/project';
import { buildTemplateProject } from '../src/core/templates/catalog';
import { AA_NON_TEXT, AA_TEXT, contrastRatio, ensureContrast, luminance, mix, readableOn } from '../src/core/theme/contrast';
import { PRESETS } from '../src/core/theme/presets';
import { NEW_PROJECT_THEME, THEME_PRESETS, type Theme } from '../src/core/theme/schema';
import { resolveTheme } from '../src/core/theme/tokens';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';

const ACCENTS = ['#0f6cbd', '#ffcc00', '#00ff00', '#ffffff', '#000000', '#c239b3', '#5c2e91', '#a4262c', '#7fdbff', '#00666b'];
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+test' };

function withTheme(theme: Theme | undefined, accent = '#0f6cbd', base: Project = buildTemplateProject('technical-preview-demo')): Project {
  const page = { ...base.page, accent, ...(theme ? { theme } : {}) };
  if (!theme) delete page.theme;
  return { ...base, page };
}

describe('WCAG contrast maths', () => {
  it('matches known reference values', () => {
    expect(contrastRatio('#000000', '#ffffff')).toBeCloseTo(21, 5);
    expect(contrastRatio('#ffffff', '#ffffff')).toBeCloseTo(1, 5);
    expect(contrastRatio('#777777', '#ffffff')).toBeCloseTo(4.48, 2);
    expect(contrastRatio('#767676', '#ffffff')).toBeGreaterThanOrEqual(4.5);
    expect(contrastRatio('#fff', '#000')).toBeCloseTo(21, 5);
    expect(luminance('#ffffff')).toBeCloseTo(1, 5);
    expect(mix('#000000', '#ffffff', 0.5)).toBe('#808080');
    expect(readableOn('#0f6cbd')).toBe('#ffffff');
    expect(readableOn('#ffcc00')).toBe('#000000');
  });
  it('ensureContrast returns the input when it passes and the nearest passing colour otherwise', () => {
    expect(ensureContrast('#0f6cbd', ['#ffffff'], AA_TEXT)).toEqual({ color: '#0f6cbd', adjusted: false });
    const r = ensureContrast('#ffcc00', ['#ffffff', '#f5f5f5'], AA_TEXT);
    expect(r.adjusted).toBe(true);
    expect(contrastRatio(r.color, '#ffffff')).toBeGreaterThanOrEqual(AA_TEXT);
    expect(contrastRatio(r.color, '#f5f5f5')).toBeGreaterThanOrEqual(AA_TEXT);
    const dark = ensureContrast('#333333', ['#101010'], AA_TEXT);
    expect(contrastRatio(dark.color, '#101010')).toBeGreaterThanOrEqual(AA_TEXT);
  });
});

describe('theme schema and backward compatibility', () => {
  it('projects saved before v0.6 load without a theme (classic)', () => {
    const r = parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', components: [] } });
    expect(r.ok && r.project.page.theme).toBeUndefined();
  });
  it('new projects start with the modern fluent-light preset', () => {
    expect(NEW_PROJECT_THEME).toEqual({ preset: 'fluent-light' });
    expect(emptyProject().page.theme).toEqual({ preset: 'fluent-light' });
  });
  it('the SharePoint Compatibility Baseline template is not affected by the new default', () => {
    expect(buildTemplateProject('compatibility-baseline').page.theme).toBeUndefined();
  });
  it('round-trips a full theme', () => {
    const theme: Theme = { preset: 'warm', font: 'serif', headingFont: 'geometric', radius: 'large', surfaceStyle: 'flat', density: 'spacious', chartPalette: 'earth' };
    const r = parseProject(JSON.parse(JSON.stringify(withTheme(theme))));
    expect(r.ok && r.project.page.theme).toEqual(theme);
  });
  it('unknown or hostile theme values fall back instead of failing the load, and never reach the CSS', () => {
    const evil = '"};body{background:url(https://evil.example/x)}/*';
    const r = parseProject({ schemaVersion: 1, name: 'x', page: { title: 't', theme: { preset: 'neon-2030', font: evil, radius: 'huge', density: 7, chartPalette: evil }, components: [{ id: 'h', type: 'heading', level: 1, text: 'T' }] } });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.project.page.theme).toEqual({ preset: 'classic' });
    const html = renderPage(r.project, ctx);
    expect(html).not.toContain('evil');
    expect(scanExport(html).resourceReferenceCount).toBe(0);
  });
});

describe.each(THEME_PRESETS)('preset "%s"', (preset) => {
  it.each(ACCENTS)('with accent %s keeps every text pair at 4.5:1 and every UI colour at 3:1', (accent) => {
    const { tokens: t } = resolveTheme({ preset }, accent);
    const surfaces = [t.bg, t.canvas, t.surface, t.subtle, t.accentSoft];
    for (const s of surfaces) {
      expect(contrastRatio(t.ink, s), `ink on ${s}`).toBeGreaterThanOrEqual(AA_TEXT);
      expect(contrastRatio(t.muted, s), `muted on ${s}`).toBeGreaterThanOrEqual(AA_TEXT);
      expect(contrastRatio(t.link, s), `link on ${s}`).toBeGreaterThanOrEqual(AA_TEXT);
    }
    for (const s of [t.bg, t.surface, t.subtle]) expect(contrastRatio(t.focus, s), `focus on ${s}`).toBeGreaterThanOrEqual(AA_NON_TEXT);
    for (const s of [t.bg, t.surface]) expect(contrastRatio(t.control, s)).toBeGreaterThanOrEqual(AA_NON_TEXT);
    // status colours are also text (KPI trend): 4.5:1 on every card surface
    for (const c of [t.warning, t.success, t.danger]) for (const s of [t.bg, t.canvas, t.surface, t.subtle]) expect(contrastRatio(c, s), `${c} on ${s}`).toBeGreaterThanOrEqual(AA_TEXT);
    expect(contrastRatio(t.onAccent, t.accentEnd)).toBeGreaterThanOrEqual(AA_TEXT);
    expect(contrastRatio(t.onAccent, t.accent)).toBeGreaterThanOrEqual(AA_LARGE_TEXT_OR_BEST(t.accent));
  });

  it('exports valid Static Safe HTML: no script, no external resource, unchanged CSP, no unresolved token', () => {
    const p = withTheme({ preset });
    const html = renderPage(p, ctx);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
    expect(scanExport(html)).toMatchObject({ scriptCount: 0, resourceReferenceCount: 0, linkTagCount: 0, inlineHandlerCount: 0 });
    expect(html).toContain(`content="${STATIC_CSP}"`);
    const css = /<style>([\s\S]*?)<\/style>/.exec(html)?.[1] ?? '';
    expect(css).not.toMatch(/__[A-Z_]+__|url\(|@import|@font-face|color-mix|oklch|var\(--undefined/);
  });

  it('uses the preset font stack, radius and surfaces (non-classic presets change the look)', () => {
    const html = renderPage(withTheme({ preset }), ctx);
    if (preset === 'classic') {
      expect(html).toContain('font-family:"Segoe UI",system-ui,-apple-system,Arial,sans-serif');
      expect(html).not.toContain('h1,h2,h3{font-family');
    } else {
      expect(html).toContain('h1,h2,h3{font-family:');
      expect(html).toContain(`--ink:${resolveTheme({ preset }, '#0f6cbd').tokens.ink}`);
    }
  });
});

function AA_LARGE_TEXT_OR_BEST(accent: string): number {
  // black or white on any colour reaches at least ~4.58:1; text on accent fills is large/bold in v0.6 components
  return Math.min(4.5, Math.max(contrastRatio('#ffffff', accent), contrastRatio('#000000', accent)));
}

describe('theme overrides and chart palettes', () => {
  it('overrides apply on top of a preset', () => {
    const html = renderPage(withTheme({ preset: 'fluent-light', font: 'serif', headingFont: 'geometric', radius: 'none', density: 'compact', surfaceStyle: 'flat' }), ctx);
    expect(html).toContain('font-family:Charter');
    expect(html).toContain('h1,h2,h3{font-family:Avenir');
    expect(html).toContain('padding:1rem .75rem 2rem');
    expect(html).toMatch(/.sphs-kpi,[^{]*{border-color:transparent}/);
    expect(html).not.toContain('rgba(0,0,0,.08)');
  });
  it('classic with an override is no longer byte-identical but still uses v0.5 colours', () => {
    const html = renderPage(withTheme({ preset: 'classic', radius: 'large' }), ctx);
    expect(html).toContain('--ink:#1b1b1b');
    expect(html).toContain('border-radius:12px');
  });
  it('charts without their own palette follow the theme palette; an explicit palette wins', () => {
    const demo = buildTemplateProject('technical-preview-demo');
    const slate = renderPage(withTheme({ preset: 'slate' }, '#334e68', demo), ctx);
    const classic = renderPage(withTheme(undefined, '#0f6cbd', demo), ctx);
    const contrast = renderPage(withTheme({ preset: 'fluent-light', chartPalette: 'high-contrast' }, '#0f6cbd', demo), ctx);
    // ocean's first colour vs default's first colour
    expect(classic).toMatch(/data-sphs-data="chart"[\s\S]*<rect/);
    expect(classic).toContain('fill="#0f6cbd"');
    expect(classic).not.toContain('fill="#004578"');
    expect(slate).toContain('fill="#004578"');
    expect(contrast).toContain('fill="#000000"');
    expect(PRESETS.slate.chartPalette).toBe('ocean');
  });
});

describe('contrast guard reporting', () => {
  it('a light accent is darkened for links and focus and reported as a warning', () => {
    const p = withTheme({ preset: 'fluent-light' }, '#ffcc00');
    const r = resolveTheme(p.page.theme, p.page.accent);
    expect(r.adjustments.map((a) => a.token)).toEqual(expect.arrayContaining(['link', 'focus']));
    expect(validateProject(p).some((i) => i.code === 'theme-contrast-adjusted' && i.severity === 'warning')).toBe(true);
  });
  it('classic never reports adjustments (v0.5 colours are fixed)', () => {
    expect(resolveTheme(undefined, '#ffcc00').adjustments).toEqual([]);
    expect(validateProject(withTheme(undefined, '#ffcc00')).some((i) => i.code === 'theme-contrast-adjusted')).toBe(false);
  });
  it('classic presets colours pass AA on classic surfaces', () => {
    const t = resolveTheme(undefined, '#0f6cbd').tokens;
    for (const s of [t.bg, t.surface, t.subtle, t.accentSoft]) {
      expect(contrastRatio(t.ink, s)).toBeGreaterThanOrEqual(AA_TEXT);
      expect(contrastRatio(t.muted, s)).toBeGreaterThanOrEqual(AA_TEXT);
      expect(contrastRatio(t.link, s)).toBeGreaterThanOrEqual(AA_TEXT);
    }
  });
});

describe('theme / editor boundary', () => {
  const walk = (dir: string, out: string[] = []): string[] => {
    for (const n of readdirSync(dir)) {
      const p = join(dir, n);
      if (statSync(p).isDirectory()) walk(p, out);
      else if (/\.(ts|tsx)$/.test(n)) out.push(p);
    }
    return out;
  };
  it('no core module (exporter, theme, validator, templates) imports editor or React code', () => {
    for (const f of walk('src/core')) {
      const imports = [...readFileSync(f, 'utf8').matchAll(/from '([^']+)'/g)].map((m) => m[1] ?? '');
      for (const i of imports) {
        expect(i, `${f} imports ${i}`).not.toMatch(/(^|\/)editor(\/|$)|^react(-dom)?(\/|$)/);
      }
    }
  });
  it('theme modules are pure: no DOM, network or storage access', () => {
    for (const f of walk('src/core/theme')) {
      const src = readFileSync(f, 'utf8');
      for (const bad of ['document.', 'window.', 'fetch(', 'localStorage', 'XMLHttpRequest', 'import(']) expect(src, `${f} uses ${bad}`).not.toContain(bad);
    }
  });
});
