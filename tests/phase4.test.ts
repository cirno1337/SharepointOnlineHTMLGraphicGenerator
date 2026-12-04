import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { emptyProject, flattenComponents, parseProject, type Project } from '../src/core/project';
import { buildTemplateProject, TEMPLATE_CATALOG } from '../src/core/templates/catalog';
import { buildSectionPreset, SECTION_PRESETS } from '../src/core/templates/presets';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';

const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.6.0+test' };
const h1Count = (p: Project) => flattenComponents(p.page.components).filter((c) => (c.type === 'heading' || c.type === 'hero') && c.level === 1).length;

describe('section presets (Phase 4)', () => {
  it('offers the six requested blocks', () => {
    expect(SECTION_PRESETS.map((p) => p.name)).toEqual(['Hero banner + CTA', 'KPI summary row', 'Quick links grid', 'FAQ accordion', '2:1 highlight split', 'Milestone timeline']);
  });
  it.each(SECTION_PRESETS.map((p) => p.id))('"%s" is valid on its own and on a page that already has an h1, never adding a second h1', (id) => {
    const base = emptyProject();
    const withH1: Project = { ...base, page: { ...base.page, components: [...base.page.components, ...buildSectionPreset(id, { hasH1: true })] } };
    expect(h1Count(withH1)).toBe(1);
    expect(validateProject(withH1).filter((i) => i.severity === 'error' || i.code === 'multi-h1' || i.code === 'heading-skip')).toEqual([]);
    const html = renderPage(withH1, ctx);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(scanExport(html)).toMatchObject({ scriptCount: 0, resourceReferenceCount: 0 });
    const r = parseProject(JSON.parse(JSON.stringify(withH1)));
    expect(r.ok).toBe(true);
  });
  it('creates fresh ids each time', () => {
    const a = buildSectionPreset('kpi-row', { hasH1: true });
    const b = buildSectionPreset('kpi-row', { hasH1: true });
    expect(a[0]?.id).not.toBe(b[0]?.id);
  });
});

describe('upgraded templates (Phase 4)', () => {
  it('includes the Team / Department Hub', () => {
    expect(TEMPLATE_CATALOG.find((t) => t.id === 'team-hub')).toMatchObject({ name: 'Team / Department Hub', category: 'Portal' });
  });
  it.each(TEMPLATE_CATALOG.map((t) => t.id))('"%s" has exactly one h1, no heading warnings and no validation errors', (id) => {
    const p = buildTemplateProject(id);
    expect(h1Count(p)).toBe(1);
    const issues = validateProject(p);
    expect(issues.filter((i) => i.severity === 'error')).toEqual([]);
    expect(issues.filter((i) => ['multi-h1', 'no-h1', 'heading-skip', 'icon-unknown', 'theme-contrast-adjusted'].includes(i.code))).toEqual([]);
  });
  it('every template except the Compatibility Baseline uses a v0.6 theme and v0.6 components', () => {
    for (const t of TEMPLATE_CATALOG.filter((x) => x.id !== 'compatibility-baseline')) {
      const p = buildTemplateProject(t.id);
      expect(p.page.theme?.preset, t.id).toBeDefined();
      expect(p.page.theme?.preset, t.id).not.toBe('classic');
      expect(flattenComponents(p.page.components).some((c) => c.type === 'hero'), t.id).toBe(true);
    }
    const hub = flattenComponents(buildTemplateProject('team-hub').page.components).map((c) => c.type);
    expect(hub).toEqual(expect.arrayContaining(['hero', 'kpi', 'linkCards', 'accordion', 'timeline', 'callout']));
  });
  it('the SharePoint Compatibility Baseline is unchanged from v0.5 (frozen fixture) and stays classic', () => {
    const frozen = JSON.parse(readFileSync('tests/fixtures/projects/v05-template-compatibility-baseline.json', 'utf8'));
    expect(JSON.parse(JSON.stringify(buildTemplateProject('compatibility-baseline')))).toEqual(frozen);
    expect(buildTemplateProject('compatibility-baseline').page.theme).toBeUndefined();
  });
});
