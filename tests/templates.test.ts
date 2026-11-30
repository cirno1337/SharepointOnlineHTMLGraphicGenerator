import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { computeExportReadiness } from '../src/core/exportReadiness';
import { flattenComponents, parseProject } from '../src/core/project';
import { TEMPLATE_CATALOG, buildTemplateProject } from '../src/core/templates/catalog';
import { scanExport, validateHtml, validateProject } from '../src/core/validate';

describe('Technical Preview templates & demo (TP-011, TP-012)', () => {
  it('provides the Technical Preview demo plus the 5 polished TP-011 templates and baseline', () => {
    const ids = TEMPLATE_CATALOG.map((t) => t.id);
    expect(ids).toContain('technical-preview-demo');
    expect(ids).toContain('project-status');
    expect(ids).toContain('sharepoint-list-dashboard');
    expect(ids).toContain('power-platform-portal');
    expect(ids).toContain('employee-onboarding');
    expect(ids).toContain('troubleshooting-portal');
    expect(ids).toContain('compatibility-baseline');
  });

  it.each(TEMPLATE_CATALOG.map((t) => t.id))('template "%s" round-trips cleanly, exports valid Static Safe HTML with 0 errors, and has no real tenant identifiers', (id) => {
    const project = buildTemplateProject(id);
    const parsed = parseProject(JSON.parse(JSON.stringify(project)));
    expect(parsed.ok).toBe(true);

    const html = renderPage(project, { exportedAt: '2026-11-30T10:00:00.000Z', studioBuild: '0.2.0+test' });
    const projIssues = validateProject(project);
    const htmlIssues = validateHtml(html, { profile: project.page.exportProfile });
    const allIssues = [...projIssues, ...htmlIssues];
    expect(allIssues.filter((i) => i.severity === 'error')).toEqual([]);
    expect(scanExport(html).scriptCount).toBe(0);
    expect(scanExport(html).resourceReferenceCount).toBe(0);
    expect(html).not.toMatch(/sharepoint\.com|\.onmicrosoft\.com|_api\//i);

    const readiness = computeExportReadiness(project, html, allIssues);
    expect(readiness.errorCount).toBe(0);
  });

  it('Technical Preview demo includes hero, KPI row, chart, table, cards, timeline, callout, and responsive sections', () => {
    const demo = buildTemplateProject('technical-preview-demo');
    const all = flattenComponents(demo.page.components);
    const types = new Set(all.map((c) => c.type));
    expect(types.has('section')).toBe(true);
    expect(types.has('heading')).toBe(true);
    expect(types.has('dataKpi')).toBe(true);
    expect(types.has('dataChart')).toBe(true);
    expect(types.has('dataTable')).toBe(true);
    expect(types.has('dataCards')).toBe(true);
    expect(types.has('timeline')).toBe(true);
    expect(types.has('callout')).toBe(true);
    expect(types.has('stamp')).toBe(true);
  });
});
