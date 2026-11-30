import { describe, expect, it } from 'vitest';
import type { DataChartComponent } from '../src/core/data/binding';
import type { DataSource } from '../src/core/data/types';
import { renderPage } from '../src/core/export/render';
import { computeExportReadiness } from '../src/core/exportReadiness';
import { emptyProject, parseProject, type Project } from '../src/core/project';
import { TEMPLATE_CATALOG, buildTemplateProject } from '../src/core/templates/catalog';
import { validateHtml, validateProject } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

describe('Security / adversarial v0.5 audit (TP-020)', () => {
  it('escapes hostile text in Section titles, Timeline steps, and Chart descriptions even if schema validation was bypassed', () => {
    const p: Project = {
      ...emptyProject(),
      page: {
        ...emptyProject().page,
        components: [
          {
            id: 'sec1',
            type: 'section',
            title: '"><script>alert(1)</script>',
            layout: 'container',
            gap: 'normal',
            maxWidth: 'medium',
            align: 'left',
            background: 'none',
            border: 'none',
            padding: 'normal',
            children: [
              {
                id: 'tl1',
                type: 'timeline',
                caption: '<img src=x onerror=alert(2)>',
                steps: [
                  {
                    title: '"><svg onload=alert(3)>',
                    status: 'in-progress',
                    date: '<b>today</b>',
                    description: 'javascript:alert(4)',
                  },
                ],
              },
            ],
          },
        ],
      },
    };
    const html = renderPage(p);
    expect(html).not.toContain('<script');
    expect(html).not.toContain('<img');
    expect(html).not.toContain('<svg');
    expect(html).not.toContain('<b>today</b>');
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('rejects unsafe section layout/palette/maxCategories values in schema parsing', () => {
    const base = emptyProject();
    const badSection = { ...base, page: { ...base.page, components: [{ id: 's', type: 'section', layout: 'x" onclick="alert(1)', children: [] }] } };
    expect(parseProject(badSection).ok).toBe(false);

    const badChart = {
      ...base,
      page: {
        ...base.page,
        components: [
          {
            id: 'c',
            type: 'dataChart',
            caption: 'C',
            chart: { kind: 'bar', groupBy: 'Title', agg: 'count', maxCategories: 99, palette: 'evil' },
            showTable: true,
            emptyText: 'No',
            binding: { dataSourceId: 'd', fields: ['Title'], filters: [], sorts: [], mode: 'design-preview' },
          },
        ],
      },
    };
    expect(parseProject(badChart).ok).toBe(false);
  });

  it('ensures all templates contain zero real tenant identifiers, secrets, or unconfirmed live scripts', () => {
    for (const t of TEMPLATE_CATALOG) {
      const p = buildTemplateProject(t.id);
      const json = JSON.stringify(p);
      expect(json.replace(/con\*\*\*\.sharepoint\.com/gi, '')).not.toMatch(/sharepoint\.com\/sites\/(?!REPLACE-WITH)/i);
      expect(json).not.toMatch(/\.onmicrosoft\.com|Bearer |eyJ[A-Za-z0-9]/);
      const html = renderPage(p);
      expect(html).not.toMatch(/sharepoint\.com|<script|127\.0\.0\.1|chrome-extension|localhost|fetch\(/i);
    }
  });

  it('computes ExportReadiness accurately when Chart uses unapproved field in Live mode', () => {
    const schema = listSchema([field('Title', 'text'), field('Secret', 'text')]);
    const ds: DataSource = {
      id: 'ds1',
      displayName: 'List',
      kind: 'sharepoint-list',
      connection: { connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'con***/sites/X', listTitle: 'List' },
      schema,
      fieldSettings: { Title: { include: true }, Secret: { include: false } },
      acceptedSuggestionIds: [],
      rejectedSuggestionIds: [],
      live: { kind: 'sharepoint-list-livedata', webUrl: 'https://contoso.sharepoint.com/sites/X', listId: '11111111-2222-4333-8444-555555555555', acknowledgedExperimental: true },
    };
    const chart: DataChartComponent = {
      id: 'c1',
      type: 'dataChart',
      caption: 'By secret',
      description: 'Should be blocked',
      chart: { kind: 'bar', groupBy: 'Secret', agg: 'count' },
      showTable: true,
      emptyText: 'Empty',
      binding: { dataSourceId: 'ds1', fields: ['Secret'], filters: [], sorts: [], mode: 'live' },
    };
    const p: Project = { ...emptyProject(), page: { ...emptyProject().page, exportProfile: 'interactive-safe', dataSources: [ds], components: [chart] } };
    const html = renderPage(p, undefined, undefined, { listLive: true });
    const issues = [...validateProject(p, { listLiveEnabled: true }), ...validateHtml(html, { profile: 'interactive-safe' })];
    const r = computeExportReadiness(p, html, issues, { listLiveEnabled: true });
    expect(r.status).toBe('blocked');
    expect(r.dataAtRest.sourceIdentifiersEmbedded).toBe(false);
    expect(r.dataAtRest.rowsEmbeddedInHtml).toBe(0);
  });
});
