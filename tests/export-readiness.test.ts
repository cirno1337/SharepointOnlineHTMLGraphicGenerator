import { describe, expect, it } from 'vitest';
import type { DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { DataSource } from '../src/core/data/types';
import { CSP_OMITTED_REASON } from '../src/core/assets/schema';
import { computeExportReadiness } from '../src/core/exportReadiness';
import { renderPage, STATIC_CSP } from '../src/core/export/render';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { emptyProject, type Project } from '../src/core/project';
import { validateHtml, validateProject } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';

const schema = listSchema([field('Title', 'text'), field('Status', 'choice')]);
const source: DataSource = {
  id: 'src1',
  displayName: 'Issues',
  kind: 'sharepoint-list',
  connection: { connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'con***/sites/Synthetic', listTitle: 'Issues' },
  schema,
  fieldSettings: { Title: { include: true }, Status: { include: true } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true },
};

describe('computeExportReadiness (TP-005)', () => {
  it('reports Static Safe static-only project as ready with 0 embedded rows and no identifiers', () => {
    const p = emptyProject();
    const html = renderPage(p);
    const issues = [...validateProject(p), ...validateHtml(html, { profile: p.page.exportProfile })];
    const r = computeExportReadiness(p, html, issues);

    expect(r.status).toBe('ready');
    expect(r.errorCount).toBe(0);
    expect(r.exportProfile).toBe('static-safe');
    expect(r.experimentalFeatures).toEqual([]);
    expect(r.dataAtRest.rowsEmbeddedInHtml).toBe(0);
    expect(r.dataAtRest.rowsEmbeddedLabel).toBe('Rows embedded in HTML: 0');
    expect(r.dataAtRest.sourceIdentifiersEmbedded).toBe(false);
    expect(r.sharePointCompatibility.status).toBe('unverified-local-pass');
    expect(r.sharePointCompatibility.summary).not.toMatch(/production|verified in sharepoint/i);
    expect(r.sharePointCompatibility.cspSummary).toBe(STATIC_CSP);
  });

  it('reports omitted CSP summary when the page embeds images', () => {
    const base = emptyProject();
    const asset = { id: 'a_0000000000000001', mime: 'image/jpeg' as const, width: 100, height: 100, base64: '/9j/4AAQSkZJRgABAQAA', label: 'photo.jpg' };
    const p: Project = {
      ...base,
      page: {
        ...base.page,
        assets: [asset],
        components: [...base.page.components, { id: 'img1', type: 'image', assetId: asset.id, alt: 'Photo', aspect: 'auto', fit: 'cover', maxWidth: 'full' }],
      },
    };
    const html = renderPage(p);
    const issues = [...validateProject(p), ...validateHtml(html, { profile: 'static-safe' })];
    const r = computeExportReadiness(p, html, issues);
    expect(r.status).toBe('ready');
    expect(r.sharePointCompatibility.cspSummary).toBe(CSP_OMITTED_REASON);
  });

  it('reports Live SharePoint List with Rows embedded in HTML: 0 and distinguishes config, identifiers, and runtime data', () => {
    const liveTable: DataTableComponent = {
      id: 't1',
      type: 'dataTable',
      caption: 'Open issues',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 25,
      emptyText: 'No rows',
      binding: {
        dataSourceId: 'src1',
        fields: ['Title', 'Status'],
        filters: [{ field: 'Status', op: 'equals', value: 'Open' }],
        sorts: [],
        mode: 'live',
      },
    };
    const base = emptyProject();
    const p: Project = {
      ...base,
      page: { ...base.page, exportProfile: 'interactive-safe', dataSources: [source], components: [...base.page.components, liveTable] },
    };
    const html = renderPage(p, undefined, undefined, { listLive: true });
    const issues = [...validateProject(p, { listLiveEnabled: true }), ...validateHtml(html, { profile: 'interactive-safe' })];
    const r = computeExportReadiness(p, html, issues, { listLiveEnabled: true });

    expect(r.status).toBe('ready-with-warnings');
    expect(r.errorCount).toBe(0);
    expect(r.dataAtRest.rowsEmbeddedInHtml).toBe(0);
    expect(r.dataAtRest.rowsEmbeddedLabel).toBe('Rows embedded in HTML: 0');
    expect(r.dataAtRest.sourceIdentifiersEmbedded).toBe(true);
    expect(r.dataAtRest.configurationValuesEmbedded).toBe(1);
    expect(r.dataAtRest.runtimeDataNotEmbedded).toContain('not embedded');
    expect(r.experimentalFeatures.some((f) => f.includes('Live SharePoint List'))).toBe(true);
    expect(r.sourceStates[0]?.name).toBe('Issues');
    expect(listSpItemUrl(WEB, LIST_ID)).toContain(LIST_ID);
  });

  it('reports Snapshot mode with exact embedded row count N and no source identifiers', () => {
    const comp: DataTableComponent = {
      id: 't1',
      type: 'dataTable',
      caption: 'Snapshot table',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 25,
      emptyText: 'No rows',
      binding: { dataSourceId: 'src1', fields: ['Title', 'Status'], filters: [], sorts: [], mode: 'snapshot' },
    };
    const preview = {
      rows: [
        { id: '1', values: { Title: 'Row A', Status: 'Open' } },
        { id: '2', values: { Title: 'Row B', Status: 'Closed' } },
        { id: '3', values: { Title: 'Row C', Status: 'Open' } },
      ],
      partial: false,
      at: '2026-11-30T08:00:00.000Z',
    };
    const snap = buildSnapshot(comp, source, preview);
    const confirmed: DataTableComponent = { ...comp, binding: { ...comp.binding, snapshot: snap } };
    const base = emptyProject();
    const p: Project = { ...base, page: { ...base.page, dataSources: [source], components: [...base.page.components, confirmed] } };
    const html = renderPage(p);
    const issues = [...validateProject(p), ...validateHtml(html, { profile: 'static-safe' })];
    const r = computeExportReadiness(p, html, issues);

    expect(r.dataAtRest.rowsEmbeddedInHtml).toBe(3);
    expect(r.dataAtRest.rowsEmbeddedLabel).toBe('Rows embedded in HTML: 3');
    expect(r.dataAtRest.sourceIdentifiersEmbedded).toBe(false);
    expect(r.dataModesLabel).toContain('Snapshot');
  });

  it('marks blocked when errors exist and flags external links and accessibility warnings', () => {
    const base = emptyProject();
    const kpi: DataKpiComponent = {
      id: 'k1',
      type: 'dataKpi',
      label: '',
      calc: { fn: 'count' },
      prefix: '',
      suffix: '',
      emptyText: 'None',
      binding: { dataSourceId: 'src1', fields: [], filters: [], sorts: [], mode: 'design-preview' },
    };
    const p: Project = {
      ...base,
      page: {
        ...base.page,
        dataSources: [source],
        components: [{ id: 'l1', type: 'link', text: 'External', href: 'https://example.com' }, kpi],
      },
    };
    const html = renderPage(p);
    const issues = [...validateProject(p), ...validateHtml(html, { profile: 'static-safe' })];
    const r = computeExportReadiness(p, html, issues);

    expect(r.status).toBe('blocked');
    expect(r.errorCount).toBeGreaterThan(0);
    expect(r.externalLinkCount).toBe(1);
    expect(r.accessibilityStatus).toBe('warnings');
    expect(r.sharePointCompatibility.status).toBe('blocked');
  });

  it('never leaks memory-only preview values into the readiness summary', () => {
    const sentinel = 'SPHS_READINESS_SENTINEL_9911';
    const liveTable: DataTableComponent = {
      id: 't1',
      type: 'dataTable',
      caption: 'Issues',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 25,
      emptyText: 'No rows',
      binding: { dataSourceId: 'src1', fields: ['Title'], filters: [], sorts: [], mode: 'live' },
    };
    const base = emptyProject();
    const p: Project = { ...base, page: { ...base.page, exportProfile: 'interactive-safe', dataSources: [source], components: [...base.page.components, liveTable] } };
    const html = renderPage(p, undefined, undefined, { listLive: true });
    const issues = [...validateProject(p, { listLiveEnabled: true }), ...validateHtml(html, { profile: 'interactive-safe' })];
    const r = computeExportReadiness(p, html, issues, {
      listLiveEnabled: true,
      dataCtx: { target: 'editor', connected: ['src1'], previews: { src1: { rows: [{ id: '1', values: { Title: sentinel, Status: 'Open' } }], partial: false, at: '2026-11-30T00:00:00Z' } } },
    });
    expect(JSON.stringify(r)).not.toContain(sentinel);
    expect(r.dataAtRest.rowsEmbeddedLabel).toBe('Rows embedded in HTML: 0');
  });
});
