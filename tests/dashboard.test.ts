import { describe, expect, it } from 'vitest';
import { isDataComponent, type DataChartComponent } from '../src/core/data/binding';
import { chartViewModel, dateBucket } from '../src/core/data/chart';
import { chartRecommendations, listDashboardTemplate, sourceStatus } from '../src/core/data/dashboard';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import { renderPage } from '../src/core/export/render';
import { emptyProject } from '../src/core/project';
import { validateProject } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

const schema = listSchema([field('Title', 'text'), field('Status', 'choice', { metadata: { choices: ['Open', 'Done', 'Waiting'] } }), field('Owner', 'person'), field('Amount', 'number'), field('Due', 'datetime'), field('Done', 'boolean'), field('ID', 'counter', { system: true })]);
const source: DataSource = {
  id: 's1',
  displayName: 'Issues',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Issues' },
  schema,
  fieldSettings: Object.fromEntries(schema.fields.map((f) => [f.internalName, { include: !f.system }])),
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
};

describe('chart improvements: date buckets and order', () => {
  it('buckets ISO instants by UTC date and civil or date-only values by their written date', () => {
    expect(dateBucket('2026-01-31T23:30:00.000Z', 'day')).toBe('2026-01-31');
    expect(dateBucket('2026-01-31T23:30', 'month')).toBe('2026-01'); // civil: never shifted by a zone
    expect(dateBucket('2026-02-01', 'year')).toBe('2026');
    expect(dateBucket('31/01/2026 10:00', 'month')).toBeNull(); // regional text that was not parsed
    expect(dateBucket(42, 'day')).toBeNull();
  });

  it('a monthly line chart counts per month in date order; bar order can follow the groups', () => {
    const recs: StudioRecord[] = ['2026-03-02T10:00', '2026-01-15T09:00', '2026-01-20T09:00', '2026-02-01T00:00'].map((d, i) => ({ id: String(i), values: { Due: d, Status: ['Open', 'Done', 'Open', 'Waiting'][i] ?? null } }));
    const line = chartViewModel(recs, schema, { type: 'line', title: 't', groupBy: 'Due', agg: 'count', bucket: 'month' });
    expect(line.ok && line.points.map((p) => [p.label, p.value])).toEqual([['2026-01', 2], ['2026-02', 1], ['2026-03', 1]]);
    const byValue = chartViewModel(recs, schema, { type: 'bar', title: 't', groupBy: 'Status', agg: 'count' });
    expect(byValue.ok && byValue.points.map((p) => p.label)).toEqual(['Open', 'Done', 'Waiting']);
    const byLabel = chartViewModel(recs, schema, { type: 'bar', title: 't', groupBy: 'Status', agg: 'count', order: 'label' });
    expect(byLabel.ok && byLabel.points.map((p) => p.label)).toEqual(['Done', 'Open', 'Waiting']);
  });
});

describe('type-aware chart recommendations', () => {
  it('recommends by column type, from the schema and the selection only', () => {
    const recs = chartRecommendations(source);
    expect(recs.map((r) => r.id)).toEqual(['count-by-choice:Status', 'count-by-month:Due', 'count-by-person:Owner', 'sum-by-choice:Amount:Status', 'sum-by-month:Amount:Due', 'count-by-boolean:Done']);
    expect(recs[0]?.chart.chart.kind).toBe('doughnut'); // 3 choices
    expect(recs[1]?.chart.chart).toMatchObject({ kind: 'line', bucket: 'month' });
    expect(recs[3]?.chart.binding.fields).toEqual(['Status', 'Amount']);
    for (const r of recs) expect(r.chart.binding.mode).toBe('design-preview');
    expect(chartRecommendations(source, ['Title'])).toEqual([]);
    expect(chartRecommendations({ ...source, fieldSettings: {} })).toEqual([]); // nothing selected for reading
  });

  it('a recommended chart is a valid component', () => {
    const p = emptyProject();
    const chart = chartRecommendations(source)[0]?.chart as DataChartComponent;
    const issues = validateProject({ ...p, page: { ...p.page, dataSources: [source], components: [chart] } });
    expect(issues.map((i) => i.code)).not.toContain('data-calc-invalid');
    expect(issues.map((i) => i.code)).toContain('data-preview-not-exportable');
  });
});

describe('SharePoint List Dashboard template', () => {
  it('heading, row and total KPIs, two charts and a table, all in design preview with no rows', () => {
    const cs = listDashboardTemplate(source);
    expect(cs.map((c) => c.type)).toEqual(['heading', 'dataKpi', 'dataKpi', 'dataChart', 'dataChart', 'dataTable']);
    expect(new Set(cs.map((c) => c.id)).size).toBe(cs.length);
    for (const c of cs) if (isDataComponent(c)) expect(c.binding.mode).toBe('design-preview');
    expect(JSON.stringify(cs)).not.toContain('"snapshot"');
    const p = emptyProject();
    const project = { ...p, page: { ...p.page, dataSources: [source], components: cs } };
    expect(renderPage(project)).toContain('Issues dashboard');
    expect(validateProject(project).filter((i) => i.severity === 'error').every((i) => i.code === 'data-preview-not-exportable')).toBe(true);
  });

  it('works with a text-only selection (no charts, no total)', () => {
    expect(listDashboardTemplate(source, ['Title']).map((c) => c.type)).toEqual(['heading', 'dataKpi', 'dataTable']);
  });
});

describe('data source status', () => {
  it('counts components by mode, reports what blocks an export, never values', () => {
    const cs = listDashboardTemplate(source);
    const [st] = sourceStatus([source], cs, { target: 'editor', previews: { s1: { rows: [{ id: '1', values: { Title: 'SPHS_SECRET_STATUS_ROW' } }], partial: false, at: '' } }, connected: ['s1'] });
    expect(st).toMatchObject({ connection: 'connected', preview: 'loaded', previewRows: 1, live: 'not-configured', regional: 'none', components: { live: 0, snapshot: 0, preview: 5 } });
    expect(st?.problems[0]).toBe('5 components in design preview block export.');
    expect(JSON.stringify(st)).not.toContain('SPHS_SECRET_STATUS_ROW');
    const [empty] = sourceStatus([{ ...source, fieldSettings: {} }], [], { target: 'editor', previews: { s1: 'expired' }, connected: [] });
    expect(empty).toMatchObject({ connection: 'not-connected', preview: 'expired', problems: ['No column is selected for reading.'] });
  });
});
