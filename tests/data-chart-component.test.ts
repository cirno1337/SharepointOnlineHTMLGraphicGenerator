import { JSDOM, VirtualConsole } from 'jsdom';
import { describe, expect, it } from 'vitest';
import type { DataChartComponent, DataComponent } from '../src/core/data/binding';
import { chartViewModel } from '../src/core/data/chart';
import { draftChart, draftFromSuggestion } from '../src/core/data/drafts';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import type { PreviewSample } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { emptyProject, parseProject, projectAtRest, type Project } from '../src/core/project';
import { validateHtml, validateProject } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

/** The Chart page component (dataChart): snapshot export, design preview, Live SharePoint List runtime. Synthetic data only. */
const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const KEY = listSpItemUrl(WEB, LIST_ID);
const schema = listSchema([field('Title', 'text'), field('Status', 'choice', { metadata: { choices: ['Open', 'Done', 'Waiting'] } }), field('Amount', 'number'), field('Due', 'date'), field('ID', 'counter', { system: true })]);
const source: DataSource = {
  id: 'ch1',
  displayName: 'Synthetic list',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
  schema,
  fieldSettings: { Title: { include: true }, Status: { include: true }, Amount: { include: true }, Due: { include: true }, ID: { include: false } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true },
};
const rec = (i: number, Status: string | null, Amount: number | null, Due: string | null, Title = `Item ${i}`): StudioRecord => ({ id: String(i), values: { Title, Status, Amount, Due } });
const rows = [rec(1, 'Open', 10, '2026-03-01'), rec(2, 'Open', 5, '2026-01-15'), rec(3, 'Done', 2, '2026-02-10'), rec(4, 'Waiting', 4, '2026-01-15')];
const preview: PreviewSample = { rows, partial: false, at: '2026-11-30T06:00:00.000Z' };

function chart(extra: Partial<DataChartComponent> = {}, mode: 'design-preview' | 'snapshot' | 'live' = 'snapshot'): DataChartComponent {
  return { id: 'ch', type: 'dataChart', caption: 'Amount by status', chart: { kind: 'bar', groupBy: 'Status', agg: 'sum', valueField: 'Amount' }, showTable: true, emptyText: 'No data to chart.', binding: { dataSourceId: 'ch1', fields: ['Status', 'Amount'], filters: [], sorts: [], mode }, ...extra };
}
function project(components: DataComponent[], profile: 'static-safe' | 'interactive-safe' = 'static-safe'): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: profile, dataSources: [source], components: [...p.page.components, ...components] } };
}
function confirmed(c: DataChartComponent): DataChartComponent {
  return { ...c, binding: { ...c.binding, snapshot: buildSnapshot(c, source, preview) } };
}

describe('Chart page component (dataChart)', () => {
  it('is a real project component: it round-trips through save and load', () => {
    const p = project([confirmed(chart())]);
    const loaded = parseProject(JSON.parse(JSON.stringify(projectAtRest(p))));
    expect(loaded.ok).toBe(true);
    if (loaded.ok) expect(loaded.project.page.components.at(-1)).toMatchObject({ type: 'dataChart', chart: { kind: 'bar', groupBy: 'Status', agg: 'sum', valueField: 'Amount' } });
  });

  it('snapshot export: script-free SVG with title, summary and a data table; Static Safe validation passes', () => {
    const p = project([confirmed(chart())]);
    const html = renderPage(p);
    expect(html).toContain('<figure class="sphs-chart"');
    expect(html).toMatch(/<svg [^>]*role="img"/);
    expect(html).toContain('<th scope="row">Open</th><td>15</td>');
    expect(html).toContain('Based on a snapshot of 4 rows.');
    expect(html).not.toMatch(/<script/i);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('the data table can be hidden; the summary stays', () => {
    const html = renderPage(project([confirmed(chart({ showTable: false }))]));
    expect(html).not.toContain('<table class="sphs-data-table"');
    expect(html).toContain('Sum of Amount by Status');
  });

  it('design-preview rows never export; an invalid calculation is a validation error', () => {
    const prev = project([chart({}, 'design-preview')]);
    expect(validateProject(prev).map((i) => i.code)).toContain('data-preview-not-exportable');
    expect(renderPage(prev)).not.toContain('Item 1');
    const bad = project([confirmed(chart({ chart: { kind: 'bar', groupBy: 'Status', agg: 'sum', valueField: 'Title' }, binding: { dataSourceId: 'ch1', fields: ['Status', 'Title'], filters: [], sorts: [], mode: 'snapshot' } }))]);
    expect(validateProject(bad).map((i) => i.code)).toContain('data-calc-invalid');
  });

  it('a line chart over a date column runs in date order, not text order', () => {
    const vm = chartViewModel(rows, schema, { type: 'line', title: 't', groupBy: 'Due', agg: 'count' });
    expect(vm.ok && vm.points.map((p) => p.value)).toEqual([2, 1, 1]); // 2026-01-15 (x2), 2026-02-10, 2026-03-01
  });

  it('a group value that looks like markup stays text in the export', () => {
    const evil = [rec(1, '<img src=x onerror=alert(1)>', 1, null)];
    const c = chart({ chart: { kind: 'bar', groupBy: 'Status', agg: 'count' }, binding: { dataSourceId: 'ch1', fields: ['Status'], filters: [], sorts: [], mode: 'snapshot' } });
    const snap = { ...c, binding: { ...c.binding, snapshot: buildSnapshot(c, source, { rows: evil, partial: false, at: preview.at }) } };
    const html = renderPage(project([snap]));
    expect(html).not.toContain('<img');
    expect(html).toContain('&lt;img src=x onerror=alert(1)&gt;');
  });

  it('drafts: a Chart draft counts rows by the first choice column; the sum-by-choice suggestion becomes a chart', () => {
    expect(draftChart(source, ['Title', 'Status', 'Amount'])).toMatchObject({ type: 'dataChart', chart: { kind: 'bar', groupBy: 'Status', agg: 'count' }, binding: { fields: ['Status'], mode: 'design-preview' } });
    const s = { id: 'sum-by-choice:Amount:Status', ruleId: 'sum-by-choice', fields: ['Amount', 'Status'], title: '', explanation: '', components: ['bar-chart'] };
    expect(draftFromSuggestion(s as never, source)).toMatchObject({ type: 'dataChart', chart: { agg: 'sum', valueField: 'Amount', groupBy: 'Status' }, binding: { fields: ['Status', 'Amount'] } });
  });
});

describe('Chart in Live SharePoint List mode (experimental build)', () => {
  const liveChart = chart({}, 'live');
  const results = (rws: string[][], headers = ['ID', 'Title', 'Status', 'Amount', 'Due']) => ({ [KEY]: { spItemUrl: KEY, format: 'rows', content: JSON.stringify({ headers, rows: rws }) } });
  async function run(html: string, r: unknown): Promise<Document> {
    const errors: string[] = [];
    const vc = new VirtualConsole();
    vc.on('jsdomError', (e) => errors.push(String(e)));
    const dom = new JSDOM(html, { runScripts: 'dangerously', virtualConsole: vc, beforeParse: (w) => void ((w as unknown as { __LD_RESULTS__: unknown }).__LD_RESULTS__ = structuredClone(r)) });
    await new Promise((res) => setTimeout(res, 20));
    if (errors.length) throw new Error(errors.join(' | '));
    return dom.window.document;
  }

  it('exports a placeholder with configuration only (no rows) and validates', () => {
    const p = project([liveChart], 'interactive-safe');
    const html = renderPage(p, undefined, undefined, { listLive: true });
    expect(html).toContain('data-sphs-list-live="chart"');
    expect(html).not.toContain('Item 1');
    expect(validateProject(p, { listLiveEnabled: true }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateProject(p).map((i) => i.code)).toContain('data-live-disabled'); // default build: not exportable
    expect(renderPage(p)).not.toContain('data-sphs-list-live=');
  });

  it('the runtime draws an SVG chart (SVG namespace) and its data table from delivered rows; markup stays text', async () => {
    const html = renderPage(project([liveChart], 'interactive-safe'), undefined, undefined, { listLive: true });
    const doc = await run(html, results([['1', 'A', 'Open', '3', '2026-01-01'], ['2', 'B', 'Open', '4', ''], ['3', 'C', '<b>x</b>', '1', ''], ['4', 'D', 'Done', 'n/a', '']]));
    const s = doc.querySelector('[data-sphs-list-live="chart"]')!;
    expect(s.getAttribute('data-sphs-state')).toBe('TYPE_WARNING'); // "n/a" is not a number
    const svg = s.querySelector('svg')!;
    expect(svg.namespaceURI).toBe('http://www.w3.org/2000/svg');
    expect(svg.getAttribute('role')).toBe('img');
    expect(svg.querySelectorAll('rect').length).toBeGreaterThanOrEqual(2);
    expect(s.querySelector('tbody')?.textContent).toContain('Open7');
    expect(s.querySelector('b')).toBeNull();
    expect(s.textContent).toContain('<b>x</b>');
    expect(s.textContent).toContain('Drawn from the LiveData rows SharePoint currently delivered to you');
    // the HTML a viewer could save still holds configuration only
    expect(s.getAttribute('data-sphs-cfg')).not.toContain('Open7');
  });

  it('a denial-shaped result shows NOT_DELIVERED, headers without rows show NO_ROWS_DELIVERED, never an empty chart', async () => {
    const html = renderPage(project([liveChart], 'interactive-safe'), undefined, undefined, { listLive: true });
    const denied = await run(html, { [KEY]: { spItemUrl: KEY, format: 'rows' } });
    expect(denied.querySelector('[data-sphs-list-live="chart"]')?.getAttribute('data-sphs-state')).toBe('NOT_DELIVERED');
    expect(denied.querySelector('svg')).toBeNull();
    const none = await run(html, results([]));
    expect(none.querySelector('[data-sphs-list-live="chart"]')?.getAttribute('data-sphs-state')).toBe('NO_ROWS_DELIVERED');
  });

  it('a column the data source does not approve for reading is refused at export', () => {
    const c = chart({ chart: { kind: 'bar', groupBy: 'ID', agg: 'count' }, binding: { dataSourceId: 'ch1', fields: ['ID'], filters: [], sorts: [], mode: 'live' } });
    const html = renderPage(project([c], 'interactive-safe'), undefined, undefined, { listLive: true });
    expect(html).not.toContain('data-sphs-list-live="chart"');
    expect(html).toContain('not selected for reading');
  });
});
