import { describe, expect, it } from 'vitest';
import { isDataComponent, type DataChartComponent, type DataKpiComponent, type DataTableComponent } from '../src/core/data/binding';
import { applySourceRebind, planSourceRebind } from '../src/core/data/rebind';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import { renderPage } from '../src/core/export/render';
import { groupExportIssues } from '../src/core/exportReadiness';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { emptyProject, flattenComponents, newComponent, parseProject, projectAtRest, type Component, type Project, type SectionComponent } from '../src/core/project';
import type { Issue } from '../src/core/validate';
import { historyReducer, initHistory, reducer } from '../src/editor/state';
import { field, listSchema } from './listLiveFixtures';

/**
 * Independent Claude review of agent/technical-preview-v0.5 (Phase 5): project model, Section hierarchy, history,
 * rebind and grouped readiness invariants. Synthetic data only.
 */
const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const SECRET = 'SPHS_SECRET_V05_REVIEW_ROW_31337';
const schema = listSchema([field('Title', 'text'), field('Status', 'choice'), field('Amount', 'number'), field('Hidden1', 'text', { hidden: true }), field('ID', 'counter', { system: true })]);
const src = (id: string, extra: Partial<DataSource> = {}): DataSource => ({
  id,
  displayName: id,
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: id },
  schema,
  fieldSettings: { Title: { include: true }, Status: { include: true }, Amount: { include: true } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  ...extra,
});
const rows: StudioRecord[] = [{ id: '1', values: { Title: SECRET, Status: 'Open', Amount: 5 } }];
const snapshot = { takenAt: '2026-11-30T00:00:00Z', confirmedAt: '2026-11-30T00:00:00Z', fields: ['Title'], rows: rows.map((r) => ({ id: r.id, values: { Title: r.values.Title as string } })), partial: false, filtersKey: '[]' };
const table = (id: string, mode: 'live' | 'snapshot' | 'design-preview', sourceId = 'a', withSnap = false): DataTableComponent => ({ id, type: 'dataTable', caption: `T ${id}`, showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'No rows to show.', binding: { dataSourceId: sourceId, fields: ['Title'], filters: [], sorts: [], mode, ...(withSnap ? { snapshot } : {}) } });
function section(children: Component[], id = 'sec'): SectionComponent {
  return { ...(newComponent('section') as SectionComponent), id, children: children as SectionComponent['children'] };
}
function project(components: Component[], dataSources: DataSource[] = [src('a')]): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: 'interactive-safe', components, dataSources } };
}

describe('1, 10: old schemaVersion 1 projects keep loading', () => {
  it('a project saved before Sections, Timeline and the chart options loads unchanged', () => {
    const old = {
      schemaVersion: 1,
      name: 'old',
      page: { title: 'Old', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources: [src('a')], components: [{ id: 'h', type: 'heading', level: 1, text: 'Hi' }, { id: 'ch', type: 'dataChart', caption: 'C', chart: { kind: 'bar', groupBy: 'Status', agg: 'count' }, showTable: true, emptyText: 'No data to chart.', binding: { dataSourceId: 'a', fields: ['Status'], filters: [], sorts: [], mode: 'design-preview' } }] },
    };
    const r = parseProject(JSON.parse(JSON.stringify(old)));
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.project.page.components.map((c) => c.type)).toEqual(['heading', 'dataChart']);
  });
});

describe('2, 3: Sections are one level deep', () => {
  it('a Section inside a Section is rejected on load', () => {
    const nested = project([{ ...section([]), children: [section([], 'inner')] } as unknown as Component]);
    expect(parseProject(JSON.parse(JSON.stringify(nested))).ok).toBe(false);
  });

  it('the reducer never nests a Section: insert, add and move-into put Sections at the top level or refuse', () => {
    let s = project([section([], 's1'), section([], 's2')]);
    s = reducer(s, { type: 'insert', component: section([], 's3'), sectionId: 's1' });
    expect(s.page.components.map((c) => c.id)).toEqual(['s1', 's2', 's3']);
    s = reducer(s, { type: 'add', component: 'section', sectionId: 's1' });
    expect((s.page.components[0] as SectionComponent).children).toHaveLength(0);
    const before = s;
    expect(reducer(s, { type: 'move-into-section', id: 's2', sectionId: 's1' })).toBe(before);
    expect(parseProject(JSON.parse(JSON.stringify(s))).ok).toBe(true);
  });
});

describe('4, 5: ZERO_DATA_AT_REST inside Sections', () => {
  it('projectAtRest drops a live child snapshot; the export holds no row; a snapshot child keeps its confirmed rows', () => {
    const live = { ...table('t1', 'live', 'a', true) };
    const p = project([section([live, table('t2', 'snapshot', 'b', true)])], [src('a', { live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true } }), src('b')]);
    const atRest = JSON.stringify(projectAtRest(p).page.components[0]);
    expect((JSON.parse(atRest) as SectionComponent).children[0]).not.toHaveProperty('binding.snapshot');
    expect(atRest.split(SECRET).length - 1).toBe(1); // only the confirmed Snapshot child
    const liveOnly = project([section([live])], [src('a', { live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true } })]);
    const html = renderPage(liveOnly, undefined, undefined, { listLive: true });
    expect(html).not.toContain(SECRET);
    expect(html).toContain(listSpItemUrl(WEB, LIST_ID)); // the child is live-bound through the manifest
    const loaded = parseProject(JSON.parse(JSON.stringify(liveOnly)));
    expect(loaded.ok && JSON.stringify(loaded.project)).not.toContain(SECRET);
  });
});

describe('6, 7, 8: duplicate, delete, unwrap and history', () => {
  const base = () => project([newComponent('heading'), section([newComponent('kpi') as Component, newComponent('text') as Component], 'sec')]);

  it('duplicating a Section gives the copy and every child fresh, unique ids', () => {
    const s = reducer(base(), { type: 'duplicate', id: 'sec' });
    const ids = flattenComponents(s.page.components).map((c) => c.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect((s.page.components[2] as SectionComponent).children).toHaveLength(2);
  });

  it('delete removes the Section and its children; unwrap keeps the children in order where the Section was', () => {
    const b = base();
    const kids = (b.page.components[1] as SectionComponent).children.map((c) => c.id);
    expect(flattenComponents(reducer(b, { type: 'remove', id: 'sec' }).page.components).map((c) => c.id)).toEqual([b.page.components[0]?.id]);
    expect(reducer(b, { type: 'unwrap-section', id: 'sec' }).page.components.map((c) => c.id)).toEqual([b.page.components[0]?.id, ...kids]);
  });

  it('undo and redo across move-in, move-out, duplicate and unwrap always leave a valid one-level hierarchy', () => {
    const start = base();
    let h = initHistory(start);
    const head = h.present.page.components[0]?.id as string;
    const steps = [
      { type: 'move-into-section', id: head, sectionId: 'sec' },
      { type: 'duplicate', id: 'sec' },
      { type: 'move-out-of-section', id: head },
      { type: 'unwrap-section', id: 'sec' },
    ] as const;
    for (const a of steps) h = historyReducer(h, a);
    for (let i = 0; i < steps.length + 2; i++) h = historyReducer(h, { type: 'undo' });
    expect(h.present).toBe(start); // fully undone: exactly the initial project
    for (let i = 0; i < steps.length + 2; i++) {
      h = historyReducer(h, { type: 'redo' });
      expect(parseProject(JSON.parse(JSON.stringify(h.present))).ok).toBe(true);
      const ids = flattenComponents(h.present.page.components).map((c) => c.id);
      expect(new Set(ids).size).toBe(ids.length);
    }
  });
});

describe('9: rebind safety', () => {
  const kpi: DataKpiComponent = { id: 'k', type: 'dataKpi', label: 'Sum', calc: { fn: 'sum', field: 'Amount' }, prefix: '', suffix: '', emptyText: 'No value', binding: { dataSourceId: 'demo', fields: ['Amount'], filters: [], sorts: [], mode: 'snapshot', snapshot: { ...snapshot, fields: ['Amount'], rows: [{ id: '1', values: { Amount: 5 } }] } } };
  const chart: DataChartComponent = { id: 'c', type: 'dataChart', caption: 'C', chart: { kind: 'bar', groupBy: 'Hidden1', agg: 'count' }, showTable: true, emptyText: 'No data to chart.', binding: { dataSourceId: 'demo', fields: ['Hidden1'], filters: [], sorts: [], mode: 'live' } };
  const target = src('real', { schema: listSchema([field('Title', 'text'), field('Amount', 'text'), field('Hidden1', 'text', { hidden: true })]), fieldSettings: { Title: { include: true } } });
  const p = () => project([section([kpi, chart, { ...table('t', 'snapshot', 'demo', true) }])], [src('demo'), target]);

  it('never auto-matches hidden fields, never maps an incompatible column, and never approves fields', () => {
    const plan = planSourceRebind(p(), 'demo', target);
    expect(plan.entries.find((e) => e.sourceField === 'Hidden1')).toMatchObject({ status: 'missing', mappedTo: null });
    expect(plan.entries.find((e) => e.sourceField === 'Amount')).toMatchObject({ status: 'incompatible', mappedTo: null });
    const after = applySourceRebind(p(), plan);
    expect(after.page.dataSources.find((d) => d.id === 'real')?.fieldSettings).toEqual({ Title: { include: true } });
    const k = flattenComponents(after.page.components).find((c) => c.id === 'k') as DataKpiComponent;
    expect(k.calc.field).toBe('Amount'); // unchanged, so validation still flags it: never silently remapped
  });

  it('drops template snapshot rows, never switches to Live, and resets every rebound component to design preview', () => {
    const after = applySourceRebind(p(), planSourceRebind(p(), 'demo', target));
    for (const c of flattenComponents(after.page.components)) {
      if (!isDataComponent(c)) continue;
      expect(c.binding.mode).toBe('design-preview');
      expect(c.binding).not.toHaveProperty('snapshot');
      expect(c.binding.dataSourceId).toBe('real');
    }
    expect(JSON.stringify(after.page.components)).not.toContain(SECRET);
  });
});

describe('11: grouped readiness keeps distinct severities and codes apart', () => {
  it('an error and a warning with the same code, and different codes, are never merged', () => {
    const p = project([table('x', 'design-preview'), table('y', 'design-preview'), table('z', 'design-preview')]);
    const issues: Issue[] = [
      { severity: 'error', code: 'data-preview-not-exportable', message: 'e1', componentId: 'x' },
      { severity: 'error', code: 'data-preview-not-exportable', message: 'e2', componentId: 'y' },
      { severity: 'warning', code: 'data-preview-not-exportable', message: 'w', componentId: 'z' },
      { severity: 'error', code: 'data-field-missing', message: 'f', componentId: 'z' },
    ];
    const g = groupExportIssues(issues, p);
    expect(g).toHaveLength(3);
    expect(g.find((x) => x.code === 'data-field-missing')).toMatchObject({ severity: 'error', componentIds: ['z'] });
    expect(g.find((x) => x.severity === 'warning')).toMatchObject({ componentIds: ['z'] });
    expect(g.find((x) => x.severity === 'error' && x.code === 'data-preview-not-exportable')?.messages).toEqual(['e1', 'e2']);
  });
});

describe('T05-01 finding: Timeline steps are numbered once', () => {
  it('no template step title carries its own number (the renderer numbers the steps)', async () => {
    const { TEMPLATE_CATALOG, buildTemplateProject } = await import('../src/core/templates/catalog');
    for (const t of TEMPLATE_CATALOG) {
      const html = renderPage(buildTemplateProject(t.id));
      expect(html, t.id).not.toMatch(/<strong>\d+\. \d+\./);
    }
  });
});
