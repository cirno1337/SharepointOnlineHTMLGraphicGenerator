import { describe, expect, it } from 'vitest';
import type { DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { DataSource } from '../src/core/data/types';
import { resolveData } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { emptyProject, LEGACY_CELL_NOTICE, parseProject, projectAtRest, type Project } from '../src/core/project';
import { validateHtml, validateProject } from '../src/core/validate';
import { historyReducer, initHistory } from '../src/editor/state';
import { field, listSchema } from './listLiveFixtures';

const schema = listSchema([field('Title', 'text'), field('Status', 'choice'), field('Budget', 'number')]);
const source: DataSource = {
  id: 'src1',
  displayName: 'Issues',
  kind: 'sharepoint-list',
  connection: { connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'con***/sites/Demo', listTitle: 'Issues' },
  schema,
  fieldSettings: { Title: { include: true }, Status: { include: true }, Budget: { include: true } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: 'https://contoso.sharepoint.com/sites/Demo', listId: '11111111-2222-4333-8444-555555555555', acknowledgedExperimental: true },
};

describe('Project lifecycle audit (TP-013)', () => {
  it('supports undo/redo, duplicate, delete, and clears history on load', () => {
    let h = initHistory(emptyProject());
    expect(h.past).toHaveLength(0);

    h = historyReducer(h, { type: 'add', component: 'kpi' });
    expect(h.present.page.components).toHaveLength(2);
    expect(h.past).toHaveLength(1);

    const kpiId = h.present.page.components[1]!.id;
    h = historyReducer(h, { type: 'duplicate', id: kpiId });
    expect(h.present.page.components).toHaveLength(3);
    expect(h.present.page.components[2]!.id).not.toBe(kpiId);

    h = historyReducer(h, { type: 'undo' });
    expect(h.present.page.components).toHaveLength(2);
    expect(h.future).toHaveLength(1);

    h = historyReducer(h, { type: 'redo' });
    expect(h.present.page.components).toHaveLength(3);

    h = historyReducer(h, { type: 'remove', id: kpiId });
    expect(h.present.page.components).toHaveLength(2);

    h = historyReducer(h, { type: 'load', project: emptyProject() });
    expect(h.past).toHaveLength(0);
    expect(h.future).toHaveLength(0);
    expect(h.present.page.components).toHaveLength(1);
  });

  it('handles missing source, deleted field, changed field type, stale snapshot, and export after reopen', () => {
    const tbl: DataTableComponent = {
      id: 't1',
      type: 'dataTable',
      caption: 'Items',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 25,
      emptyText: 'No rows',
      binding: { dataSourceId: 'src1', fields: ['Title', 'Status'], filters: [], sorts: [], mode: 'snapshot' },
    };
    const preview = { rows: [{ id: '1', values: { Title: 'Alpha', Status: 'Open', Budget: 100 } }], partial: false, at: '2026-11-30T00:00:00Z' };
    const confirmed: DataTableComponent = { ...tbl, binding: { ...tbl.binding, snapshot: buildSnapshot(tbl, source, preview) } };
    const p: Project = { ...emptyProject(), page: { ...emptyProject().page, dataSources: [source], components: [confirmed] } };

    // Save -> Reopen -> Export
    const saved = JSON.stringify(projectAtRest(p));
    const reopened = parseProject(JSON.parse(saved));
    expect(reopened.ok).toBe(true);
    if (!reopened.ok) return;
    const html = renderPage(reopened.project);
    expect(html).toContain('Alpha');
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);

    // Missing source
    const noSource = resolveData(confirmed, [], { target: 'export', previews: {}, connected: [] });
    expect(noSource.state).toBe('missing-source');

    // Deleted/renamed field in schema
    const deletedFieldSource: DataSource = { ...source, schema: listSchema([field('Title', 'text')]) };
    const missingField = resolveData(confirmed, [deletedFieldSource], { target: 'export', previews: {}, connected: [] });
    expect(missingField.state).toBe('missing-field');

    // Changed field type (Budget changed from number to text -> sum KPI invalid)
    const sumKpi: DataKpiComponent = { id: 'k1', type: 'dataKpi', label: 'Sum', calc: { fn: 'sum', field: 'Budget' }, prefix: '', suffix: '', emptyText: '0', binding: { dataSourceId: 'src1', fields: ['Budget'], filters: [], sorts: [], mode: 'design-preview' } };
    const changedTypeSource: DataSource = { ...source, schema: listSchema([field('Title', 'text'), field('Budget', 'text')]) };
    const invalidCalc = resolveData(sumKpi, [changedTypeSource], { target: 'editor', previews: {}, connected: [] });
    expect(invalidCalc.state).toBe('invalid-calculation');

    // Stale snapshot when filter changes after snapshot
    const staleComp: DataTableComponent = { ...confirmed, binding: { ...confirmed.binding, filters: [{ field: 'Status', op: 'equals', value: 'Open' }] } };
    const stale = resolveData(staleComp, [source], { target: 'export', previews: {}, connected: [] });
    expect(stale.state).toBe('snapshot-stale');
    expect(validateProject({ ...p, page: { ...p.page, components: [staleComp] } }).map((i) => i.code)).toContain('data-snapshot-stale');
  });

  it('migrates old A1 cell Live KPIs as deprecated-cell and blocks export, and reports reconnect-needed for Live/Preview sources', () => {
    const legacyJson = {
      schemaVersion: 1,
      name: 'Legacy',
      page: {
        title: 'Legacy',
        exportProfile: 'interactive-safe',
        liveSources: [],
        dataSources: [],
        components: [{ id: 'lk1', type: 'liveKpi', label: 'Old', sourceId: 's1', worksheet: 'Summary', cell: 'B7' }],
      },
    };
    const parsed = parseProject(legacyJson);
    expect(parsed.ok).toBe(true);
    if (!parsed.ok) return;
    expect(parsed.legacyComponentIds).toEqual(['lk1']);
    expect(validateProject(parsed.project, { liveEnabled: true }).some((i) => i.code === 'live-selector-deprecated' && i.message === LEGACY_CELL_NOTICE)).toBe(true);

    // Design preview component reopened without connection -> needs-reconnect
    const prevComp: DataTableComponent = { id: 't2', type: 'dataTable', caption: 'Prev', showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'Empty', binding: { dataSourceId: 'src1', fields: ['Title'], filters: [], sorts: [], mode: 'design-preview' } };
    const needsReconnect = resolveData(prevComp, [source], { target: 'editor', previews: {}, connected: [] });
    expect(needsReconnect.state).toBe('needs-reconnect');
  });
});
