import { describe, expect, it } from 'vitest';
import type { DataChartComponent, DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import { chartComponentViewModel } from '../src/core/data/chart';
import { interactiveTableState, type CellCache } from '../src/core/data/interactiveTable';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import { kpiViewModel, resolveData, tableViewModel, type DataContext } from '../src/core/data/viewModel';
import { field, listSchema } from './listLiveFixtures';

const schema = listSchema([
  field('Title', 'text'),
  field('Category', 'choice'),
  field('Status', 'choice'),
  field('Amount', 'number'),
  field('DueDate', 'date'),
]);

const source: DataSource = {
  id: 'perf1',
  displayName: 'Perf List',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'perf', siteAlias: 'con***/sites/Perf', listTitle: 'Perf List' },
  schema,
  fieldSettings: { Title: { include: true }, Category: { include: true }, Status: { include: true }, Amount: { include: true }, DueDate: { include: true } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: 'https://contoso.sharepoint.com/sites/Perf', listId: '11111111-2222-4333-8444-555555555555', acknowledgedExperimental: true },
};

function makeRecords(n: number): StudioRecord[] {
  const cats = Array.from({ length: 15 }, (_, i) => `Cat-${String(i + 1).padStart(2, '0')}`);
  const statuses = ['Open', 'Active', 'Blocked', 'Done'];
  return Array.from({ length: n }, (_, i) => ({
    id: String(i + 1),
    values: {
      Title: `Task ${i + 1}`,
      Category: cats[i % cats.length] ?? 'Cat-01',
      Status: statuses[i % statuses.length] ?? 'Open',
      Amount: (i * 23) % 5000,
      DueDate: `2026-${String((i % 12) + 1).padStart(2, '0')}-${String((i % 28) + 1).padStart(2, '0')}`,
    },
  }));
}

describe('Performance audit benchmarks (TP-018)', () => {
  it.each([25, 500, 2000])('resolves multi-table, multi-KPI, multi-chart (12-category), search/sort/filter over %d rows within budget', (count) => {
    const records = makeRecords(count);
    const ctx: DataContext = {
      target: 'export',
      previews: {},
      connected: [],
      live: { perf1: { records, deliveredRows: count, loadedAt: '2026-11-30T10:00:00Z' } },
    };

    const tables: DataTableComponent[] = [0, 1, 2].map((i) => ({
      id: `tbl-${i}`,
      type: 'dataTable',
      caption: `Table ${i}`,
      showHeader: true,
      density: 'comfortable',
      striped: true,
      maxRows: 25,
      emptyText: 'Empty',
      binding: {
        dataSourceId: 'perf1',
        fields: ['Title', 'Category', 'Status', 'Amount', 'DueDate'],
        filters: i === 0 ? [] : [{ field: 'Status', op: 'equals', value: 'Open' }],
        sorts: [{ field: 'Amount', direction: 'desc' }],
        mode: 'live',
      },
    }));

    const kpis: DataKpiComponent[] = ['count', 'sum', 'average', 'min', 'max', 'distinct-count'].map((fn, i) => {
      const f = fn === 'count' ? undefined : fn === 'distinct-count' ? 'Title' : 'Amount';
      return {
        id: `kpi-${i}`,
        type: 'dataKpi',
        label: `KPI ${fn}`,
        calc: { fn: fn as DataKpiComponent['calc']['fn'], ...(f ? { field: f } : {}) },
        prefix: '',
        suffix: '',
        emptyText: '0',
        binding: { dataSourceId: 'perf1', fields: f ? [f] : [], filters: [], sorts: [], mode: 'live' },
      };
    });

    const charts: DataChartComponent[] = (['bar', 'line', 'doughnut'] as const).map((kind, i) => ({
      id: `ch-${i}`,
      type: 'dataChart',
      caption: `Chart ${kind}`,
      chart: { kind, groupBy: kind === 'line' ? 'DueDate' : 'Category', agg: 'sum', valueField: 'Amount', maxCategories: 12 },
      showTable: true,
      emptyText: 'Empty',
      binding: { dataSourceId: 'perf1', fields: [kind === 'line' ? 'DueDate' : 'Category', 'Amount'], filters: [], sorts: [], mode: 'live' },
    }));

    const t0 = performance.now();
    for (const t of tables) {
      const vm = tableViewModel(t, resolveData(t, [source], ctx));
      expect(vm.state).toBe('ready');
    }
    for (const k of kpis) {
      const vm = kpiViewModel(k, resolveData(k, [source], ctx));
      expect(vm.state).toBe('ready');
    }
    for (const ch of charts) {
      const { vm } = chartComponentViewModel(ch, resolveData(ch, [source], ctx));
      expect(vm.ok).toBe(true);
      if (vm.ok) expect(vm.points.length).toBeLessThanOrEqual(12);
    }

    const cache: CellCache = new WeakMap();
    const it1 = interactiveTableState(records, schema.fields, schema, { search: 'Task 1', sort: { field: 'Amount', direction: 'desc' }, page: 1, pageSize: 25 }, 'en', cache);
    expect(it1.matched).toBeGreaterThan(0);

    const elapsedMs = performance.now() - t0;
    expect(elapsedMs).toBeLessThan(1500);
  });
});
