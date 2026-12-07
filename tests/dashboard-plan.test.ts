import { describe, expect, it } from 'vitest';
import type { DataKpiComponent } from '../src/core/data/binding';
import { DataKpiSchema } from '../src/core/data/binding';
import { approvedFields, buildDashboard, DASHBOARD_LAYOUTS, MAX_PLAN_CHARTS, MAX_PLAN_KPIS, planDashboard, retargetItem, retargetOptions } from '../src/core/data/dashboardPlan';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import { kpiProgress, kpiViewModel, resolveData, type PreviewSample } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { emptyProject, type Component, type Project } from '../src/core/project';
import { scanExport, validateHtml } from '../src/core/validate';
import { historyReducer, initHistory } from '../src/editor/state';
import { field, listSchema } from './listLiveFixtures';

/** v0.8 Phase 3 (D-054 wizard plan, D-055 dataKpi extras and card accents). Synthetic schema and rows only. */
const schema = listSchema([
  field('Title', 'text'),
  field('Status', 'choice', { metadata: { choices: ['Open', 'Done', 'Waiting'] } }),
  field('Amount', 'number'),
  field('Budget', 'currency'),
  field('Pct', 'number', { metadata: { format: 'percentage' } }),
  field('Extra', 'number'),
  field('Ok', 'boolean'),
  field('Due', 'date'),
  field('Secret', 'text', { hidden: true }),
  field('Unticked', 'number'),
  field('ID', 'counter', { system: true }),
]);
const include = (names: string[]) => Object.fromEntries(schema.fields.map((f) => [f.internalName, { include: names.includes(f.internalName) }]));
function src(names = ['Title', 'Status', 'Amount', 'Budget', 'Pct', 'Extra', 'Ok', 'Due', 'Secret', 'ID']): DataSource {
  return {
    id: 'dp1',
    displayName: 'Synthetic list',
    kind: 'sharepoint-list',
    connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
    schema,
    fieldSettings: include(names),
    acceptedSuggestionIds: [],
    rejectedSuggestionIds: [],
  };
}
const seq = () => {
  let n = 0;
  return () => `g${++n}`;
};
const leaves = (cs: Component[]) => cs.flatMap((c) => (c.type === 'section' ? c.children : [c]));
const dataLeaves = (cs: Component[]) => leaves(cs).filter((c) => c.type.startsWith('data')) as unknown as DataKpiComponent[];

describe('Dashboard plan (D-054): deterministic, schema-only, approved fields only', () => {
  it('is deterministic for the same schema and selection', () => {
    expect(JSON.stringify(planDashboard(src()))).toBe(JSON.stringify(planDashboard(src())));
    expect(JSON.stringify(buildDashboard(planDashboard(src()), 'kpi-row-2-1', { hasH1: true, idGen: seq() }))).toBe(JSON.stringify(buildDashboard(planDashboard(src()), 'kpi-row-2-1', { hasH1: true, idGen: seq() })));
  });

  it('uses only approved fields: never system, hidden or unticked columns', () => {
    expect(approvedFields(src()).map((f) => f.internalName)).toEqual(['Title', 'Status', 'Amount', 'Budget', 'Pct', 'Extra', 'Ok', 'Due']);
    const plan = planDashboard(src());
    const used = new Set(plan.items.flatMap((i) => [...i.component.binding.fields, ...i.component.binding.filters.map((f) => f.field), ...(i.component.type === 'dataKpi' && i.component.calc.field ? [i.component.calc.field] : [])]));
    for (const bad of ['Secret', 'Unticked', 'ID']) expect(used.has(bad)).toBe(false);
    // the wizard's column choice narrows further
    const narrow = planDashboard(src(), ['Title', 'Amount']);
    expect(narrow.items.map((i) => i.id)).toEqual(['kpi:rows', 'kpi:number:Amount', 'table', 'cards']);
  });

  it('every planned and built component is in design-preview (never snapshot or live)', () => {
    const plan = planDashboard(src());
    expect(plan.items.every((i) => i.component.binding.mode === 'design-preview')).toBe(true);
    for (const layout of DASHBOARD_LAYOUTS) {
      const built = dataLeaves(buildDashboard(plan, layout, { hasH1: false, idGen: seq() }));
      expect(built.length).toBe(plan.items.filter((i) => i.enabled).length);
      expect(built.every((c) => c.binding.mode === 'design-preview' && c.binding.snapshot === undefined)).toBe(true);
    }
  });

  it('caps KPIs and charts, averages a percentage, counts Yes as a filtered count', () => {
    const plan = planDashboard(src());
    const kpis = plan.items.filter((i) => i.kind === 'kpi');
    expect(kpis.length).toBeLessThanOrEqual(MAX_PLAN_KPIS);
    expect(plan.items.filter((i) => i.kind === 'chart').length).toBeLessThanOrEqual(MAX_PLAN_CHARTS);
    expect(kpis.map((i) => i.id)).toEqual(['kpi:rows', 'kpi:number:Amount', 'kpi:number:Budget', 'kpi:number:Pct']);
    const pct = kpis.find((i) => i.id === 'kpi:number:Pct')!.component as DataKpiComponent;
    expect(pct.calc).toEqual({ fn: 'average', field: 'Pct' });
    const yes = planDashboard(src(['Title', 'Ok'])).items.find((i) => i.id === 'kpi:yes:Ok')!.component as DataKpiComponent;
    expect(yes.calc.fn).toBe('count');
    expect(yes.binding.filters).toEqual([{ field: 'Ok', op: 'equals', value: true }]);
  });

  it('turns cards on only with a text and a choice column', () => {
    expect(planDashboard(src()).items.find((i) => i.kind === 'cards')!.enabled).toBe(true);
    expect(planDashboard(src(['Title', 'Amount'])).items.find((i) => i.kind === 'cards')!.enabled).toBe(false);
    expect(planDashboard(src(['Status', 'Amount'])).items.some((i) => i.kind === 'cards')).toBe(false);
  });

  it('builds one heading (level 2 under an existing H1) and sections in existing layouts', () => {
    const plan = planDashboard(src());
    const a = buildDashboard(plan, 'kpi-row-2-1', { hasH1: true, idGen: seq() });
    expect(a[0]).toMatchObject({ type: 'heading', level: 2, text: 'Synthetic list dashboard' });
    expect(a.slice(1).map((c) => (c.type === 'section' ? c.layout : c.type))).toEqual(['grid', 'columns-2-1', 'stack']);
    const side = a.find((c) => c.type === 'section' && c.layout === 'columns-2-1');
    expect(side?.type === 'section' && side.children[1]).toMatchObject({ type: 'dataCards', columns: 1, maxCards: 6 });
    const b = buildDashboard(plan, 'stacked', { hasH1: false, idGen: seq() });
    expect(b[0]).toMatchObject({ type: 'heading', level: 1 });
    expect(b.slice(1).map((c) => (c.type === 'section' ? c.layout : c.type))).toEqual(['stack']);
    const c = buildDashboard(plan, 'kpi-row-grid', { hasH1: false, idGen: seq() });
    expect(c.slice(1).map((x) => (x.type === 'section' ? x.layout : x.type))).toEqual(['grid', 'columns-2', 'stack']);
    // fresh, unique ids
    const ids = [...leaves(a).map((x) => x.id), ...a.filter((x) => x.type === 'section').map((x) => x.id)];
    expect(new Set(ids).size).toBe(ids.length);
    // disabling everything leaves only the heading
    expect(buildDashboard({ ...plan, items: plan.items.map((i) => ({ ...i, enabled: false })) }, 'kpi-row-2-1', { hasH1: false, idGen: seq() })).toHaveLength(1);
  });

  it('retargets a KPI or chart to another fitting approved column, and refuses the rest', () => {
    const s = src();
    const plan = planDashboard(s);
    const k = plan.items.find((i) => i.id === 'kpi:number:Amount')!;
    expect(retargetOptions(k, s).map((f) => f.internalName)).toEqual(['Amount', 'Budget', 'Pct', 'Extra']);
    const moved = retargetItem(k, s, 'Extra');
    expect((moved.component as DataKpiComponent).calc).toEqual({ fn: 'sum', field: 'Extra' });
    expect(retargetItem(k, s, 'Title')).toBe(k);
    expect(retargetItem(k, s, 'Unticked')).toBe(k);
    expect(retargetOptions(plan.items[0]!, s)).toEqual([]);
  });

  it('insert-many is one undo step', () => {
    const p = emptyProject();
    const built = buildDashboard(planDashboard(src()), 'kpi-row-2-1', { hasH1: true, idGen: seq() });
    let h = initHistory(p);
    h = historyReducer(h, { type: 'insert-many', components: built });
    expect(h.present.page.components.length).toBe(p.page.components.length + built.length);
    h = historyReducer(h, { type: 'undo' });
    expect(h.present.page.components).toEqual(p.page.components);
    // after a top-level id
    const first = p.page.components[0]!.id;
    const h2 = historyReducer(initHistory(p), { type: 'insert-many', components: built, afterId: first });
    expect(h2.present.page.components[1]!.id).toBe(built[0]!.id);
  });
});

describe('dataKpi extras (D-055): icon, badge, target progress', () => {
  const s = src();
  const rows: StudioRecord[] = [1, 2, 3].map((i) => ({ id: String(i), values: { Title: `Item ${i}`, Status: 'Open', Amount: i * 10 } }));
  const preview: PreviewSample = { rows, partial: false, at: '2026-12-01T06:00:00.000Z' };
  const base: DataKpiComponent = { id: 'k', type: 'dataKpi', label: 'Amount', calc: { fn: 'sum', field: 'Amount' }, prefix: '', suffix: '', emptyText: 'No value', binding: { dataSourceId: 'dp1', fields: ['Amount'], filters: [], sorts: [], mode: 'snapshot' } };
  const rich: DataKpiComponent = { ...base, icon: 'target', badge: 'Q4', target: { value: 80, label: 'plan' } };
  const confirm = (c: DataKpiComponent): DataKpiComponent => ({ ...c, binding: { ...c.binding, snapshot: buildSnapshot(c, s, preview) } });
  const proj = (c: DataKpiComponent, preset: 'classic' | 'slate' = 'classic'): Project => {
    const p = emptyProject();
    return { ...p, page: { ...p.page, theme: { preset }, dataSources: [s], components: [...p.page.components, c] } };
  };

  it('kpiProgress clamps the bar and words the text', () => {
    expect(kpiProgress(60, { value: 80, label: 'plan' })).toEqual({ progress: 75, progressText: '75% of plan' });
    expect(kpiProgress(200, { value: 80 })).toEqual({ progress: 100, progressText: '250% of target' });
    expect(kpiProgress(-5, { value: 80 })!.progress).toBe(0);
    expect(kpiProgress(null, { value: 80 })).toBeNull();
    expect(kpiProgress(5, undefined)).toBeNull();
  });

  it('schema drops a bad icon or target instead of failing', () => {
    const r = DataKpiSchema.parse({ ...base, icon: '<svg>', target: { value: -1 } });
    expect(r.icon).toBeUndefined();
    expect(r.target).toBeUndefined();
  });

  it('view model carries progress; the snapshot export renders it with no script', () => {
    const c = confirm(rich);
    const vm = kpiViewModel(c, resolveData(c, [s], { target: 'export', previews: {}, connected: [] }));
    expect(vm).toMatchObject({ progress: 75, progressText: '75% of plan' });
    const html = renderPage(proj(c));
    expect(html).toContain('sphs-kpi--rich sphs-data-kpi');
    expect(html).toContain('sphs-kpi__badge">Q4<');
    expect(html).toContain('class="sphs-kpi__fill sphs-p-75"');
    expect(html).toContain('75% of plan');
    expect(html).toContain('aria-hidden="true"');
    expect(scanExport(html).scriptCount).toBe(0);
    expect(validateHtml(html).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('a KPI without extras keeps the old markup', () => {
    const html = renderPage(proj(confirm(base)));
    expect(html).not.toContain('sphs-kpi--rich');
    expect(html).not.toContain('sphs-kpi__progress');
  });

  it('card accents use theme tokens on non-classic themes only', () => {
    const cards = { id: 'c', type: 'dataCards' as const, caption: 'Cards', titleField: 'Title', statusField: 'Status', columns: 3 as const, density: 'comfortable' as const, statusAccent: true, maxCards: 12, emptyText: 'No items to show.', binding: { dataSourceId: 'dp1', fields: ['Title', 'Status'], filters: [], sorts: [], mode: 'snapshot' as const } };
    const withCards = (preset: 'classic' | 'slate') => {
      const c = { ...cards, binding: { ...cards.binding, snapshot: buildSnapshot(cards, s, preview) } };
      const p = emptyProject();
      return renderPage({ ...p, page: { ...p.page, theme: { preset }, dataSources: [s], components: [...p.page.components, c] } });
    };
    expect(withCards('classic')).not.toContain('.sphs-card__status{color');
    expect(withCards('slate')).toContain('.sphs-card__status{color');
  });
});
