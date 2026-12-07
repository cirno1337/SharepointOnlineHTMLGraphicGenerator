import { newId, SectionComponentSchema, type Component, type LeafComponent } from '../project';
import type { DataComponent, DataKpiComponent } from './binding';
import { chartRecommendations } from './dashboard';
import { draftCards, draftTable } from './drafts';
import type { DataSource, StudioField } from './types';

/**
 * Dashboard Generation Wizard (TP-002, D-054). Pure and deterministic: the plan is built from the schema and the
 * author's column selection only, never from rows. Only approved fields (ticked for reading, not system, not hidden)
 * are used, and every generated data component starts in design preview: nothing is exported until the author
 * chooses Snapshot (with confirmation) or Live. `listDashboardTemplate` (dashboard.ts) is unchanged.
 */
export type PlanKind = 'kpi' | 'chart' | 'table' | 'cards';

export interface PlanItem {
  /** Stable id of the rule that produced the item (same schema and selection = same ids). */
  id: string;
  kind: PlanKind;
  title: string;
  why: string;
  enabled: boolean;
  component: DataComponent;
}

export interface DashboardPlan {
  sourceId: string;
  title: string;
  items: PlanItem[];
}

export const DASHBOARD_LAYOUTS = ['stacked', 'kpi-row-2-1', 'kpi-row-grid'] as const;
export type DashboardLayout = (typeof DASHBOARD_LAYOUTS)[number];
export const DASHBOARD_LAYOUT_LABELS: Record<DashboardLayout, { title: string; description: string }> = {
  stacked: { title: 'Stacked', description: 'Everything in one column, in plan order.' },
  'kpi-row-2-1': { title: 'KPI row + main and side', description: 'KPIs in a row, then a wide chart with a narrow side panel, then the table.' },
  'kpi-row-grid': { title: 'KPI row + grid', description: 'KPIs in a row, charts side by side, then the table.' },
};

export const MAX_PLAN_KPIS = 4;
export const MAX_PLAN_CHARTS = 2;
const NUMBER = ['number', 'currency'];
const TITLE_LIKE = ['text'];

export function approvedFields(source: DataSource, selected?: readonly string[]): StudioField[] {
  const want = selected ? new Set(selected) : null;
  return source.schema.fields.filter((f) => !f.system && !f.hidden && source.fieldSettings[f.internalName]?.include === true && (!want || want.has(f.internalName)));
}

function preview(source: DataSource, fields: string[]) {
  return { dataSourceId: source.id, fields, filters: [], sorts: [], mode: 'design-preview' as const };
}

function kpi(id: string, source: DataSource, label: string, calc: DataKpiComponent['calc'], fields: string[], filters: DataKpiComponent['binding']['filters'] = []): DataKpiComponent {
  return { id, type: 'dataKpi', label, calc, prefix: '', suffix: '', emptyText: 'No value', binding: { ...preview(source, fields), filters } };
}

/** The KPI calculation that fits a number column: average for a percentage, a total otherwise. */
function numberKpi(id: string, source: DataSource, f: StudioField): { component: DataKpiComponent; title: string; why: string } {
  const pct = f.metadata?.format === 'percentage';
  const fn = pct ? 'average' : 'sum';
  const title = pct ? `${f.displayName} (average)` : `${f.displayName} (total)`;
  const why = pct ? `${f.displayName} is a percentage column: the average is more meaningful than a total.` : `${f.displayName} is a ${f.type === 'currency' ? 'currency' : 'number'} column: the total of all rows.`;
  return { component: kpi(id, source, title, { fn, field: f.internalName }, [f.internalName]), title, why };
}

/** Builds the plan. `selected` narrows the approved fields further (the wizard's column choice). */
export function planDashboard(source: DataSource, selected?: readonly string[]): DashboardPlan {
  const fs = approvedFields(source, selected);
  const names = fs.map((f) => f.internalName);
  const items: PlanItem[] = [];
  let n = 0;
  const cid = () => `plan-${++n}`;
  items.push({ id: 'kpi:rows', kind: 'kpi', title: 'Rows', why: 'The number of rows: always available.', enabled: true, component: kpi(cid(), source, 'Rows', { fn: 'count' }, []) });
  for (const f of fs.filter((x) => NUMBER.includes(x.type))) {
    if (items.filter((i) => i.kind === 'kpi').length >= MAX_PLAN_KPIS) break;
    const k = numberKpi(cid(), source, f);
    items.push({ id: `kpi:number:${f.internalName}`, kind: 'kpi', title: k.title, why: k.why, enabled: true, component: k.component });
  }
  const bool = fs.find((f) => f.type === 'boolean');
  if (bool && items.filter((i) => i.kind === 'kpi').length < MAX_PLAN_KPIS) {
    const title = `${bool.displayName}: Yes`;
    items.push({ id: `kpi:yes:${bool.internalName}`, kind: 'kpi', title, why: `${bool.displayName} is a Yes/No column: the number of rows marked Yes (set a target to show it as progress).`, enabled: true, component: kpi(cid(), source, title, { fn: 'count' }, [bool.internalName], [{ field: bool.internalName, op: 'equals', value: true }]) });
  }
  for (const r of chartRecommendations(source, names).slice(0, MAX_PLAN_CHARTS)) {
    items.push({ id: `chart:${r.id}`, kind: 'chart', title: r.title, why: r.why, enabled: true, component: { ...r.chart, id: cid() } });
  }
  if (names.length) {
    const t = draftTable(source, names);
    items.push({ id: 'table', kind: 'table', title: `${source.displayName}: items`, why: `A table of the selected columns (up to ${t.binding.fields.length}).`, enabled: true, component: { ...t, id: cid(), caption: `${source.displayName}: items` } });
  }
  const titleLike = fs.find((f) => TITLE_LIKE.includes(f.type));
  const status = fs.find((f) => f.type === 'choice');
  if (titleLike) {
    const c = draftCards(source, names);
    const both = !!status;
    items.push({ id: 'cards', kind: 'cards', title: `${source.displayName}: cards`, why: both ? `${titleLike.displayName} gives each card a title and ${status.displayName} a status.` : `Cards need a title and a status (choice) column; no choice column is selected, so cards are off by default.`, enabled: both, component: { ...c, id: cid(), caption: `${source.displayName}: cards` } });
  }
  return { sourceId: source.id, title: `${source.displayName} dashboard`, items };
}

/** Points a KPI or chart item at another approved column (the wizard's column picker). Returns the item unchanged if the column does not fit. */
export function retargetItem(item: PlanItem, source: DataSource, field: string): PlanItem {
  const f = approvedFields(source).find((x) => x.internalName === field);
  if (!f) return item;
  const c = item.component;
  if (c.type === 'dataKpi' && c.calc.field && NUMBER.includes(f.type)) {
    const k = numberKpi(c.id, source, f);
    return { ...item, title: k.title, why: k.why, component: { ...k.component, label: k.title } };
  }
  if (c.type === 'dataChart') {
    if (f.type === 'attachments' || f.type === 'json') return item;
    const chart = { ...c.chart, groupBy: f.internalName, ...(f.type === 'date' || f.type === 'datetime' ? { bucket: c.chart.bucket ?? ('month' as const) } : { bucket: undefined }) };
    if (chart.bucket === undefined) delete (chart as { bucket?: unknown }).bucket;
    const fields = [f.internalName, ...(chart.agg !== 'count' && chart.valueField ? [chart.valueField] : [])];
    const caption = chart.agg === 'count' ? `Rows by ${f.displayName}` : c.caption;
    return { ...item, title: caption, component: { ...c, caption, chart, binding: { ...c.binding, fields } } };
  }
  return item;
}

/** Columns the picker offers for an item (approved fields of a fitting type). */
export function retargetOptions(item: PlanItem, source: DataSource): StudioField[] {
  const fs = approvedFields(source);
  const c = item.component;
  if (c.type === 'dataKpi') return c.calc.field ? fs.filter((f) => NUMBER.includes(f.type)) : [];
  if (c.type === 'dataChart') return fs.filter((f) => ['choice', 'text', 'person', 'lookup', 'boolean', 'date', 'datetime'].includes(f.type));
  return [];
}

export interface BuildOptions {
  /** The page already has a level-1 heading: the dashboard heading becomes level 2. */
  hasH1: boolean;
  /** Id generator (tests pass a deterministic one). */
  idGen?: () => string;
}

function section(id: string, layout: 'stack' | 'columns-2' | 'columns-3' | 'grid' | 'columns-2-1', children: LeafComponent[]): Component {
  return SectionComponentSchema.parse({ id, type: 'section', title: '', layout, children });
}

function kpiRowLayout(n: number): 'columns-2' | 'columns-3' | 'grid' | 'stack' {
  return n <= 1 ? 'stack' : n === 2 ? 'columns-2' : n === 3 ? 'columns-3' : 'grid';
}

/** Turns the enabled plan items into page components: one heading and sections in existing layouts. */
export function buildDashboard(plan: DashboardPlan, layout: DashboardLayout, opts: BuildOptions): Component[] {
  const id = opts.idGen ?? newId;
  const enabled = plan.items.filter((i) => i.enabled).map((i) => ({ ...i, component: { ...i.component, id: id(), binding: { ...i.component.binding, mode: 'design-preview' as const } } as DataComponent }));
  const of = (k: PlanKind) => enabled.filter((i) => i.kind === k).map((i) => i.component as LeafComponent);
  const kpis = of('kpi');
  const charts = of('chart');
  const tables = of('table');
  const cards = of('cards');
  const out: Component[] = [{ id: id(), type: 'heading', level: opts.hasH1 ? 2 : 1, text: plan.title }];
  if (enabled.length === 0) return out;
  if (layout === 'stacked') {
    out.push(section(id(), 'stack', [...kpis, ...charts, ...cards, ...tables]));
    return out;
  }
  if (kpis.length) out.push(section(id(), kpiRowLayout(kpis.length), kpis));
  if (layout === 'kpi-row-2-1') {
    const main = charts[0];
    const side = cards[0] ?? charts[1];
    const used = new Set<LeafComponent>();
    if (main && side) {
      // the side column is narrow: cards there get one column (V08-T16 showed three columns breaking words)
      const narrowSide = side.type === 'dataCards' ? ({ ...side, columns: 1, maxCards: Math.min(side.maxCards, 6) } as LeafComponent) : side;
      out.push(section(id(), 'columns-2-1', [main, narrowSide]));
      used.add(main).add(side);
    }
    const rest = [...charts, ...cards, ...tables].filter((c) => !used.has(c));
    if (rest.length) out.push(section(id(), 'stack', rest));
    return out;
  }
  if (charts.length) out.push(section(id(), charts.length === 1 ? 'stack' : 'columns-2', charts));
  const rest = [...cards, ...tables];
  if (rest.length) out.push(section(id(), 'stack', rest));
  return out;
}
