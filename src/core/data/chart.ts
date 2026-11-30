import type { ChartPalette, DataChartComponent } from './binding';
import { isBlank } from './transform';
import type { StudioDataSetSchema, StudioField, StudioRecord, StudioValue } from './types';
import { formatCount, formatValue, type Resolved } from './viewModel';

/**
 * Chart foundation (local, provider-neutral). Groups records by one field and aggregates per group. Rendered by
 * export/renderChart.ts as a static, script-free SVG plus a data table, so it needs no CDN, no Chart.js and no runtime.
 * Bounded: at most MAX_CATEGORIES groups (the rest are summed into "Other"); missing group values are counted as
 * "(blank)" and reported.
 */
export const CHART_TYPES = ['bar', 'line', 'doughnut'] as const;
export type ChartType = (typeof CHART_TYPES)[number];
export const CHART_AGGS = ['count', 'sum', 'average', 'min', 'max'] as const;
export type ChartAgg = (typeof CHART_AGGS)[number];
export const MAX_CATEGORIES = 12;
export const CHART_BUCKETS = ['day', 'month', 'year'] as const;
export type ChartBucket = (typeof CHART_BUCKETS)[number];

/**
 * Date group key: ISO instants by their UTC date, civil (regional, zone-less) values and date-only values by their
 * written date, so a wall-clock date is never moved by a time zone. Anything else is not a date: null (shown as text).
 */
export function dateBucket(v: StudioValue | undefined, bucket: ChartBucket): string | null {
  if (typeof v !== 'string' || !/^\d{4}-\d{2}-\d{2}/.test(v)) return null;
  let day = v.slice(0, 10);
  if (/[zZ]$|[+-]\d{2}:\d{2}$/.test(v)) {
    const t = new Date(v);
    if (Number.isNaN(t.getTime())) return null;
    day = t.toISOString().slice(0, 10);
  }
  return bucket === 'year' ? day.slice(0, 4) : bucket === 'month' ? day.slice(0, 7) : day;
}



export interface ChartSpec {
  type: ChartType;
  title: string;
  description?: string;
  groupBy: string;
  agg: ChartAgg;
  /** Required for sum, average, min, max: a numeric field. */
  valueField?: string;
  /** Date and date-time grouping only: one group per day, month or year (civil values keep their wall-clock date). */
  bucket?: ChartBucket;
  /** Bar and doughnut: largest first (default) or in group order. Line charts always follow group order. */
  order?: 'value' | 'label';
  /** Maximum groups drawn (2..12, default 12). */
  maxCategories?: number;
  palette?: ChartPalette;
}

export interface ChartPoint {
  label: string;
  value: number;
  text: string;
}

export type ChartViewModel =
  | { ok: true; title: string; description?: string; palette?: ChartPalette; type: ChartType; points: ChartPoint[]; total: number; blankGroups: number; otherGroups: number; summary: string; valueLabel: string; groupLabel: string }
  | { ok: false; title: string; message: string };

const NUMERIC = new Set(['number', 'currency', 'counter']);

function num(v: StudioValue): number | null {
  return typeof v === 'number' && Number.isFinite(v) ? v : null;
}

export function chartViewModel(records: StudioRecord[], schema: StudioDataSetSchema, spec: ChartSpec, lang = 'en'): ChartViewModel {
  const g = schema.fields.find((f) => f.internalName === spec.groupBy);
  if (!g) return { ok: false, title: spec.title, message: 'The grouping column is not in the data source.' };
  let vf: StudioField | undefined;
  if (spec.agg !== 'count') {
    vf = spec.valueField ? schema.fields.find((f) => f.internalName === spec.valueField) : undefined;
    if (!vf || !NUMERIC.has(vf.type)) return { ok: false, title: spec.title, message: 'Sum, average, minimum and maximum need a number column.' };
  }
  const groups = new Map<string, number[]>();
  const order = new Map<string, string | number>();
  let blank = 0;
  for (const r of records) {
    const raw = r.values[g.internalName] ?? null;
    const bucketed = spec.bucket && (g.type === 'date' || g.type === 'datetime') ? dateBucket(raw, spec.bucket) : null;
    const key = isBlank(raw) ? '(blank)' : (bucketed ?? formatValue(g, raw, lang));
    if (key === '(blank)') blank++;
    if (!order.has(key)) order.set(key, typeof raw === 'number' || typeof raw === 'string' ? raw : key);
    const list = groups.get(key) ?? [];
    if (spec.agg === 'count') list.push(1);
    else {
      const n = num(r.values[(vf as StudioField).internalName] ?? null);
      if (n !== null) list.push(n);
    }
    groups.set(key, list);
  }
  const agg = (xs: number[]): number | null => {
    if (spec.agg === 'count') return xs.length;
    if (xs.length === 0) return null;
    if (spec.agg === 'sum') return xs.reduce((a, b) => a + b, 0);
    if (spec.agg === 'average') return xs.reduce((a, b) => a + b, 0) / xs.length;
    return spec.agg === 'min' ? Math.min(...xs) : Math.max(...xs);
  };
  let pts = [...groups.entries()].map(([label, xs]) => ({ label, value: agg(xs) })).filter((p): p is { label: string; value: number } => p.value !== null && Number.isFinite(p.value));
  // stable, readable order: largest first for bar/doughnut, label order for line
  const ord = (l: string) => (l === '(blank)' ? '\uffff' : (order.get(l) ?? l));
  const cmp = (a: string | number, b: string | number) => (typeof a === 'number' && typeof b === 'number' ? a - b : String(a) < String(b) ? -1 : String(a) > String(b) ? 1 : 0);
  pts = spec.type === 'line' || spec.order === 'label' ? pts.sort((a, b) => cmp(ord(a.label), ord(b.label))) : pts.sort((a, b) => b.value - a.value || (a.label < b.label ? -1 : 1));
  const maxCats = Math.min(MAX_CATEGORIES, Math.max(2, Math.floor(spec.maxCategories ?? MAX_CATEGORIES)));
  let other = 0;
  if (pts.length > maxCats && (spec.agg === 'count' || spec.agg === 'sum')) {
    const rest = pts.slice(maxCats - 1);
    other = rest.length;
    pts = [...pts.slice(0, maxCats - 1), { label: 'Other', value: rest.reduce((a, b) => a + b.value, 0) }];
  } else if (pts.length > maxCats) {
    other = pts.length - maxCats;
    pts = pts.slice(0, maxCats);
  }
  if (spec.type === 'doughnut' && pts.some((p) => p.value < 0)) return { ok: false, title: spec.title, message: 'A doughnut chart cannot show negative values.' };
  const text = (v: number) => (spec.agg === 'count' ? formatCount(v, lang) : formatValue(vf, Math.round(v * 100) / 100, lang));
  const points = pts.map((p) => ({ ...p, text: text(p.value) }));
  const valueLabel = spec.agg === 'count' ? 'Count of rows' : `${{ sum: 'Sum', average: 'Average', min: 'Minimum', max: 'Maximum' }[spec.agg]} of ${vf?.displayName ?? ''}`;
  const top = points[0];
  const summary =
    points.length === 0
      ? 'No data to chart.'
      : `${valueLabel} by ${g.displayName}: ${points.length} group${points.length === 1 ? '' : 's'}${top && spec.type !== 'line' ? `; highest ${top.label} (${top.text})` : ''}${other ? `; ${other} more group${other === 1 ? '' : 's'} ${spec.agg === 'count' || spec.agg === 'sum' ? 'combined as Other' : 'not shown'}` : ''}${blank ? `; ${blank} row${blank === 1 ? '' : 's'} without a ${g.displayName}` : ''}.`;
  return {
    ok: true,
    title: spec.title,
    ...(spec.description ? { description: spec.description } : {}),
    ...(spec.palette ? { palette: spec.palette } : {}),
    type: spec.type,
    points,
    total: records.length,
    blankGroups: blank,
    otherGroups: other,
    summary,
    valueLabel,
    groupLabel: g.displayName,
  };
}

/**
 * A page chart component (dataChart) from its resolved rows: preview, snapshot or live. The provenance note says
 * where the numbers come from, like the KPI and the table do.
 */
export function chartComponentViewModel(c: DataChartComponent, r: Resolved, lang = 'en'): { vm: ChartViewModel; note: string } {
  const title = c.caption || 'Chart';
  if (!r.schema || (r.state !== 'ready' && r.state !== 'empty')) return { vm: { ok: false, title, message: r.message || 'This chart could not be drawn.' }, note: '' };
  if (r.records.length === 0) return { vm: { ok: false, title, message: c.emptyText }, note: '' };
  const vm = chartViewModel(
    r.records,
    r.schema,
    {
      type: c.chart.kind,
      title,
      ...(c.description ? { description: c.description } : {}),
      groupBy: c.chart.groupBy,
      agg: c.chart.agg,
      ...(c.chart.valueField ? { valueField: c.chart.valueField } : {}),
      ...(c.chart.bucket ? { bucket: c.chart.bucket } : {}),
      ...(c.chart.order ? { order: c.chart.order } : {}),
      ...(c.chart.maxCategories !== undefined ? { maxCategories: c.chart.maxCategories } : {}),
      ...(c.chart.palette ? { palette: c.chart.palette } : {}),
    },
    lang,
  );
  const n = r.records.length;
  const rows = `${n} row${n === 1 ? '' : 's'}`;
  const note =
    r.origin === 'live'
      ? r.mock
        ? `Mock LiveData preview from ${rows}; in SharePoint it is drawn from the LiveData rows currently delivered by SharePoint.`
        : `Drawn from the LiveData rows SharePoint currently delivered to you (${rows} after filters, ${r.rowsRead} delivered).`
      : `Based on a ${r.origin === 'snapshot' ? 'snapshot' : 'preview'} of ${r.rowsRead} row${r.rowsRead === 1 ? '' : 's'}${r.sample ? ' (a sample, not the whole list)' : ''}.`;
  return { vm, note };
}
