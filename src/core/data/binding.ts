import { z } from 'zod';
import type { AggFn, FilterOp } from './transform';
import { InternalNameSchema, type StudioFieldType } from './types';

/**
 * Provider-neutral data binding for page components (M5). A binding says WHICH data source, WHICH fields and WHICH
 * transforms; it never contains sample rows. The only rows a project may hold are an explicitly confirmed snapshot.
 *
 * mode:
 *  - design-preview: shown in Studio from memory-only sample rows; can never be exported;
 *  - snapshot: a normalized copy of the rows embedded after the user confirmed (the only exportable mode);
 *  - live: reserved. SharePoint List live data is experimental-disabled until its runtime contract is observed;
 *    the Excel LiveData contract is NOT assumed to apply to lists.
 */
export const BINDING_MODES = ['design-preview', 'snapshot', 'live'] as const;
import { MAX_CARDS, MAX_COMPONENT_ROWS } from './bindingCore';
export { MAX_CARDS, MAX_COMPONENT_ROWS };
export const MAX_SNAPSHOT_ROWS = 25;

export const FILTER_OPS = ['equals', 'not-equals', 'contains', 'starts-with', 'ends-with', 'is-blank', 'is-not-blank', 'gt', 'gte', 'lt', 'lte', 'before', 'after', 'between', 'includes'] as const satisfies readonly FilterOp[];

const FilterValueSchema = z.union([z.string().max(500), z.number().finite(), z.boolean(), z.null(), z.array(z.string().max(255)).max(50)]);
export const FilterSpecSchema = z.object({
  field: InternalNameSchema,
  op: z.enum(FILTER_OPS),
  value: FilterValueSchema.optional(),
  value2: FilterValueSchema.optional(),
});
export const SortSpecSchema = z.object({ field: InternalNameSchema, direction: z.enum(['asc', 'desc']), nulls: z.enum(['first', 'last']).optional() });

export const SnapshotRowSchema = z.object({
  id: z.string().max(64),
  values: z.record(InternalNameSchema, FilterValueSchema),
});
/** An explicitly confirmed, normalized copy of rows. Selected fields only, display text for people and lookups. */
export const SnapshotSchema = z.object({
  takenAt: z.string().max(40),
  confirmedAt: z.string().max(40),
  fields: z.array(InternalNameSchema).max(50),
  rows: z.array(SnapshotRowSchema).max(MAX_SNAPSHOT_ROWS),
  /** True when the source had more rows than were read. The snapshot is a sample, not the whole list. */
  partial: z.boolean(),
  /** The filters the rows were selected with. A snapshot is stale when the component's filters or columns change. */
  filtersKey: z.string().max(6000).default(''),
});
export type Snapshot = z.infer<typeof SnapshotSchema>;

export const DataBindingSchema = z.object({
  dataSourceId: z.string().min(1).max(64),
  fields: z.array(InternalNameSchema).max(50),
  filters: z.array(FilterSpecSchema).max(10).default([]),
  sorts: z.array(SortSpecSchema).max(3).default([]),
  mode: z.enum(BINDING_MODES).default('design-preview'),
  snapshot: SnapshotSchema.optional(),
});
export type DataBinding = z.infer<typeof DataBindingSchema>;

const text = (max: number) => z.string().max(max);
const baseId = { id: z.string().min(1).max(64) };

export const DataTableSchema = z.object({
  ...baseId,
  type: z.literal('dataTable'),
  caption: text(300),
  showHeader: z.boolean().default(true),
  density: z.enum(['dense', 'comfortable']).default('comfortable'),
  striped: z.boolean().default(false),
  maxRows: z.number().int().min(1).max(MAX_COMPONENT_ROWS).default(MAX_COMPONENT_ROWS),
  emptyText: text(200).default('No rows to show.'),
  /** Interactive Safe live tables only: client-side search, sorting and pages over the projected rows. */
  interactive: z
    .object({
      search: z.boolean().default(true),
      sortable: z.boolean().default(true),
      pageSize: z.union([z.literal(10), z.literal(25), z.literal(50)]).default(25),
    })
    .optional(),
  binding: DataBindingSchema,
});

export const AGG_FNS = ['count', 'count-non-empty', 'sum', 'average', 'min', 'max', 'distinct-count'] as const satisfies readonly AggFn[];
export const DataKpiSchema = z.object({
  ...baseId,
  type: z.literal('dataKpi'),
  label: text(200),
  calc: z.object({ fn: z.enum(AGG_FNS), field: InternalNameSchema.optional() }),
  prefix: text(20).default(''),
  suffix: text(20).default(''),
  emptyText: text(100).default('No value'),
  binding: DataBindingSchema,
  /** v0.8 (D-055) optional extras, configuration only. Same icon name rule as the static KPI (catalog checked by the validator). */
  icon: z.string().max(40).regex(/^[a-z0-9-]+$/).optional().catch(undefined),
  badge: text(40).optional(),
  /** Progress towards a target: shown as a bar plus "N% of target" text (never colour-only). No trend: the data has no comparison period. */
  target: z.object({ value: z.number().finite().positive(), label: text(40).optional() }).optional().catch(undefined),
});

export const DataCardsSchema = z.object({
  ...baseId,
  type: z.literal('dataCards'),
  caption: text(300),
  titleField: InternalNameSchema.optional(),
  subtitleField: InternalNameSchema.optional(),
  bodyField: InternalNameSchema.optional(),
  statusField: InternalNameSchema.optional(),
  metaField: InternalNameSchema.optional(),
  columns: z.number().int().min(1).max(4).default(3),
  density: z.enum(['compact', 'comfortable']).default('comfortable'),
  statusAccent: z.boolean().default(true),
  maxCards: z.number().int().min(1).max(MAX_CARDS).default(MAX_CARDS),
  emptyText: text(200).default('No items to show.'),
  binding: DataBindingSchema,
});

/**
 * Chart (bar, line, doughnut) grouped by one column. Static, script-free SVG plus a data table in snapshot exports; in
 * Live SharePoint List mode the List runtime draws the same SVG from the projected rows (textContent only).
 */
export const CHART_KINDS = ['bar', 'line', 'doughnut'] as const;
export const CHART_AGG_FNS = ['count', 'sum', 'average', 'min', 'max'] as const;
export const CHART_PALETTES = ['default', 'ocean', 'earth', 'high-contrast'] as const;
export type ChartPalette = (typeof CHART_PALETTES)[number];
export const DataChartSchema = z.object({
  ...baseId,
  type: z.literal('dataChart'),
  caption: text(300),
  description: text(400).optional(),
  chart: z.object({
    kind: z.enum(CHART_KINDS).default('bar'),
    groupBy: InternalNameSchema,
    agg: z.enum(CHART_AGG_FNS).default('count'),
    valueField: InternalNameSchema.optional(),
    /** date and date-time grouping only */
    bucket: z.enum(['day', 'month', 'year']).optional(),
    /** bar and doughnut: largest first (default) or in group order */
    order: z.enum(['value', 'label']).optional(),
    maxCategories: z.number().int().min(2).max(12).optional(),
    palette: z.enum(CHART_PALETTES).optional(),
  }),
  showTable: z.boolean().default(true),
  emptyText: text(200).default('No data to chart.'),
  binding: DataBindingSchema,
});

export type DataTableComponent = z.infer<typeof DataTableSchema>;
export type DataKpiComponent = z.infer<typeof DataKpiSchema>;
export type DataCardsComponent = z.infer<typeof DataCardsSchema>;
export type DataChartComponent = z.infer<typeof DataChartSchema>;
export type DataComponent = DataTableComponent | DataKpiComponent | DataCardsComponent | DataChartComponent;
export const DATA_COMPONENT_TYPES = ['dataTable', 'dataKpi', 'dataCards', 'dataChart'] as const;
export function isDataComponent(c: { type: string }): c is DataComponent {
  return (DATA_COMPONENT_TYPES as readonly string[]).includes(c.type);
}

import { DATES, NUMERIC, TEXTLIKE } from './bindingCore';
export { neededFields, validAggregations, isCalcValid, isChartValid } from './bindingCore';

/** Filter operators offered for a column type (never an operator that cannot work on it). */
export function validFilterOps(type: StudioFieldType): FilterOp[] {
  if (NUMERIC.includes(type)) return ['equals', 'not-equals', 'gt', 'lt', 'is-blank', 'is-not-blank'];
  if (DATES.includes(type)) return ['before', 'after', 'is-blank', 'is-not-blank'];
  if (type === 'boolean') return ['equals', 'not-equals', 'is-blank', 'is-not-blank'];
  if (type === 'multi-choice' || type === 'multi-person' || type === 'multi-lookup') return ['includes', 'contains', 'is-blank', 'is-not-blank'];
  if (TEXTLIKE.includes(type)) return ['equals', 'not-equals', 'contains', 'is-blank', 'is-not-blank'];
  return ['is-blank', 'is-not-blank'];
}

export const FILTER_OP_LABEL: Record<FilterOp, string> = {
  equals: 'equals',
  'not-equals': 'does not equal',
  contains: 'contains',
  'starts-with': 'starts with',
  'ends-with': 'ends with',
  'is-blank': 'is blank',
  'is-not-blank': 'is not blank',
  gt: 'is greater than',
  gte: 'is at least',
  lt: 'is less than',
  lte: 'is at most',
  before: 'is before',
  after: 'is after',
  between: 'is between',
  includes: 'includes',
};

export const AGG_LABEL: Record<AggFn, string> = {
  count: 'Count rows',
  'count-non-empty': 'Count non-empty',
  sum: 'Sum',
  average: 'Average',
  min: 'Minimum',
  max: 'Maximum',
  'distinct-count': 'Distinct count',
};

/** Typed filter value from the text the user entered, or undefined when it cannot be valid for the column. */
export function filterValueFor(type: StudioFieldType, raw: string): string | number | boolean | undefined {
  if (NUMERIC.includes(type)) {
    const n = Number(raw.trim());
    return raw.trim() !== '' && Number.isFinite(n) ? n : undefined;
  }
  if (type === 'boolean') return raw === 'true' ? true : raw === 'false' ? false : undefined;
  return raw;
}
