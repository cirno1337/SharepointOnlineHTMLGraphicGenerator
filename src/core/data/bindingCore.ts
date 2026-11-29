import type { AggFn } from './transform';
import type { StudioField, StudioFieldType } from './types';
import type { DataComponent } from './binding';

/** Zod-free binding helpers shared by the editor and the List LiveData runtime bundle. */
export const MAX_COMPONENT_ROWS = 25;
export const MAX_CARDS = 12;
/** Live rows a table may render at once (the transform runs on every delivered row; rendering is bounded). */
export const MAX_LIVE_TABLE_ROWS = 100;

/** Field names a component needs from the rows (display, calculation, filters, sorting). */
export function neededFields(c: DataComponent): string[] {
  const names = new Set<string>(c.binding.fields);
  if (c.type === 'dataKpi' && c.calc.field) names.add(c.calc.field);
  if (c.type === 'dataCards') for (const n of [c.titleField, c.subtitleField, c.bodyField, c.statusField, c.metaField]) if (n) names.add(n);
  for (const f of c.binding.filters) names.add(f.field);
  for (const s of c.binding.sorts) names.add(s.field);
  return [...names];
}

export const NUMERIC: StudioFieldType[] = ['number', 'currency', 'counter'];
export const DATES: StudioFieldType[] = ['date', 'datetime'];
export const TEXTLIKE: StudioFieldType[] = ['text', 'long-text', 'choice', 'multi-choice', 'person', 'multi-person', 'lookup', 'multi-lookup', 'url'];

/** Aggregations that are valid for a column. "count" (rows) needs no column and is always available. */
export function validAggregations(f: Pick<StudioField, 'type'> | undefined): AggFn[] {
  if (!f) return ['count'];
  if (NUMERIC.includes(f.type)) return ['count', 'count-non-empty', 'sum', 'average', 'min', 'max'];
  if (DATES.includes(f.type)) return ['count', 'count-non-empty', 'min', 'max'];
  if (TEXTLIKE.includes(f.type)) return ['count', 'count-non-empty', 'distinct-count'];
  if (f.type === 'boolean') return ['count', 'count-non-empty'];
  return ['count'];
}

export function isCalcValid(fn: AggFn, f: Pick<StudioField, 'type'> | undefined): boolean {
  if (fn === 'count') return true;
  return !!f && validAggregations(f).includes(fn);
}

