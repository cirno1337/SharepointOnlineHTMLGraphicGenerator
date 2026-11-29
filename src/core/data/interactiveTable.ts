import { sortRecords, type SortSpec } from './transform';
import type { StudioDataSetSchema, StudioField, StudioRecord } from './types';
import { formatValue } from './viewModel';

/**
 * Interactive table state (Interactive Safe, live list tables): client-side search, sort and pagination over rows
 * that are ALREADY projected to the component's fields. Pure function shared by the page runtime and the tests; it
 * never reads a field outside `fields` and makes no network call.
 */
export const PAGE_SIZES = [10, 25, 50] as const;
export type PageSize = (typeof PAGE_SIZES)[number];
export const MAX_SEARCH_CHARS = 200;

export interface InteractiveQuery {
  search: string;
  sort?: { field: string; direction: 'asc' | 'desc' };
  page: number;
  pageSize: PageSize;
}

export interface InteractiveTableState {
  columns: { name: string; header: string; sort?: 'ascending' | 'descending' }[];
  rows: string[][];
  matched: number;
  total: number;
  page: number;
  pageCount: number;
  firstShown: number;
  lastShown: number;
  status: string;
}

/** Formatted cells per record, computed once per table (audit M5: no re-formatting on every keystroke). */
export type CellCache = WeakMap<StudioRecord, string[]>;

export function interactiveTableState(records: StudioRecord[], fields: StudioField[], schema: StudioDataSetSchema, q: InteractiveQuery, lang = 'en', cache: CellCache = new WeakMap()): InteractiveTableState {
  const allowed = new Set(fields.map((f) => f.internalName));
  const needle = q.search.slice(0, MAX_SEARCH_CHARS).trim().toLowerCase();
  const text = (rec: StudioRecord) => {
    let cells = cache.get(rec);
    if (!cells) {
      cells = fields.map((f) => formatValue(f, rec.values[f.internalName], lang));
      cache.set(rec, cells);
    }
    return cells;
  };
  let rows = records.map((r) => ({ r, cells: text(r) }));
  if (needle) rows = rows.filter((x) => x.cells.some((c) => c.toLowerCase().includes(needle)));
  const sort = q.sort && allowed.has(q.sort.field) ? q.sort : undefined;
  if (sort) {
    const order = sortRecords(
      rows.map((x) => x.r),
      schema,
      [{ field: sort.field, direction: sort.direction } as SortSpec],
    );
    const pos = new Map(order.map((r, i) => [r, i]));
    rows.sort((a, b) => (pos.get(a.r) as number) - (pos.get(b.r) as number));
  }
  const pageSize = (PAGE_SIZES as readonly number[]).includes(q.pageSize) ? q.pageSize : 25;
  const pageCount = Math.max(1, Math.ceil(rows.length / pageSize));
  const page = Math.min(Math.max(1, Math.floor(q.page) || 1), pageCount);
  const start = (page - 1) * pageSize;
  const shown = rows.slice(start, start + pageSize);
  const firstShown = shown.length ? start + 1 : 0;
  const lastShown = start + shown.length;
  const status = rows.length === 0 ? (needle ? 'No rows match the search.' : 'No rows to show.') : `Showing ${firstShown}–${lastShown} of ${rows.length}${needle ? ` matching` : ''} row${rows.length === 1 ? '' : 's'}${needle ? ` (${records.length} in total)` : ''}. Page ${page} of ${pageCount}.`;
  return {
    columns: fields.map((f) => ({ name: f.internalName, header: f.displayName || f.internalName, ...(sort && sort.field === f.internalName ? { sort: sort.direction === 'asc' ? ('ascending' as const) : ('descending' as const) } : {}) })),
    rows: shown.map((x) => x.cells),
    matched: rows.length,
    total: records.length,
    page,
    pageCount,
    firstShown,
    lastShown,
    status,
  };
}
