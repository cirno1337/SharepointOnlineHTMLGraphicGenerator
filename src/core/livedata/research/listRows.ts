/**
 * RESEARCH ONLY (L1). Not imported by the editor, the exporter or any runtime. A defensive reader for the SharePoint
 * List LiveData result shape observed once in one tenant (`docs/research/sharepoint-list-livedata-observed.md`):
 *
 *   window.__LD_RESULTS__["list:<webUrl>/<listId>"] = { spItemUrl, format: "rows", content: "<JSON>" }
 *   content = { "headers": ["<internal name>", ...], "rows": [["<string>", ...], ...] }
 *
 * The host delivers EVERY field and EVERY row (observed: 78 fields, 23 of 23 rows, all cells strings). The reader
 * therefore projects to the caller's allow-listed fields immediately and never keeps the others, and it bounds the
 * content size and the number of rows. Values stay plain strings (inert text); typing happens later through the
 * existing schema-driven normalization (`normalizeItems`) so no second data model is introduced.
 */
import { INTERNAL_NAME_RE } from '../../data/types';

export const LIST_ROWS_FORMAT = 'rows';
export const MAX_LIST_CONTENT_CHARS = 4_000_000;
export const MAX_LIST_HEADERS = 500;
export const MAX_LIST_ROWS = 5_000;
export const MAX_CELL_CHARS = 100_000;

const FORBIDDEN = new Set(['__proto__', 'constructor', 'prototype']);

export type ListRowsError = 'no-result' | 'host-error' | 'wrong-format' | 'content-too-large' | 'malformed-json' | 'bad-headers' | 'duplicate-headers' | 'bad-row' | 'too-many-rows';

export type ListRowsResult =
  | { ok: true; fields: string[]; items: Record<string, string>[]; totalRows: number; truncated: boolean; missingFields: string[] }
  | { ok: false; error: ListRowsError; detail?: string };

export interface ListRowsOptions {
  /** Internal names Studio is allowed to keep; everything else is dropped on read. */
  includeFields: readonly string[];
  maxRows?: number;
}

function fail(error: ListRowsError, detail?: string): ListRowsResult {
  return detail === undefined ? { ok: false, error } : { ok: false, error, detail };
}

/** `raw` is the value found at `__LD_RESULTS__[spItemUrl]` (or undefined). */
export function readListRows(raw: unknown, o: ListRowsOptions): ListRowsResult {
  if (raw === undefined || raw === null) return fail('no-result');
  if (typeof raw !== 'object') return fail('wrong-format');
  const r = raw as { format?: unknown; content?: unknown; error?: unknown; errorCode?: unknown };
  if (r.error !== undefined && r.error !== null) return fail('host-error', typeof r.errorCode === 'string' ? r.errorCode.slice(0, 60) : undefined);
  if (r.format !== LIST_ROWS_FORMAT) return fail('wrong-format');
  if (typeof r.content !== 'string') return fail('malformed-json');
  if (r.content.length > MAX_LIST_CONTENT_CHARS) return fail('content-too-large');
  let parsed: unknown;
  try {
    parsed = JSON.parse(r.content);
  } catch {
    return fail('malformed-json');
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return fail('malformed-json');
  const { headers, rows } = parsed as { headers?: unknown; rows?: unknown };
  if (!Array.isArray(headers) || headers.length === 0 || headers.length > MAX_LIST_HEADERS) return fail('bad-headers');
  if (!headers.every((h) => typeof h === 'string' && INTERNAL_NAME_RE.test(h) && !FORBIDDEN.has(h))) return fail('bad-headers');
  if (new Set(headers).size !== headers.length) return fail('duplicate-headers');
  if (!Array.isArray(rows)) return fail('bad-row');
  const maxRows = Math.min(o.maxRows ?? MAX_LIST_ROWS, MAX_LIST_ROWS);
  if (rows.length > MAX_LIST_ROWS) return fail('too-many-rows');

  const hs = headers as string[];
  const keep = o.includeFields.filter((f) => hs.includes(f) && !FORBIDDEN.has(f));
  const missingFields = o.includeFields.filter((f) => !hs.includes(f));
  const idx = keep.map((f) => hs.indexOf(f));
  const items: Record<string, string>[] = [];
  for (const row of rows.slice(0, maxRows)) {
    if (!Array.isArray(row) || row.length !== hs.length) return fail('bad-row');
    const item = Object.create(null) as Record<string, string>;
    keep.forEach((f, i) => {
      const v: unknown = row[idx[i] as number];
      // observed: every cell is a string; anything else is treated as text (null/undefined become empty)
      const s = v === null || v === undefined ? '' : typeof v === 'string' ? v : typeof v === 'number' || typeof v === 'boolean' ? String(v) : '';
      item[f] = s.length > MAX_CELL_CHARS ? s.slice(0, MAX_CELL_CHARS) : s;
    });
    items.push(item);
  }
  return { ok: true, fields: keep, items, totalRows: rows.length, truncated: rows.length > maxRows, missingFields };
}
