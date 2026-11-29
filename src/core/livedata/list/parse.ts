import { FORBIDDEN_KEYS, INTERNAL_NAME_RE } from '../../data/names';
import { LIST_LIMITS, LIST_LIVE_FORMAT } from './constants';

/**
 * Parser for the observed SharePoint List LiveData result (format "rows"):
 *   __LD_RESULTS__[spItemUrl] = { spItemUrl, format: "rows", content: '{"headers":[...],"rows":[[...]]}' }
 * Every value is untrusted text. The parsed rows are positional and are meant to be projected immediately
 * (project.ts); callers must not keep or log them.
 */
export type ListParseCode =
  | 'no-results-global'
  | 'no-prefetch'
  | 'host-error'
  | 'unsupported-format'
  | 'missing-content'
  | 'payload-too-large'
  | 'malformed-json'
  | 'no-headers'
  | 'too-many-headers'
  | 'bad-header'
  | 'duplicate-header'
  | 'bad-rows'
  | 'too-many-rows'
  | 'row-too-wide';

export interface ParsedListRows {
  headers: string[];
  /** Positional rows; each has exactly headers.length cells (short rows are padded with ''). */
  rows: string[][];
  contentChars: number;
  paddedRows: number;
}

export type ListParseResult = { ok: true; value: ParsedListRows } | { ok: false; code: ListParseCode; hostErrorCode?: string };

const fail = (code: ListParseCode, hostErrorCode?: string): ListParseResult => (hostErrorCode === undefined ? { ok: false, code } : { ok: false, code, hostErrorCode });

/** A short, safe error code from the host (letters, digits, - _ . only), or undefined. Never the message text. */
export function sanitizeHostCode(v: unknown): string | undefined {
  return typeof v === 'string' && /^[A-Za-z0-9_.-]{1,60}$/.test(v) ? v : undefined;
}

/** Looks the source up in the injected global. `globalResults` is `window.__LD_RESULTS__` (may be undefined). */
export function lookupListResult(globalResults: unknown, spItemUrl: string): { ok: true; raw: unknown } | { ok: false; code: 'no-results-global' | 'no-prefetch' } {
  if (!globalResults || typeof globalResults !== 'object') return { ok: false, code: 'no-results-global' };
  if (!Object.prototype.hasOwnProperty.call(globalResults, spItemUrl)) return { ok: false, code: 'no-prefetch' };
  return { ok: true, raw: (globalResults as Record<string, unknown>)[spItemUrl] };
}

export function parseListResult(raw: unknown): ListParseResult {
  if (raw === undefined || raw === null) return fail('no-prefetch');
  if (typeof raw !== 'object' || Array.isArray(raw)) return fail('unsupported-format');
  const r = raw as { format?: unknown; content?: unknown; error?: unknown; errorCode?: unknown };
  if ((r.error !== undefined && r.error !== null && r.error !== '') || (r.errorCode !== undefined && r.errorCode !== null && r.errorCode !== '')) return fail('host-error', sanitizeHostCode(r.errorCode));
  if (r.format !== LIST_LIVE_FORMAT) return fail('unsupported-format');
  if (r.content === undefined || r.content === null) return fail('missing-content');
  if (typeof r.content !== 'string') return fail('malformed-json');
  if (r.content.length > LIST_LIMITS.maxContentChars) return fail('payload-too-large');
  let parsed: unknown;
  try {
    parsed = JSON.parse(r.content);
  } catch {
    return fail('malformed-json');
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return fail('malformed-json');
  const headers: unknown = (parsed as { headers?: unknown }).headers;
  const rows: unknown = (parsed as { rows?: unknown }).rows;
  if (!Array.isArray(headers) || headers.length === 0) return fail('no-headers');
  if (headers.length > LIST_LIMITS.maxHeaders) return fail('too-many-headers');
  for (const h of headers) {
    if (typeof h !== 'string' || h.length > LIST_LIMITS.maxHeaderChars || !INTERNAL_NAME_RE.test(h) || FORBIDDEN_KEYS.has(h)) return fail('bad-header');
  }
  const hs = headers as string[];
  if (new Set(hs).size !== hs.length) return fail('duplicate-header');
  if (rows === undefined) return { ok: true, value: { headers: hs, rows: [], contentChars: r.content.length, paddedRows: 0 } };
  if (!Array.isArray(rows)) return fail('bad-rows');
  if (rows.length > LIST_LIMITS.maxRows) return fail('too-many-rows');
  const out: string[][] = [];
  let padded = 0;
  for (const row of rows) {
    if (!Array.isArray(row)) return fail('bad-rows');
    if (row.length > hs.length) return fail('row-too-wide');
    const cells: string[] = new Array<string>(hs.length);
    for (let i = 0; i < hs.length; i++) cells[i] = cellText(row[i]);
    if (row.length < hs.length) padded++;
    out.push(cells);
  }
  return { ok: true, value: { headers: hs, rows: out, contentChars: r.content.length, paddedRows: padded } };
}

/** Observed: every cell is a string. Anything else becomes text or empty; nothing is ever evaluated. */
export function cellText(v: unknown): string {
  const s = typeof v === 'string' ? v : typeof v === 'number' && Number.isFinite(v) ? String(v) : typeof v === 'boolean' ? String(v) : '';
  return s.length > LIST_LIMITS.maxValueChars ? s.slice(0, LIST_LIMITS.maxValueChars) : s;
}
