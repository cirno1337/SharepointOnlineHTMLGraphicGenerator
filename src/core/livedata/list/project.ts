import type { RegionalProfile, StudioDataSetSchema, StudioField, StudioRecord, StudioValue } from '../../data/types';
import { FORBIDDEN_KEYS } from '../../data/names';
import { coerceLiveValue, type CoerceWarning } from './coerce';
import { LIST_LIMITS, LIST_VOLUME_WARNINGS } from './constants';
import { parseListResult, type ListParseCode } from './parse';

/**
 * Security-critical (L1: the host delivers EVERY field of the list to the page frame). Projects a parsed result to
 * the component-approved fields at once. Default deny: a field reaches the output only if it is approved AND in the
 * design-time schema AND delivered. Nothing else is copied, returned, logged or kept; diagnostics carry counts and
 * approved field names only, never values or unapproved names.
 */
export type ProjectionWarning =
  | { code: 'field-missing'; field: string }
  | { code: 'field-not-in-schema'; field: string }
  | { code: CoerceWarning; field: string; count: number }
  /** date-times read with the regional profile: wall-clock values whose time zone is not verified */
  | { code: 'civil-datetime'; field: string; count: number }
  | { code: 'rows-over-500' | 'rows-over-2000' | 'many-delivered-fields' | 'payload-near-limit' | 'rows-padded' | 'projection-capped'; count: number };

export interface ProjectedListData {
  /** Approved, delivered, schema-known fields, in approval order. */
  fields: StudioField[];
  records: StudioRecord[];
  deliveredRows: number;
  /** Delivered field COUNT only (names of unapproved fields are never exposed). */
  deliveredFieldCount: number;
  warnings: ProjectionWarning[];
}

export type ProjectionResult = { ok: true; value: ProjectedListData } | { ok: false; code: ListParseCode; hostErrorCode?: string };

export function projectListLiveData(raw: unknown, approvedInternalNames: readonly string[], schema: StudioDataSetSchema, regional?: RegionalProfile): ProjectionResult {
  const parsed = parseListResult(raw);
  if (!parsed.ok) return parsed.hostErrorCode === undefined ? { ok: false, code: parsed.code } : { ok: false, code: parsed.code, hostErrorCode: parsed.hostErrorCode };
  const { headers, rows, contentChars, paddedRows } = parsed.value;
  const warnings: ProjectionWarning[] = [];
  const approved = [...new Set(approvedInternalNames)].filter((n) => !FORBIDDEN_KEYS.has(n));
  const fields: StudioField[] = [];
  const idx: number[] = [];
  for (const name of approved) {
    const f = schema.fields.find((x) => x.internalName === name);
    if (!f) {
      warnings.push({ code: 'field-not-in-schema', field: name });
      continue;
    }
    const i = headers.indexOf(name);
    if (i < 0) {
      warnings.push({ code: 'field-missing', field: name });
      continue;
    }
    fields.push(f);
    idx.push(i);
  }
  const idIndex = headers.indexOf('ID');
  const maxRows = fields.length === 0 ? rows.length : Math.min(rows.length, Math.floor(LIST_LIMITS.maxProjectedCells / fields.length));
  if (maxRows < rows.length) warnings.push({ code: 'projection-capped', count: maxRows });
  const counts = new Map<string, number>();
  const records: StudioRecord[] = [];
  for (let r = 0; r < maxRows; r++) {
    const row = rows[r] as string[];
    const values = Object.create(null) as Record<string, StudioValue>;
    fields.forEach((f, k) => {
      const c = coerceLiveValue(row[idx[k] as number] ?? '', f, regional);
      values[f.internalName] = c.value;
      const code = c.warning ?? (c.civil ? 'civil-datetime' : undefined);
      if (code) {
        const key = `${code}\n${f.internalName}`;
        counts.set(key, (counts.get(key) ?? 0) + 1);
      }
    });
    const idRaw = idIndex >= 0 ? row[idIndex] : '';
    records.push({ id: (idRaw && /^[0-9]{1,12}$/.test(idRaw) ? idRaw : String(r + 1)).slice(0, 40), values });
  }
  for (const [key, count] of counts) {
    const [code, field] = key.split('\n') as [CoerceWarning | 'civil-datetime', string];
    warnings.push({ code, field, count });
  }
  if (rows.length >= LIST_VOLUME_WARNINGS.rows[1]) warnings.push({ code: 'rows-over-2000', count: rows.length });
  else if (rows.length >= LIST_VOLUME_WARNINGS.rows[0]) warnings.push({ code: 'rows-over-500', count: rows.length });
  if (headers.length >= LIST_VOLUME_WARNINGS.deliveredFields) warnings.push({ code: 'many-delivered-fields', count: headers.length });
  if (contentChars >= LIST_LIMITS.maxContentChars * LIST_VOLUME_WARNINGS.payloadShare) warnings.push({ code: 'payload-near-limit', count: contentChars });
  if (paddedRows > 0) warnings.push({ code: 'rows-padded', count: paddedRows });
  // when the projection is capped, the rows a KPI is calculated from are the kept ones (audit L3)
  return { ok: true, value: { fields, records, deliveredRows: records.length, deliveredFieldCount: headers.length, warnings } };
}
