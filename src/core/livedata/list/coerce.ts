import type { StudioField, StudioValue } from '../../data/types';

/**
 * Conservative coercion of List LiveData strings (every observed value is a string; type formats are UNOBSERVED,
 * see L1-TYPES). Rules: never guess a locale, never turn malformed text into 0, false or a date. When a value does
 * not match the strict form for its column type it stays text and carries a warning. The runtime (runtime.src.js)
 * implements the same rules; tests/livedata-list-runtime.test.ts checks parity.
 */
export type CoerceWarning = 'uncoerced-number' | 'uncoerced-boolean' | 'uncoerced-date' | 'unverified-type';
export interface CoerceResult {
  value: StudioValue;
  warning?: CoerceWarning;
}

/** Invariant decimal only: optional minus, digits, optional . and digits, optional exponent. No grouping, no comma. */
export const STRICT_NUMBER_RE = /^-?(?:0|[1-9]\d{0,20})(?:\.\d{1,20})?(?:[eE][+-]?\d{1,3})?$/;
/** ISO 8601 date or UTC/offset date-time. */
export const STRICT_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
export const STRICT_DATETIME_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})$/;
const BOOL_TRUE = new Set(['true', '1']);
const BOOL_FALSE = new Set(['false', '0']);

/** Types that are string-only until evidence exists (observed shapes absent). */
export const UNVERIFIED_LIVE_TYPES = new Set(['multi-choice', 'multi-person', 'lookup', 'multi-lookup', 'url', 'image', 'location', 'taxonomy', 'attachments', 'json', 'unknown']);

/** The calendar date part must exist (no roll-over such as 2026-02-31) and the time part must be in range. */
function validDate(s: string): boolean {
  const day = s.slice(0, 10);
  const d = new Date(`${day}T00:00:00Z`);
  if (Number.isNaN(d.getTime()) || d.toISOString().slice(0, 10) !== day) return false;
  if (s.length === 10) return true;
  const hh = Number(s.slice(11, 13));
  const mm = Number(s.slice(14, 16));
  return hh < 24 && mm < 60 && !Number.isNaN(new Date(s).getTime());
}

export function coerceLiveValue(raw: string, field: Pick<StudioField, 'type'>): CoerceResult {
  const s = raw;
  if (s === '') return { value: null };
  switch (field.type) {
    case 'text':
    case 'long-text':
    case 'choice':
    case 'person':
      // person: observed display-name strings only; never treated as e-mail, login or id
      return { value: s };
    case 'number':
    case 'currency':
    case 'counter': {
      if (!STRICT_NUMBER_RE.test(s)) return { value: s, warning: 'uncoerced-number' };
      // more than 15 significant digits cannot be represented exactly; tiny exponents would silently become 0 (audit L4)
      if (s.replace(/^-/, '').replace(/[eE].*$/, '').replace('.', '').replace(/^0+/, '').length > 15) return { value: s, warning: 'uncoerced-number' };
      const n = Number(s);
      if (!Number.isFinite(n) || (n === 0 && /[1-9]/.test(s.replace(/[eE].*$/, '')))) return { value: s, warning: 'uncoerced-number' };
      return { value: Object.is(n, -0) ? 0 : n };
    }
    case 'boolean': {
      const l = s.toLowerCase();
      if (BOOL_TRUE.has(l)) return { value: true };
      if (BOOL_FALSE.has(l)) return { value: false };
      return { value: s, warning: 'uncoerced-boolean' };
    }
    case 'date':
      // a date-time for a date-only column is NOT converted: the zone of a date-only value is unobserved (audit M3)
      if (STRICT_DATE_RE.test(s) && validDate(s)) return { value: s };
      return { value: s, warning: 'uncoerced-date' };
    case 'datetime':
      if (STRICT_DATETIME_RE.test(s) && validDate(s)) return { value: new Date(s).toISOString() };
      return { value: s, warning: 'uncoerced-date' };
    default:
      return { value: s, warning: 'unverified-type' };
  }
}
