import type { StudioDataSetSchema, StudioField, StudioRecord, StudioValue } from './types';

/**
 * Provider-neutral transformations over StudioRecords. They use StudioField types, never raw SharePoint type
 * numbers, and contain no eval or dynamic function construction. Dates are compared as UTC instants (date-only
 * values as calendar dates); text comparison uses locale-independent lower-casing.
 */
export type FilterOp =
  | 'equals'
  | 'not-equals'
  | 'contains'
  | 'starts-with'
  | 'ends-with'
  | 'is-blank'
  | 'is-not-blank'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'before'
  | 'after'
  | 'between'
  | 'includes';

export interface FilterSpec {
  field: string;
  op: FilterOp;
  value?: StudioValue;
  /** Upper bound for "between" (inclusive). */
  value2?: StudioValue;
}

export interface SortSpec {
  field: string;
  direction: 'asc' | 'desc';
  nulls?: 'first' | 'last';
}

export type AggFn = 'count' | 'count-non-empty' | 'sum' | 'average' | 'min' | 'max' | 'distinct-count';
export interface AggSpec {
  fn: AggFn;
  field?: string;
}
export type DateBucket = 'day' | 'week' | 'month' | 'year';
export interface GroupSpec {
  field: string;
  dateBucket?: DateBucket;
}
export interface Group {
  key: string;
  count: number;
  aggregates: (number | null)[];
}

const MAX_SORTS = 3;

function fieldOf(schema: StudioDataSetSchema, name: string): StudioField | undefined {
  return schema.fields.find((f) => f.internalName === name);
}

function valueOf(r: StudioRecord, name: string): StudioValue {
  return Object.prototype.hasOwnProperty.call(r.values, name) ? (r.values[name] as StudioValue) : null;
}

export function isBlank(v: StudioValue): boolean {
  return v === null || v === '' || (Array.isArray(v) && v.length === 0);
}

const lower = (s: string) => s.toLowerCase();

function text(v: StudioValue): string {
  return Array.isArray(v) ? v.join(', ') : v === null ? '' : String(v);
}

function isDateType(f: StudioField): boolean {
  return f.type === 'date' || f.type === 'datetime';
}

const ISO_INSTANT = /^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})?)?$/;
/** Only ISO dates are compared as instants: a locale-formatted string is never guessed (audit M4). */
function instant(v: StudioValue): number | null {
  if (typeof v !== 'string' || !ISO_INSTANT.test(v)) return null;
  // a civil date-time from the regional parser (no zone): compared as a wall-clock value, never as the viewer's local time
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(v)) {
    const c = Date.parse(`${v}:00Z`);
    return Number.isNaN(c) ? null : c;
  }
  const t = Date.parse(/^\d{4}-\d{2}-\d{2}$/.test(v) ? `${v}T00:00:00Z` : v);
  return Number.isNaN(t) ? null : t;
}

function numeric(f: StudioField, v: StudioValue): number | null {
  if (isDateType(f)) return instant(v);
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v)) return Number(v);
  return null;
}

function compare(f: StudioField, a: StudioValue, b: StudioValue): number {
  if (isDateType(f) || f.type === 'number' || f.type === 'currency' || f.type === 'counter') {
    const x = numeric(f, a) as number;
    const y = numeric(f, b) as number;
    return x === y ? 0 : x < y ? -1 : 1;
  }
  if (f.type === 'boolean') return a === b ? 0 : a === false ? -1 : 1;
  const x = lower(text(a));
  const y = lower(text(b));
  return x === y ? 0 : x < y ? -1 : 1;
}

export function matchesFilter(f: StudioField, rec: StudioRecord, flt: FilterSpec): boolean {
  const v = valueOf(rec, flt.field);
  switch (flt.op) {
    case 'is-blank':
      return isBlank(v);
    case 'is-not-blank':
      return !isBlank(v);
    case 'includes': {
      const needle = flt.value === undefined || flt.value === null ? '' : text(flt.value);
      return Array.isArray(v) ? v.includes(needle) : v !== null && text(v) === needle;
    }
    case 'equals':
    case 'not-equals': {
      let eq: boolean;
      if (flt.value === undefined || flt.value === null) eq = isBlank(v);
      else if (isDateType(f) || f.type === 'number' || f.type === 'currency' || f.type === 'counter') {
        const x = numeric(f, v);
        const y = numeric(f, flt.value);
        eq = x !== null && y !== null && x === y;
      } else if (f.type === 'boolean') eq = v === flt.value;
      else eq = !isBlank(v) && lower(text(v)) === lower(text(flt.value));
      return flt.op === 'equals' ? eq : !eq;
    }
    case 'contains':
      return !isBlank(v) && flt.value !== undefined && lower(text(v)).includes(lower(text(flt.value)));
    case 'starts-with':
      return !isBlank(v) && flt.value !== undefined && lower(text(v)).startsWith(lower(text(flt.value)));
    case 'ends-with':
      return !isBlank(v) && flt.value !== undefined && lower(text(v)).endsWith(lower(text(flt.value)));
    case 'gt':
    case 'gte':
    case 'lt':
    case 'lte':
    case 'before':
    case 'after': {
      const x = numeric(f, v);
      const y = numeric(f, flt.value ?? null);
      if (x === null || y === null) return false;
      return flt.op === 'gt' || flt.op === 'after' ? x > y : flt.op === 'gte' ? x >= y : flt.op === 'lt' || flt.op === 'before' ? x < y : x <= y;
    }
    case 'between': {
      const x = numeric(f, v);
      const lo = numeric(f, flt.value ?? null);
      const hi = numeric(f, flt.value2 ?? null);
      return x !== null && lo !== null && hi !== null && x >= Math.min(lo, hi) && x <= Math.max(lo, hi);
    }
  }
}

/** All filters must match (AND). Unknown fields match nothing. */
export function applyFilters(records: StudioRecord[], schema: StudioDataSetSchema, filters: FilterSpec[]): StudioRecord[] {
  const resolved = filters.map((flt) => ({ flt, f: fieldOf(schema, flt.field) }));
  if (resolved.some((r) => !r.f)) return [];
  return records.filter((rec) => resolved.every(({ flt, f }) => matchesFilter(f as StudioField, rec, flt)));
}

/** Stable sort by up to three fields; nulls last by default. */
export function sortRecords(records: StudioRecord[], schema: StudioDataSetSchema, sorts: SortSpec[]): StudioRecord[] {
  const specs = sorts.slice(0, MAX_SORTS).map((s) => ({ s, f: fieldOf(schema, s.field) })).filter((x): x is { s: SortSpec; f: StudioField } => !!x.f);
  const indexed = records.map((r, i) => ({ r, i }));
  indexed.sort((p, q) => {
    for (const { s, f } of specs) {
      const a = valueOf(p.r, s.field);
      const b = valueOf(q.r, s.field);
      const an = isBlank(a);
      const bn = isBlank(b);
      if (an || bn) {
        if (an && bn) continue;
        const nullsFirst = s.nulls === 'first';
        return an ? (nullsFirst ? -1 : 1) : nullsFirst ? 1 : -1;
      }
      const c = compare(f, a, b);
      if (c !== 0) return s.direction === 'asc' ? c : -c;
    }
    return p.i - q.i;
  });
  return indexed.map((x) => x.r);
}

export function aggregate(records: StudioRecord[], schema: StudioDataSetSchema, spec: AggSpec): number | null {
  if (spec.fn === 'count') return records.length;
  const f = spec.field ? fieldOf(schema, spec.field) : undefined;
  if (!f || !spec.field) return null;
  const vals = records.map((r) => valueOf(r, spec.field as string));
  const nonEmpty = vals.filter((v) => !isBlank(v));
  switch (spec.fn) {
    case 'count-non-empty':
      return nonEmpty.length;
    case 'distinct-count':
      return new Set(nonEmpty.map((v) => (Array.isArray(v) ? v.join('\u0000') : String(v)))).size;
    default: {
      const nums = nonEmpty.map((v) => numeric(f, v)).filter((n): n is number => n !== null);
      if (nums.length === 0) return null;
      if (spec.fn === 'sum') return nums.reduce((a, b) => a + b, 0);
      if (spec.fn === 'average') return nums.reduce((a, b) => a + b, 0) / nums.length;
      return spec.fn === 'min' ? Math.min(...nums) : Math.max(...nums);
    }
  }
}

function bucketKey(v: StudioValue, bucket: DateBucket): string | null {
  const t = instant(v);
  if (t === null) return null;
  const d = new Date(t);
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  if (bucket === 'year') return String(y);
  if (bucket === 'month') return `${y}-${m}`;
  if (bucket === 'day') return `${y}-${m}-${day}`;
  // ISO week start (Monday), UTC
  const dow = (d.getUTCDay() + 6) % 7;
  const monday = new Date(Date.UTC(y, d.getUTCMonth(), d.getUTCDate() - dow));
  return `${monday.getUTCFullYear()}-${String(monday.getUTCMonth() + 1).padStart(2, '0')}-${String(monday.getUTCDate()).padStart(2, '0')}`;
}

export const BLANK_GROUP = '(blank)';

/** Groups by choice, boolean, text/category, date bucket or person display name. Multi-value fields count in each value. */
export function groupBy(records: StudioRecord[], schema: StudioDataSetSchema, spec: GroupSpec, aggs: AggSpec[] = []): Group[] {
  const f = fieldOf(schema, spec.field);
  if (!f) return [];
  const map = new Map<string, StudioRecord[]>();
  const push = (key: string, r: StudioRecord) => {
    const arr = map.get(key);
    if (arr) arr.push(r);
    else map.set(key, [r]);
  };
  for (const r of records) {
    const v = valueOf(r, spec.field);
    if (isBlank(v)) {
      push(BLANK_GROUP, r);
      continue;
    }
    if (isDateType(f) && spec.dateBucket) push(bucketKey(v, spec.dateBucket) ?? BLANK_GROUP, r);
    else if (Array.isArray(v)) for (const x of v) push(x, r);
    else push(String(v), r);
  }
  const keys = [...map.keys()].sort((a, b) => (a === BLANK_GROUP ? 1 : b === BLANK_GROUP ? -1 : a < b ? -1 : a > b ? 1 : 0));
  return keys.map((key) => {
    const rows = map.get(key) as StudioRecord[];
    return { key, count: rows.length, aggregates: aggs.map((a) => aggregate(rows, schema, a)) };
  });
}
