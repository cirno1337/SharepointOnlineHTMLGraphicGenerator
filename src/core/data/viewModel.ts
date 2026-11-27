import { isCalcValid, MAX_CARDS, MAX_COMPONENT_ROWS, neededFields, type DataCardsComponent, type DataComponent, type DataKpiComponent, type DataTableComponent } from './binding';
import { aggregate, applyFilters, sortRecords, type FilterSpec, type SortSpec } from './transform';
import type { DataSource, StudioDataSetSchema, StudioField, StudioRecord, StudioValue } from './types';

/**
 * View models for data-bound components. Pure functions: StudioDataSet -> filter -> sort -> aggregate -> view model.
 * The renderers (export/render.ts) only turn a view model into escaped HTML; the same view models feed the editor
 * preview and any export, so the two can never disagree about what a component shows.
 */
export type DataState =
  | 'ready'
  | 'empty'
  | 'needs-sample'
  | 'needs-reconnect'
  | 'preview-expired'
  | 'not-exported'
  | 'snapshot-missing'
  | 'snapshot-stale'
  | 'live-unsupported'
  | 'missing-source'
  | 'missing-field'
  | 'invalid-calculation'
  | 'error';

/** Rows read into memory by the Data Sources panel. Never persisted, never exported. */
export interface PreviewSample {
  /** The columns that were read. Components needing another column ask for a new preview instead of showing blanks. */
  fields?: string[];
  rows: StudioRecord[];
  partial: boolean;
  at: string;
}

export interface DataContext {
  /** `editor`: the Studio canvas (may show memory-only preview rows). Anything else is an export. */
  target: 'editor' | 'export';
  previews: Record<string, PreviewSample | 'expired'>;
  /** Data source ids with a live connection right now (decides "load a sample" vs "reconnect"). */
  connected: readonly string[];
}

export interface Resolved {
  state: DataState;
  message: string;
  schema?: StudioDataSetSchema;
  source?: DataSource;
  /** Filtered and sorted rows (empty unless state is `ready` or `empty`). */
  records: StudioRecord[];
  /** Rows before filtering, for provenance text. */
  rowsRead: number;
  /** True when more rows existed than were read: numbers describe a sample, not the whole list. */
  sample: boolean;
  origin: 'preview' | 'snapshot' | 'none';
}

export const STATE_MESSAGE: Record<Exclude<DataState, 'ready' | 'empty' | 'missing-field' | 'invalid-calculation' | 'error' | 'snapshot-stale'>, string> = {
  'needs-sample': 'Load sample data to preview this component.',
  'needs-reconnect': 'Reconnect data source to preview.',
  'preview-expired': 'Preview data is no longer available.',
  'not-exported': 'Preview data from SharePoint is not part of the exported page. Embed a confirmed snapshot to export this component.',
  'snapshot-missing': 'No snapshot has been embedded yet. Confirm a snapshot in the component settings.',
  'live-unsupported': 'Live SharePoint List data is experimental and disabled: Studio has not yet verified the runtime binding contract.',
  'missing-source': 'The data source for this component is not in the project.',
};

const none = (state: DataState, message: string, extra: Partial<Resolved> = {}): Resolved => ({ state, message, records: [], rowsRead: 0, sample: false, origin: 'none', ...extra });

/** Resolves a component's rows through its binding. Never throws: every failure becomes a state. */
export function resolveData(c: DataComponent, dataSources: DataSource[], ctx?: DataContext): Resolved {
  const b = c.binding;
  const source = dataSources.find((d) => d.id === b.dataSourceId);
  if (!source) return none('missing-source', STATE_MESSAGE['missing-source']);
  const schema = source.schema;
  const missing = neededFields(c).filter((n) => !schema.fields.some((f) => f.internalName === n));
  if (missing.length > 0) return none('missing-field', `The column "${missing[0]}" is no longer in the data source schema.`, { schema, source });
  if (c.type === 'dataKpi' && !isCalcValid(c.calc.fn, c.calc.field ? schema.fields.find((f) => f.internalName === c.calc.field) : undefined)) {
    return none('invalid-calculation', 'This calculation is not valid for the selected column type.', { schema, source });
  }
  if (b.mode === 'live') return none('live-unsupported', STATE_MESSAGE['live-unsupported'], { schema, source });
  if (b.mode === 'design-preview') {
    // a preview only ever contains the columns the user ticked in the data source
    const unselected = neededFields(c).filter((n) => source.fieldSettings[n]?.include !== true);
    if (unselected.length > 0) return none('missing-field', `The column "${unselected[0]}" is not selected for reading in the data source.`, { schema, source });
  }

  let rows: StudioRecord[];
  let origin: Resolved['origin'];
  let sample: boolean;
  if (b.mode === 'snapshot') {
    if (!b.snapshot) return none('snapshot-missing', STATE_MESSAGE['snapshot-missing'], { schema, source });
    const lacking = neededFields(c).filter((n) => !b.snapshot?.fields.includes(n));
    if (lacking.length > 0 || b.snapshot.filtersKey !== JSON.stringify(b.filters)) {
      return none('snapshot-stale', lacking.length > 0 ? `The snapshot does not contain the column "${lacking[0]}". Embed a new snapshot.` : 'The filters changed after the snapshot was taken. Embed a new snapshot.', { schema, source });
    }
    rows = b.snapshot.rows.map((r) => ({ id: r.id, values: r.values as Record<string, StudioValue> }));
    origin = 'snapshot';
    sample = b.snapshot.partial;
  } else {
    // design-preview: rows exist only in the Studio canvas, in memory
    if (!ctx || ctx.target !== 'editor') return none('not-exported', STATE_MESSAGE['not-exported'], { schema, source });
    const p = ctx.previews[source.id];
    if (p === 'expired') return none('preview-expired', STATE_MESSAGE['preview-expired'], { schema, source });
    if (!p) return none(ctx.connected.includes(source.id) ? 'needs-sample' : 'needs-reconnect', ctx.connected.includes(source.id) ? STATE_MESSAGE['needs-sample'] : STATE_MESSAGE['needs-reconnect'], { schema, source });
    if (p.fields) {
      const absent = neededFields(c).filter((n) => !p.fields?.includes(n));
      if (absent.length > 0) return none('needs-sample', `The preview does not include the column "${absent[0]}" yet. Read the preview again.`, { schema, source });
    }
    rows = p.rows.slice(0, MAX_COMPONENT_ROWS);
    origin = 'preview';
    sample = p.partial;
  }
  try {
    const filtered = applyFilters(rows, schema, b.filters as FilterSpec[]);
    const sorted = b.sorts.length > 0 ? sortRecords(filtered, schema, b.sorts as SortSpec[]) : filtered;
    return { state: sorted.length === 0 && c.type !== 'dataKpi' ? 'empty' : 'ready', message: '', schema, source, records: sorted, rowsRead: rows.length, sample, origin };
  } catch {
    return none('error', 'This component could not be calculated.', { schema, source });
  }
}

const MAX_CELL_TEXT = 500;
const cap = (s: string) => (s.length > MAX_CELL_TEXT ? `${s.slice(0, MAX_CELL_TEXT)}…` : s);

function pad(n: number): string {
  return String(n).padStart(2, '0');
}

export function formatDate(v: string, dateOnly: boolean): string {
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) return v;
  const t = Date.parse(v);
  if (Number.isNaN(t)) return cap(v);
  const d = new Date(t);
  const day = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  return dateOnly ? day : `${day} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())} UTC`;
}

export function formatCount(n: number, lang = 'en'): string {
  try {
    return new Intl.NumberFormat(lang, { maximumFractionDigits: 0 }).format(n);
  } catch {
    return String(n);
  }
}

function formatNumber(n: number, f: StudioField, lang: string): string {
  if (!Number.isFinite(n)) return '';
  const decimals = f.metadata?.decimals;
  const percent = f.metadata?.format === 'percentage';
  const opts: Intl.NumberFormatOptions = percent
    ? { style: 'percent', maximumFractionDigits: decimals ?? 2 }
    : { minimumFractionDigits: f.type === 'currency' ? (decimals ?? 2) : (decimals ?? 0), maximumFractionDigits: decimals ?? (f.type === 'currency' ? 2 : 4) };
  try {
    return new Intl.NumberFormat(lang, opts).format(n);
  } catch {
    return new Intl.NumberFormat('en', opts).format(n);
  }
}

/**
 * Text for one value, by column type. Always plain text: HTML-looking content is just characters (the renderer
 * escapes it), people and lookups are display text, currency symbols are never invented, dates are UTC.
 */
export function formatValue(f: StudioField | undefined, v: StudioValue | undefined, lang = 'en'): string {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' && !Number.isFinite(v)) return '';
  if (Array.isArray(v)) return cap(v.join(', '));
  if (!f) return cap(String(v));
  switch (f.type) {
    case 'boolean':
      return v === true ? 'Yes' : v === false ? 'No' : cap(String(v));
    case 'number':
    case 'currency':
    case 'counter': {
      const n = typeof v === 'number' ? v : typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v) ? Number(v) : NaN;
      return Number.isNaN(n) ? cap(String(v)) : formatNumber(n, f, lang);
    }
    case 'date':
      return typeof v === 'string' ? formatDate(v, true) : cap(String(v));
    case 'datetime':
      return typeof v === 'string' ? formatDate(v, f.metadata?.dateOnly === true) : cap(String(v));
    default:
      return cap(String(v));
  }
}

export interface TableViewModel {
  state: DataState;
  message: string;
  caption: string;
  columns: { name: string; header: string; type: StudioField['type']; sort?: 'ascending' | 'descending' }[];
  rows: string[][];
  total: number;
  shown: number;
  note: string;
  warnings: string[];
}

export function tableViewModel(c: DataTableComponent, r: Resolved, lang = 'en'): TableViewModel {
  const fields = c.binding.fields.map((n) => r.schema?.fields.find((f) => f.internalName === n)).filter((f): f is StudioField => !!f);
  const sort = c.binding.sorts[0];
  const columns = fields.map((f) => ({ name: f.internalName, header: f.displayName || f.internalName, type: f.type, ...(sort && sort.field === f.internalName ? { sort: sort.direction === 'asc' ? ('ascending' as const) : ('descending' as const) } : {}) }));
  const limit = Math.min(c.maxRows, MAX_COMPONENT_ROWS);
  const shownRecords = r.records.slice(0, limit);
  const rows = shownRecords.map((rec) => fields.map((f) => formatValue(f, rec.values[f.internalName], lang)));
  const dup = new Set<string>();
  const warnings: string[] = [];
  for (const f of fields) {
    const key = (f.displayName || f.internalName).toLowerCase();
    if (dup.has(key)) warnings.push(`Two columns are both called "${f.displayName}".`);
    dup.add(key);
    if (f.type === 'unknown') warnings.push(`The column "${f.displayName}" has an unknown type and is shown as plain text.`);
  }
  const provenance = r.origin === 'snapshot' ? 'Snapshot' : 'Preview';
  const note = r.state === 'ready' ? `${provenance}: showing ${shownRecords.length} of ${r.records.length} row${r.records.length === 1 ? '' : 's'}${r.sample ? ' (a sample of a larger list)' : ''}${sort ? `; sorted by ${columns.find((x) => x.name === sort.field)?.header ?? sort.field} ${sort.direction === 'asc' ? 'ascending' : 'descending'}` : ''}.` : '';
  return { state: r.state, message: r.message, caption: c.caption, columns, rows, total: r.records.length, shown: shownRecords.length, note, warnings };
}

export interface KpiViewModel {
  state: DataState;
  message: string;
  label: string;
  value: string;
  description: string;
}

function describeFilter(f: FilterSpec, schema: StudioDataSetSchema): string {
  const name = schema.fields.find((x) => x.internalName === f.field)?.displayName ?? f.field;
  const op = ({ equals: 'equals', 'not-equals': 'does not equal', contains: 'contains', 'starts-with': 'starts with', 'ends-with': 'ends with', 'is-blank': 'is blank', 'is-not-blank': 'is not blank', gt: 'is greater than', gte: 'is at least', lt: 'is less than', lte: 'is at most', before: 'is before', after: 'is after', between: 'is between', includes: 'includes' } as Record<string, string>)[f.op] ?? f.op;
  return f.op === 'is-blank' || f.op === 'is-not-blank' ? `${name} ${op}` : `${name} ${op} ${String(f.value ?? '')}`;
}

export function kpiViewModel(c: DataKpiComponent, r: Resolved, lang = 'en'): KpiViewModel {
  if (r.state !== 'ready' || !r.schema) return { state: r.state, message: r.message, label: c.label, value: '', description: '' };
  const field = c.calc.field ? r.schema.fields.find((f) => f.internalName === c.calc.field) : undefined;
  const raw = aggregate(r.records, r.schema, { fn: c.calc.fn, ...(c.calc.field ? { field: c.calc.field } : {}) });
  let value = c.emptyText;
  if (raw !== null && Number.isFinite(raw)) {
    if (field && (field.type === 'date' || field.type === 'datetime') && (c.calc.fn === 'min' || c.calc.fn === 'max')) value = formatDate(new Date(raw).toISOString(), field.type === 'date');
    else if (c.calc.fn === 'count' || c.calc.fn === 'count-non-empty' || c.calc.fn === 'distinct-count') value = formatCount(raw, lang);
    else value = field ? formatNumber(raw, field, lang) : String(raw);
    value = `${c.prefix}${value}${c.suffix}`;
  }
  const fnText = { count: 'Count of rows', 'count-non-empty': 'Count of non-empty', sum: 'Sum of', average: 'Average of', min: 'Minimum of', max: 'Maximum of', 'distinct-count': 'Distinct count of' }[c.calc.fn];
  const what = field ? `${fnText} ${field.displayName}` : fnText;
  const where = c.binding.filters.length > 0 ? ` where ${c.binding.filters.map((f) => describeFilter(f as FilterSpec, r.schema as StudioDataSetSchema)).join(' and ')}` : '';
  const basis = `${r.origin === 'snapshot' ? 'snapshot' : 'preview'} of ${r.rowsRead} row${r.rowsRead === 1 ? '' : 's'}${r.sample ? ' (a sample, not the whole list)' : ''}`;
  return { state: 'ready', message: '', label: c.label, value, description: `${what}${where}. Based on a ${basis}.` };
}

export interface CardViewModel {
  title: string;
  subtitle: string;
  body: string;
  status: string;
  meta: string;
  accent: number;
}
export interface CardsViewModel {
  state: DataState;
  message: string;
  caption: string;
  cards: CardViewModel[];
  total: number;
  labels: { subtitle: string; body: string; status: string; meta: string };
  note: string;
}

export function cardsViewModel(c: DataCardsComponent, r: Resolved, lang = 'en'): CardsViewModel {
  const f = (n: string | undefined) => (n ? r.schema?.fields.find((x) => x.internalName === n) : undefined);
  const labels = { subtitle: f(c.subtitleField)?.displayName ?? '', body: f(c.bodyField)?.displayName ?? '', status: f(c.statusField)?.displayName ?? '', meta: f(c.metaField)?.displayName ?? '' };
  const statusField = f(c.statusField);
  const choices = statusField?.metadata?.choices ?? [];
  const limit = Math.min(c.maxCards, MAX_CARDS);
  const shown = r.records.slice(0, limit);
  const val = (rec: StudioRecord, n: string | undefined) => (n ? formatValue(f(n), rec.values[n], lang) : '');
  const cards = shown.map((rec) => {
    const status = val(rec, c.statusField);
    const idx = choices.indexOf(status);
    return { title: val(rec, c.titleField), subtitle: val(rec, c.subtitleField), body: val(rec, c.bodyField), status, meta: val(rec, c.metaField), accent: idx >= 0 ? idx % 6 : status ? 6 : -1 };
  });
  const note = r.state === 'ready' ? `${r.origin === 'snapshot' ? 'Snapshot' : 'Preview'}: showing ${cards.length} of ${r.records.length} item${r.records.length === 1 ? '' : 's'}${r.sample ? ' (a sample of a larger list)' : ''}.` : '';
  return { state: r.state, message: r.message, caption: c.caption, cards, total: r.records.length, labels, note };
}
