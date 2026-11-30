import { MAX_SNAPSHOT_ROWS, neededFields, type DataComponent, type Snapshot } from './binding';
import type { PreviewSample } from './viewModel';
import { applyFilters, type FilterSpec } from './transform';
import type { DataSource, StudioValue } from './types';

/**
 * Snapshot: an explicit, confirmed copy of rows embedded into the exported HTML. It is the ONLY way SharePoint list
 * rows can leave Studio, and only through a component that holds a confirmed snapshot. Nothing here reads from
 * whatever happens to be in memory: the caller passes the preview sample the user is looking at.
 */
/** Snapshot data at rest: rows are deliberately embedded, after the informed confirmation. */
export const SNAPSHOT_AT_REST = 'Data is embedded in this HTML file and will not automatically update.';
export const SNAPSHOT_CONSENT = (rows: number) =>
  `You are about to embed ${rows} SharePoint record${rows === 1 ? '' : 's'} and the selected fields into the HTML file. ${SNAPSHOT_AT_REST} Anyone who can view the page may receive this snapshot according to page permissions.`;

const SENSITIVE_NAME = /e-?mail|phone|mobile|salary|wage|\bssn\b|social|passport|\biban\b|account|password|secret|token|birth|\bdob\b|address|gender|ethnic|medical|health|national|\btax|pesel|\bnip\b|confidential|private/i;

export interface SnapshotSummary {
  rows: number;
  fields: { internalName: string; displayName: string; type: string }[];
  estimatedBytes: number;
  personFields: string[];
  sensitiveFields: string[];
  partial: boolean;
}

function cleanValue(v: StudioValue | undefined): StudioValue {
  if (v === undefined || v === null) return null;
  if (typeof v === 'string') return v.slice(0, 500);
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'boolean') return v;
  return v.slice(0, 50).map((x) => String(x).slice(0, 255));
}

/** Builds the normalized snapshot from the current preview sample: needed fields only, at most 25 rows, capped values. */
export function buildSnapshot(c: DataComponent, source: DataSource, sample: PreviewSample, now: () => string = () => new Date().toISOString()): Snapshot {
  const fields = neededFields(c).filter((n) => source.schema.fields.some((f) => f.internalName === n));
  // Data minimization: rows the component's own filters exclude are not embedded at all.
  const kept = applyFilters(sample.rows, source.schema, c.binding.filters as FilterSpec[]);
  const rows = kept.slice(0, MAX_SNAPSHOT_ROWS).map((r) => ({ id: r.id.slice(0, 64), values: Object.fromEntries(fields.map((n) => [n, cleanValue(r.values[n])])) }));
  const t = now();
  return { takenAt: t, confirmedAt: t, fields, rows, partial: sample.partial || kept.length > MAX_SNAPSHOT_ROWS, filtersKey: JSON.stringify(c.binding.filters) };
}

export function snapshotSummary(s: Snapshot, source: DataSource): SnapshotSummary {
  const info = s.fields.map((n) => source.schema.fields.find((f) => f.internalName === n)).filter((f): f is NonNullable<typeof f> => !!f);
  return {
    rows: s.rows.length,
    fields: info.map((f) => ({ internalName: f.internalName, displayName: f.displayName, type: f.type })),
    estimatedBytes: new TextEncoder().encode(JSON.stringify(s)).length,
    personFields: info.filter((f) => f.type === 'person' || f.type === 'multi-person').map((f) => f.displayName),
    sensitiveFields: info.filter((f) => SENSITIVE_NAME.test(f.displayName) || SENSITIVE_NAME.test(f.internalName)).map((f) => f.displayName),
    partial: s.partial,
  };
}
