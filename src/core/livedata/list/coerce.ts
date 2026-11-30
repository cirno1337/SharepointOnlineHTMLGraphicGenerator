import type { RegionalProfile, StudioField, StudioValue } from '../../data/types';
import { parseLiveValue, type ParseWarning } from './regional';

/**
 * Conservative coercion of List LiveData strings for the pipeline (projection, transforms, view models). A thin
 * wrapper over `parseLiveValue` (regional.ts), which keeps the raw string, the parsed value and a confidence: a value
 * that is not read for its column type stays the original text and carries a warning. Never guesses a locale: regional
 * forms are read only with the source's regional profile, and only the observed forms (L2-TYPES).
 */
export type CoerceWarning = ParseWarning;
export interface CoerceResult {
  value: StudioValue;
  warning?: CoerceWarning;
  /** A civil (wall-clock) date-time without a time zone was produced. */
  civil?: true;
}

export { STRICT_DATE_RE, STRICT_DATETIME_RE, STRICT_NUMBER_RE, UNVERIFIED_LIVE_TYPES } from './regional';

export function coerceLiveValue(raw: string, field: Pick<StudioField, 'type'>, profile?: RegionalProfile): CoerceResult {
  const p = parseLiveValue(raw, field, profile);
  if (p.parsedValue !== undefined) return p.civil ? { value: p.parsedValue, civil: true } : { value: p.parsedValue };
  return { value: p.rawValue, ...(p.warning ? { warning: p.warning } : {}) };
}
