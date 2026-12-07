import type { RegionalProfile, StudioField, StudioValue } from '../../data/types';

/**
 * EXPERIMENTAL SharePoint-regional interpretation of List LiveData strings (L2-TYPES, TENANT_OBSERVED_ONCE).
 *
 * Observed once, in one tenant (site locale 2057, 24-hour): DateTime `DD/MM/YYYY HH:mm` without seconds or zone;
 * Number with a "," thousands separator; Boolean "Yes"; User display names; some lookups `id;#display`;
 * Integer/Counter plain digits. NOT observed: date-only values, UserMulti values, other locales, 12-hour time, and
 * whether LiveData follows the site's regional settings, the viewer's preferences or another rendering context.
 *
 * Observed once more in v0.8 (L2-TYPES-V08, synthetic list, site locale 2057, D-053): date-only `DD/MM/YYYY`;
 * Currency with a leading currency symbol and the minus before it (`£9,999.99`, `-£999.99`); a percentage Number as
 * whole percent with `%`; single lookups as display text only (no `id;#`); MultiChoice, UserMulti and LookupMulti as
 * display values joined by "; "; Hyperlink and Picture columns as the URL only. Image (thumbnail) and Location columns
 * were delivered EMPTY for rows that have values, so they stay unverified. Taxonomy was not tested.
 *
 * Rules: the raw string is never destroyed; nothing is guessed; no Date.parse and no parseFloat on a regional string;
 * a value that does not match the full expected form stays text with a warning.
 */
export type ParseConfidence = 'exact' | 'regional-profile' | 'ambiguous' | 'unsupported';
export type ParseWarning = 'uncoerced-number' | 'uncoerced-boolean' | 'uncoerced-date' | 'unverified-type' | 'ambiguous-multi';
/** The column facts the parser reads: the type and, for multi-choice, its known choices. */
export type LiveFieldFacts = Pick<StudioField, 'type'> & { metadata?: Pick<NonNullable<StudioField['metadata']>, 'choices'> };

export interface ParsedLiveValue {
  rawValue: string;
  parsedValue?: StudioValue;
  confidence: ParseConfidence;
  warning?: ParseWarning;
  /** Single lookup `id;#display`: the id existed. The id itself is never kept. */
  hasId?: true;
  /** A civil (wall-clock) date-time without a time zone. */
  civil?: true;
}

/** Strict invariant decimal: optional minus, digits, optional . and digits, optional exponent. */
export const STRICT_NUMBER_RE = /^-?(?:0|[1-9]\d{0,20})(?:\.\d{1,20})?(?:[eE][+-]?\d{1,3})?$/;
export const STRICT_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
export const STRICT_DATETIME_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})$/;
/** A civil date-time produced by the regional parser: `YYYY-MM-DDTHH:mm`, never with Z or an offset. */
export const CIVIL_DATETIME_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/;
const BOOL_TRUE = new Set(['true', '1']);
const BOOL_FALSE = new Set(['false', '0']);
const MAX_SIGNIFICANT = 15;

/**
 * Types that are string-only until a shape is observed. `location` (and thumbnail `image` columns) were delivered
 * empty in L2-TYPES-V08; `taxonomy` was not tested (no term-store write allowed and the field could not be created).
 */
export const UNVERIFIED_LIVE_TYPES = new Set(['location', 'taxonomy', 'attachments', 'json', 'unknown']);
/** Observed separator of multi-value LiveData cells (L2-TYPES-V08). A value that itself contains "; " cannot be told apart. */
export const LIVE_MULTI_SEPARATOR = '; ';
const MAX_MULTI = 100;
const HTTPS_URL_RE = /^https:\/\/[^\s<>"']{1,1990}$/i;

/**
 * Splits a "; "-joined multi-choice cell into the column's known choices. Returns the values only when there is
 * exactly ONE way to cover the whole string; zero or several parses (or too many values) return null.
 */
export function splitByChoices(s: string, choices: readonly string[] | undefined): string[] | null {
  const cs = [...new Set((choices ?? []).filter((c) => c !== ''))];
  if (cs.length === 0 || s.length > 20000) return null;
  // ways[i] = number of parses of s.slice(i) (capped at 2), next[i] = the choice used by the unique parse
  const n = s.length;
  const ways = new Array<number>(n + 1).fill(0);
  const next = new Array<string | null>(n + 1).fill(null);
  ways[n] = 1;
  for (let i = n - 1; i >= 0; i--) {
    for (const c of cs) {
      if (!s.startsWith(c, i)) continue;
      const end = i + c.length;
      const after = end === n ? n : s.startsWith(LIVE_MULTI_SEPARATOR, end) && end + LIVE_MULTI_SEPARATOR.length < n ? end + LIVE_MULTI_SEPARATOR.length : -1;
      if (after < 0 || (ways[after] as number) === 0) continue;
      ways[i] = Math.min(2, (ways[i] as number) + (ways[after] as number));
      next[i] = c;
    }
  }
  if (ways[0] !== 1) return null;
  const out: string[] = [];
  let i = 0;
  while (i < n) {
    const c = next[i] as string;
    out.push(c);
    if (out.length > MAX_MULTI) return null;
    i += c.length;
    if (i < n) i += LIVE_MULTI_SEPARATOR.length;
  }
  return out;
}

/** `DD/MM/YYYY` (as observed for date-only columns) to `YYYY-MM-DD`, with the same day-month-year profile check. */
export function parseRegionalDate(s: string, p: RegionalProfile | undefined): string | null {
  if (!p || p.dateOrder !== 'dmy' || p.dateSeparator !== '/') return null;
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  if (!m) return null;
  if (!isCalendarDate(Number(m[3]), Number(m[2]), Number(m[1]))) return null;
  return `${m[3]}-${m[2]}-${m[1]}`;
}

export function isCivilDateTime(v: unknown): v is string {
  return typeof v === 'string' && CIVIL_DATETIME_RE.test(v);
}

function leap(y: number): boolean {
  return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}
const DAYS = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
/** A real calendar date (no roll-over such as 31/02). */
export function isCalendarDate(y: number, m: number, d: number): boolean {
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d) || y < 1 || y > 9999 || m < 1 || m > 12 || d < 1) return false;
  return d <= (m === 2 && leap(y) ? 29 : (DAYS[m - 1] as number));
}

function validIso(s: string): boolean {
  const y = Number(s.slice(0, 4));
  const m = Number(s.slice(5, 7));
  const d = Number(s.slice(8, 10));
  if (!isCalendarDate(y, m, d)) return false;
  if (s.length === 10) return true;
  const hh = Number(s.slice(11, 13));
  const mm = Number(s.slice(14, 16));
  return hh < 24 && mm < 60 && !Number.isNaN(new Date(s).getTime());
}

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\/-]/g, '\\$&');
}

/** The regional DateTime forms Studio can read. Only DMY + 24-hour was observed; everything else is unsupported. */
export function regionalDateTimeSupported(p: RegionalProfile | undefined): boolean {
  return !!p && p.dateOrder === 'dmy' && p.time24 === true && p.dateSeparator === '/' && p.timeSeparator === ':';
}

/** `DD/MM/YYYY HH:mm` (two-digit day, month, hour and minute, as observed) to a civil `YYYY-MM-DDTHH:mm`. */
export function parseRegionalDateTime(s: string, p: RegionalProfile | undefined): string | null {
  if (!regionalDateTimeSupported(p)) return null;
  const m = /^(\d{2})\/(\d{2})\/(\d{4}) (\d{2}):(\d{2})$/.exec(s);
  if (!m) return null;
  const [d, mo, y, h, mi] = [Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4]), Number(m[5])];
  if (!isCalendarDate(y, mo, d) || h > 23 || mi > 59) return null;
  return `${m[3]}-${m[2]}-${m[1]}T${m[4]}:${m[5]}`;
}

function significantDigits(intDigits: string, frac: string): number {
  return `${intDigits}${frac}`.replace(/^0+/, '').length;
}

/** Number separators Studio can use from a profile: distinct, single, non-digit characters with groups of three. */
export function regionalNumberSupported(p: RegionalProfile | undefined): boolean {
  if (!p || !p.decimalSeparator || !p.thousandSeparator) return false;
  const d = p.decimalSeparator;
  const g = p.thousandSeparator;
  if (d.length !== 1 || g.length !== 1 || d === g || /[\d\s+-]/.test(d) || /[\d+-]/.test(g)) return false;
  if (p.digitGrouping !== undefined && p.digitGrouping !== '3;0' && p.digitGrouping !== '3') return false;
  return (p.negativeSign ?? '-') === '-';
}

/**
 * Validates the WHOLE string against the profile's format (optional "-", digits grouped in threes or not grouped,
 * optional decimal part) and builds an invariant string before converting. Malformed grouping, spaces, other signs,
 * more than 15 significant digits, NaN and Infinity are refused.
 */
export function parseRegionalNumber(s: string, p: RegionalProfile | undefined): number | null {
  if (!regionalNumberSupported(p)) return null;
  const d = escapeRe((p as RegionalProfile).decimalSeparator as string);
  const g = escapeRe((p as RegionalProfile).thousandSeparator as string);
  const re = new RegExp(`^(-?)((?:[1-9]\\d{0,2}(?:${g}\\d{3})+)|(?:0|[1-9]\\d*))(?:${d}(\\d{1,20}))?$`);
  const m = re.exec(s);
  if (!m) return null;
  const intDigits = (m[2] as string).split((p as RegionalProfile).thousandSeparator as string).join('');
  const frac = m[3] ?? '';
  if (significantDigits(intDigits, frac) > MAX_SIGNIFICANT) return null;
  const n = Number(`${m[1]}${intDigits}${frac ? `.${frac}` : ''}`);
  if (!Number.isFinite(n)) return null;
  return Object.is(n, -0) ? 0 : n;
}

function parseInvariantNumber(s: string): number | null {
  if (!STRICT_NUMBER_RE.test(s)) return null;
  // more than 15 significant digits cannot be represented exactly; tiny exponents would silently become 0 (audit L4)
  if (s.replace(/^-/, '').replace(/[eE].*$/, '').replace('.', '').replace(/^0+/, '').length > MAX_SIGNIFICANT) return null;
  const n = Number(s);
  if (!Number.isFinite(n) || (n === 0 && /[1-9]/.test(s.replace(/[eE].*$/, '')))) return null;
  return Object.is(n, -0) ? 0 : n;
}

const unsupported = (raw: string, warning: ParseWarning): ParsedLiveValue => ({ rawValue: raw, confidence: 'unsupported', warning });
const ambiguous = (raw: string, warning: ParseWarning): ParsedLiveValue => ({ rawValue: raw, confidence: 'ambiguous', warning });

/** Parses one delivered string for its column type. `profile` is the source's regional interpretation profile, if any. */
export function parseLiveValue(raw: string, field: LiveFieldFacts, profile?: RegionalProfile): ParsedLiveValue {
  const s = raw;
  if (s === '') return { rawValue: s, parsedValue: null, confidence: 'exact' };
  switch (field.type) {
    case 'text':
    case 'long-text':
    case 'choice':
    case 'person':
      // person: observed display-name strings only; never treated as e-mail, login, claim or id
      return { rawValue: s, parsedValue: s, confidence: 'exact' };
    case 'number':
    case 'currency':
    case 'counter': {
      // observed (L2-TYPES-V08): Currency `£9,999.99` / `-£999.99` (one currency symbol, minus before it) and a
      // percentage Number as `99%` (whole percent, read as 0.99 like the REST value). Both need the regional profile.
      let body = s;
      let shaped: 'currency' | 'percent' | null = null;
      if (field.type === 'currency') {
        const m = /^(-?)\p{Sc}([0-9][\s\S]*)$/u.exec(s);
        if (m) {
          body = `${m[1] as string}${m[2] as string}`;
          shaped = 'currency';
        }
      } else if (field.type === 'number' && /^-?[0-9][^%]*%$/.test(s)) {
        body = s.slice(0, -1);
        shaped = 'percent';
      }
      const finish = (n: number): ParsedLiveValue => ({ rawValue: s, parsedValue: shaped === 'percent' ? Number((n / 100).toPrecision(15)) : n, confidence: shaped || !/^-?\d+$/.test(s) ? 'regional-profile' : 'exact' });
      if (profile && regionalNumberSupported(profile)) {
        const n = parseRegionalNumber(body, profile);
        if (n !== null) return finish(n);
        return unsupported(s, 'uncoerced-number');
      }
      if (shaped) return unsupported(s, 'uncoerced-number');
      const n = parseInvariantNumber(s);
      if (n !== null) return { rawValue: s, parsedValue: n, confidence: 'exact' };
      // "9,999" without a profile: thousands grouping or a decimal comma? Never guessed.
      return /^-?\d[\d.,\s\u00a0\u202f]*$/.test(s) ? ambiguous(s, 'uncoerced-number') : unsupported(s, 'uncoerced-number');
    }
    case 'boolean': {
      const l = s.toLowerCase();
      if (BOOL_TRUE.has(l)) return { rawValue: s, parsedValue: true, confidence: 'exact' };
      if (BOOL_FALSE.has(l)) return { rawValue: s, parsedValue: false, confidence: 'exact' };
      const labels = profile?.booleanLabels;
      if (labels?.true.includes(s)) return { rawValue: s, parsedValue: true, confidence: 'regional-profile' };
      if (labels?.false.includes(s)) return { rawValue: s, parsedValue: false, confidence: 'regional-profile' };
      return unsupported(s, 'uncoerced-boolean');
    }
    case 'date':
    {
      if (STRICT_DATE_RE.test(s) && validIso(s)) return { rawValue: s, parsedValue: s, confidence: 'exact' };
      // observed date-only form (L2-TYPES-V08): `DD/MM/YYYY`, no time; a calendar date, never converted
      const d = parseRegionalDate(s, profile);
      if (d) return { rawValue: s, parsedValue: d, confidence: 'regional-profile' };
      return unsupported(s, 'uncoerced-date');
    }
    case 'datetime': {
      if (STRICT_DATETIME_RE.test(s) && validIso(s)) return { rawValue: s, parsedValue: new Date(s).toISOString(), confidence: 'exact' };
      const civil = parseRegionalDateTime(s, profile);
      if (civil) return { rawValue: s, parsedValue: civil, confidence: 'regional-profile', civil: true };
      return /^\d{1,4}[/.-]\d{1,2}[/.-]\d{1,4}/.test(s) ? ambiguous(s, 'uncoerced-date') : unsupported(s, 'uncoerced-date');
    }
    case 'lookup': {
      // experimental single lookup, observed shape `id;#display`: the display text is kept as plain text, the id is not
      const m = /^(\d{1,12});#([\s\S]*)$/.exec(s);
      if (m && !(m[2] as string).includes(';#')) return { rawValue: s, parsedValue: m[2] as string, confidence: 'exact', hasId: true };
      // observed in L2-TYPES-V08: the display text alone
      if (!s.includes(';#')) return { rawValue: s, parsedValue: s, confidence: 'exact' };
      return unsupported(s, 'unverified-type');
    }
    case 'multi-choice':
    case 'multi-person':
    case 'multi-lookup': {
      // observed in L2-TYPES-V08: display values joined by "; " (no ids, no `;#`). Split only when unambiguous (spec §4):
      // one value (no separator at all), or a multi-choice cell with exactly one parse into the column's known choices.
      if (s.includes(';#')) return unsupported(s, 'unverified-type');
      if (!s.includes(LIVE_MULTI_SEPARATOR)) return { rawValue: s, parsedValue: [s], confidence: 'regional-profile' };
      const parsed = field.type === 'multi-choice' ? splitByChoices(s, field.metadata?.choices) : null;
      if (parsed) return { rawValue: s, parsedValue: parsed, confidence: 'regional-profile' };
      return ambiguous(s, 'ambiguous-multi');
    }
    case 'url':
    case 'image':
      // observed in L2-TYPES-V08: Hyperlink and Picture columns deliver the URL only (no description). Text only, never a link target here.
      return HTTPS_URL_RE.test(s) ? { rawValue: s, parsedValue: s, confidence: 'exact' } : unsupported(s, 'unverified-type');
    default:
      return unsupported(s, 'unverified-type');
  }
}

/**
 * Builds a profile from the SharePoint REST responses of `/_api/web/RegionalSettings` and
 * `/_api/web/RegionalSettings/TimeZone` (property names as returned by SharePoint Online and listed on the
 * Microsoft.SharePoint.Client.RegionalSettings / TimeZone / TimeZoneInformation reference pages). Only the facts Studio
 * uses are kept; nothing about the user. DateFormat's numeric meaning is not documented: only the observed value 1
 * (with LocaleId 2057 and DD/MM/YYYY LiveData) is mapped, to DMY; anything else is `unknown`.
 */
export function regionalProfileFromSharePoint(rs: unknown, tz: unknown, retrievedAt?: string, origin: RegionalProfile['origin'] = 'sharepoint-web-regional-settings'): RegionalProfile | null {
  if (!rs || typeof rs !== 'object' || Array.isArray(rs)) return null;
  const o = rs as Record<string, unknown>;
  // a separator is 1 to 3 characters that are not letters, digits or control characters (hostile values are dropped)
  const sep = (k: string) => (typeof o[k] === 'string' && /^[^\p{L}\p{N}\p{C}]{1,3}$/u.test(o[k] as string) ? (o[k] as string) : undefined);
  const nat = (v: unknown) => (typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= 100000 ? v : undefined);
  const int = (v: unknown) => (typeof v === 'number' && Number.isInteger(v) && Math.abs(v) <= 100000 ? v : undefined);
  const evidence: Record<string, string> = {};
  const p: RegionalProfile = { v: 1, origin, dateOrder: 'unknown', liveDataTimeZoneSemantics: 'unknown', evidence };
  if (retrievedAt) p.retrievedAt = retrievedAt.slice(0, 40);
  const lcid = nat(o.LocaleId);
  if (lcid !== undefined) {
    p.localeId = lcid;
    evidence.localeId = 'RegionalSettings.LocaleId';
  }
  if (o.DateFormat === 1) {
    p.dateOrder = 'dmy';
    evidence.dateOrder = 'RegionalSettings.DateFormat = 1; read as day-month-year from the L2-TYPES observation (not documented)';
  } else evidence.dateOrder = `RegionalSettings.DateFormat = ${nat(o.DateFormat) ?? 'missing or invalid'}; meaning not documented or observed, so the date order stays unknown`;
  const set = <K extends 'dateSeparator' | 'timeSeparator' | 'decimalSeparator' | 'thousandSeparator' | 'negativeSign'>(k: K, prop: string) => {
    const v = sep(prop);
    if (v !== undefined) {
      p[k] = v;
      evidence[k] = `RegionalSettings.${prop}`;
    }
  };
  set('dateSeparator', 'DateSeparator');
  set('timeSeparator', 'TimeSeparator');
  set('decimalSeparator', 'DecimalSeparator');
  set('thousandSeparator', 'ThousandSeparator');
  set('negativeSign', 'NegativeSign');
  const grouping = typeof o.DigitGrouping === 'string' && /^[0-9;]{1,20}$/.test(o.DigitGrouping) ? o.DigitGrouping : undefined;
  if (grouping !== undefined) {
    p.digitGrouping = grouping;
    evidence.digitGrouping = 'RegionalSettings.DigitGrouping';
  }
  if (typeof o.Time24 === 'boolean') {
    p.time24 = o.Time24;
    evidence.time24 = 'RegionalSettings.Time24';
  }
  if (lcid === 2057) {
    // the only observed boolean label is "Yes" (L2-TYPES); "No" is its documented-as-requested counterpart
    p.booleanLabels = { true: ['Yes'], false: ['No'] };
    evidence.booleanLabels = 'L2-TYPES observation ("Yes") for LocaleId 2057';
  }
  if (tz && typeof tz === 'object' && !Array.isArray(tz)) {
    const t = tz as Record<string, unknown>;
    const info = (t.Information && typeof t.Information === 'object' ? t.Information : {}) as Record<string, unknown>;
    const zone: NonNullable<RegionalProfile['siteTimeZoneMetadata']> = {};
    if (int(t.Id) !== undefined) zone.id = int(t.Id) as number;
    if (typeof t.Description === 'string') zone.description = t.Description.replace(/\p{C}/gu, '').slice(0, 120);
    for (const k of ['Bias', 'StandardBias', 'DaylightBias'] as const) if (int(info[k]) !== undefined) zone[(k[0]?.toLowerCase() + k.slice(1)) as 'bias' | 'standardBias' | 'daylightBias'] = int(info[k]) as number;
    if (Object.keys(zone).length) {
      p.siteTimeZoneMetadata = zone;
      evidence.siteTimeZoneMetadata = 'RegionalSettings.TimeZone: the site time zone (metadata only; it does not establish the zone of LiveData date-time strings, which stays unknown)';
    }
  }
  return p;
}

export interface LiveInterpretation {
  status: 'regional' | 'exact' | 'experimental' | 'unverified';
  summary: string;
  details: string[];
}

/** What Studio will do with a column's LiveData strings, for the Data Explorer (plain text, no values). */
export function liveInterpretation(field: Pick<StudioField, 'type'>, profile: RegionalProfile | undefined): LiveInterpretation {
  const none = 'LiveData format not verified; values will remain text.';
  switch (field.type) {
    case 'datetime':
      return regionalDateTimeSupported(profile)
        ? { status: 'regional', summary: 'Regional parsing enabled (DD/MM/YYYY HH:mm).', details: ['Profile: site regional settings.', 'Timezone semantics: unverified. Times are shown as SharePoint delivered them, without conversion.'] }
        : { status: 'unverified', summary: none, details: ['ISO date-times are read; regional date-times need a day-month-year, 24-hour site profile.'] };
    case 'date':
      return profile?.dateOrder === 'dmy' && profile.dateSeparator === '/'
        ? { status: 'regional', summary: 'Regional parsing enabled (DD/MM/YYYY).', details: ['A calendar date; no time zone conversion.'] }
        : { status: 'unverified', summary: none, details: ['ISO dates are read; regional dates need a day-month-year site profile.'] };
    case 'multi-choice':
    case 'multi-person':
    case 'multi-lookup':
      return { status: 'experimental', summary: 'Experimental: display values separated by "; ".', details: [field.type === 'multi-choice' ? 'Split only when the cell matches the column choices in exactly one way; otherwise it stays text.' : 'A single value is read; several values stay text, because a value may itself contain "; ".', 'Never read as e-mail, login or id.'] };
    case 'url':
      return { status: 'experimental', summary: 'Experimental: the https URL only (no description).', details: ['Shown as text.'] };
    case 'image':
      return { status: 'experimental', summary: 'Experimental: Picture columns deliver the https URL only.', details: ['Image (thumbnail) columns were delivered empty in the tenant test.'] };
    case 'location':
      return { status: 'unverified', summary: none, details: ['Location columns were delivered empty in the tenant test.'] };
    case 'number':
    case 'currency':
    case 'counter':
      return regionalNumberSupported(profile) ? { status: 'regional', summary: 'Regional parsing enabled.', details: [`Thousands separator "${profile?.thousandSeparator}", decimal separator "${profile?.decimalSeparator}".`, ...(field.type === 'currency' ? ['A leading currency symbol is read (as observed, e.g. "-£9.99").'] : field.type === 'number' ? ['A trailing "%" is read as a fraction (99% = 0.99).'] : [])] } : { status: 'exact', summary: 'Plain digits are read; grouped numbers stay text without a regional profile.', details: [] };
    case 'boolean':
      return profile?.booleanLabels ? { status: 'regional', summary: 'Observed Yes/No mapping.', details: ['"Yes" is true and "No" is false; true/false and 1/0 are also read. Other words stay text.'] } : { status: 'exact', summary: 'true/false and 1/0 are read; words stay text.', details: [] };
    case 'lookup':
      return { status: 'experimental', summary: 'Experimental: the display text ("id;#display" or the display text alone).', details: ['The id is never kept.'] };
    case 'person':
      return { status: 'exact', summary: 'Display name text.', details: ['Never read as e-mail, login or id.'] };
    case 'text':
    case 'long-text':
    case 'choice':
      return { status: 'exact', summary: 'Text.', details: [] };
    default:
      return { status: 'unverified', summary: none, details: [] };
  }
}

/** The parsing facts the page runtime needs (no evidence text, no time zone description, no retrieval time). */
export function runtimeRegionalProfile(p: RegionalProfile | undefined): RegionalProfile | undefined {
  if (!p) return undefined;
  const keep = ['dateOrder', 'dateSeparator', 'timeSeparator', 'time24', 'decimalSeparator', 'thousandSeparator', 'digitGrouping', 'negativeSign', 'booleanLabels'] as const;
  const out: RegionalProfile = { v: 1, origin: p.origin, dateOrder: p.dateOrder, liveDataTimeZoneSemantics: 'unknown', evidence: {} };
  for (const k of keep) if (p[k] !== undefined) (out as Record<string, unknown>)[k] = p[k];
  return out;
}

/**
 * Display names for a few Windows locale ids ([MS-LCID]); display only, never used for parsing. Unknown ids are shown
 * as numbers.
 */
const LCID_TAGS: Record<number, string> = { 1031: 'de-DE', 1033: 'en-US', 1036: 'fr-FR', 1040: 'it-IT', 1043: 'nl-NL', 1045: 'pl-PL', 1046: 'pt-BR', 2057: 'en-GB', 2070: 'pt-PT', 3082: 'es-ES' };

/** Plain-language facts of a profile for the editor (no raw REST, no values). */
export function describeRegionalProfile(p: RegionalProfile): { label: string; value: string }[] {
  const d = p.decimalSeparator;
  const g = p.thousandSeparator;
  const sample = d && g && d !== g ? `9${g}999${d}99` : 'not usable';
  const via = p.origin === 'sharepoint-web-regional-settings' ? 'Automatically discovered through the Edge session' : p.origin === 'sharepoint-pasted-response' ? 'From pasted SharePoint responses (Advanced/Offline)' : 'Entered by hand (Advanced/Offline)';
  return [
    { label: 'Regional settings', value: via },
    { label: 'Locale', value: p.localeId === undefined ? 'unknown' : `${LCID_TAGS[p.localeId] ?? 'unknown tag'} (LCID ${p.localeId})` },
    { label: 'Date format', value: p.dateOrder === 'unknown' ? 'unknown (not documented or observed; date-times stay text)' : `${p.dateOrder.toUpperCase()}${p.dateSeparator ? `, separator "${p.dateSeparator}"` : ''}` },
    { label: 'Time', value: p.time24 === true ? `24-hour${p.timeSeparator ? `, separator "${p.timeSeparator}"` : ''}` : p.time24 === false ? '12-hour (not supported for LiveData parsing yet)' : 'unknown' },
    { label: 'Number', value: sample },
    { label: 'Separators', value: `decimal "${d ?? '?'}", thousands "${g ?? '?'}", grouping ${p.digitGrouping ?? 'unknown'}, negative sign "${p.negativeSign ?? '?'}"` },
    { label: 'Time zone', value: p.siteTimeZoneMetadata?.description ?? 'not available' },
    { label: 'LiveData timezone semantics', value: 'Not verified' },
  ];
}
