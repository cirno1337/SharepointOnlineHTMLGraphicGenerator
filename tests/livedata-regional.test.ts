import { JSDOM, VirtualConsole } from 'jsdom';
import { describe, expect, it } from 'vitest';
import type { DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import { aggregate, applyFilters } from '../src/core/data/transform';
import { RegionalProfileSchema, type DataSource, type RegionalProfile } from '../src/core/data/types';
import { formatDate, kpiViewModel, resolveData } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { coerceLiveValue } from '../src/core/livedata/list/coerce';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { projectListLiveData } from '../src/core/livedata/list/project';
import { liveInterpretation, parseLiveValue, parseRegionalDateTime, splitByChoices, parseRegionalNumber, regionalProfileFromSharePoint, runtimeRegionalProfile } from '../src/core/livedata/list/regional';
import { emptyProject, parseProject, projectAtRest, type Project } from '../src/core/project';
import { responseToObject } from '../src/editor/RegionalProfileEditor';
import { field, listSchema } from './listLiveFixtures';

/**
 * EXPERIMENTAL SharePoint-regional LiveData coercion (L2-TYPES, TENANT_OBSERVED_ONCE). The RegionalSettings response
 * below has the shape and the non-identifying values SharePoint Online returned for the test site (locale 2057).
 */
const RS = { AM: 'AM', DateFormat: 1, DateSeparator: '/', DecimalSeparator: '.', DigitGrouping: '3;0', LocaleId: 2057, NegNumberMode: 1, NegativeSign: '-', PM: 'PM', ThousandSeparator: ',', Time24: true, TimeSeparator: ':' };
const TZ = { Description: '(UTC) Dublin, Edinburgh, Lisbon, London', Id: 2, Information: { Bias: 0, DaylightBias: -60, StandardBias: 0 } };
const GB = regionalProfileFromSharePoint(RS, TZ, '2026-11-30T07:40:00.000Z') as RegionalProfile;
const dt = { type: 'datetime' } as const;
const num = { type: 'number' } as const;
const bool = { type: 'boolean' } as const;
const lookup = { type: 'lookup' } as const;

describe('regional profile from SharePoint RegionalSettings', () => {
  it('keeps only the regional facts, each with its evidence, and validates against the project schema', () => {
    expect(GB).toMatchObject({ v: 1, origin: 'sharepoint-web-regional-settings', localeId: 2057, dateOrder: 'dmy', dateSeparator: '/', timeSeparator: ':', time24: true, decimalSeparator: '.', thousandSeparator: ',', digitGrouping: '3;0', negativeSign: '-', booleanLabels: { true: ['Yes'], false: ['No'] }, siteTimeZoneMetadata: { id: 2, bias: 0, daylightBias: -60, standardBias: 0 }, liveDataTimeZoneSemantics: 'unknown' });
    expect(Object.keys(GB.evidence).sort()).toEqual(['booleanLabels', 'dateOrder', 'dateSeparator', 'decimalSeparator', 'digitGrouping', 'localeId', 'negativeSign', 'siteTimeZoneMetadata', 'thousandSeparator', 'time24', 'timeSeparator']);
    expect(GB.evidence.dateOrder).toContain('not documented');
    expect(RegionalProfileSchema.safeParse(GB).success).toBe(true);
  });

  it('does not map an unobserved DateFormat or invent boolean labels for another locale', () => {
    const us = regionalProfileFromSharePoint({ ...RS, DateFormat: 0, LocaleId: 1033 }, undefined);
    expect(us?.dateOrder).toBe('unknown');
    expect(us?.booleanLabels).toBeUndefined();
    expect(regionalProfileFromSharePoint(null, null)).toBeNull();
    expect(regionalProfileFromSharePoint({ ...RS, DecimalSeparator: '<script>' }, undefined)?.decimalSeparator).toBeUndefined();
  });

  it('adversarial: hostile separators, malformed LCID, unknown DateFormat codes and control characters are dropped, never guessed', () => {
    for (const bad of ['1', 'a', 'é', '\u0000', '\n', '', '....', 7, null]) {
      const p = regionalProfileFromSharePoint({ ...RS, DecimalSeparator: bad, ThousandSeparator: bad, DateSeparator: bad }, undefined) as RegionalProfile;
      expect(p.decimalSeparator, String(bad)).toBeUndefined();
      expect(p.dateSeparator, String(bad)).toBeUndefined();
      expect(RegionalProfileSchema.safeParse(p).success).toBe(true); // a hostile response can never break project loading
    }
    expect(regionalProfileFromSharePoint({ ...RS, DecimalSeparator: '.', ThousandSeparator: '\u00a0' }, undefined)?.thousandSeparator).toBe('\u00a0');
    for (const lcid of [-1, 1.5, '2057', 1e9, Number.NaN]) expect(regionalProfileFromSharePoint({ ...RS, LocaleId: lcid }, undefined)?.localeId, String(lcid)).toBeUndefined();
    for (const code of [0, 2, 3, 99, -1, '1', null]) expect(regionalProfileFromSharePoint({ ...RS, DateFormat: code }, undefined)?.dateOrder, String(code)).toBe('unknown');
    expect(regionalProfileFromSharePoint({ ...RS, DigitGrouping: '3;<b>' }, undefined)?.digitGrouping).toBeUndefined();
    const tz = regionalProfileFromSharePoint(RS, { Description: 'UTC\u202e\u0007 London', Id: 2, Information: { Bias: 'x' } }) as RegionalProfile;
    expect(tz.siteTimeZoneMetadata?.description).toBe('UTC London');
    expect(tz.siteTimeZoneMetadata?.bias).toBeUndefined();
  });

  it('time zone metadata never changes how a LiveData date-time is read (no conversion, no Z)', () => {
    const shifted = regionalProfileFromSharePoint(RS, { ...TZ, Information: { Bias: -120, DaylightBias: -60, StandardBias: 0 } }) as RegionalProfile;
    expect(parseLiveValue('30/11/2026 07:05', dt, shifted).parsedValue).toBe('2026-11-30T07:05');
    expect(parseLiveValue('30/11/2026 07:05', dt, GB).parsedValue).toBe('2026-11-30T07:05');
  });

  it('accepts the JSON (nometadata or verbose) and the Atom XML a browser shows for the _api address', () => {
    expect(responseToObject(JSON.stringify(RS))).toMatchObject({ LocaleId: 2057 });
    expect(responseToObject(JSON.stringify({ d: RS }))).toMatchObject({ DateFormat: 1 });
    const xml = `<?xml version="1.0" encoding="utf-8"?><entry xmlns="http://www.w3.org/2005/Atom" xmlns:d="http://schemas.microsoft.com/ado/2007/08/dataservices" xmlns:m="http://schemas.microsoft.com/ado/2007/08/dataservices/metadata"><content type="application/xml"><m:properties><d:DateFormat m:type="Edm.Int32">1</d:DateFormat><d:DateSeparator>/</d:DateSeparator><d:DecimalSeparator>.</d:DecimalSeparator><d:LocaleId m:type="Edm.Int32">2057</d:LocaleId><d:ThousandSeparator>,</d:ThousandSeparator><d:Time24 m:type="Edm.Boolean">true</d:Time24><d:TimeSeparator>:</d:TimeSeparator><d:Information m:type="SP.TimeZoneInformation"><d:Bias m:type="Edm.Int32">0</d:Bias></d:Information></m:properties></content></entry>`;
    const o = responseToObject(xml, new new JSDOM('').window.DOMParser());
    expect(o).toMatchObject({ DateFormat: 1, LocaleId: 2057, Time24: true, DateSeparator: '/', Information: { Bias: 0 } });
    expect(regionalProfileFromSharePoint(o, undefined)?.dateOrder).toBe('dmy');
    expect(responseToObject('not a response')).toBeNull();
  });

  it('the runtime profile keeps parsing facts only (no evidence text, time zone or retrieval time)', () => {
    const r = runtimeRegionalProfile(GB) as RegionalProfile;
    expect(r.evidence).toEqual({});
    expect(r).not.toHaveProperty('siteTimeZoneMetadata');
    expect(r.liveDataTimeZoneSemantics).toBe('unknown');
    expect(r).not.toHaveProperty('retrievedAt');
    expect(r).not.toHaveProperty('localeId');
  });
});

describe('DateTime: DD/MM/YYYY HH:mm (DMY, 24-hour) as a civil value', () => {
  it('parses the observed form to a civil YYYY-MM-DDTHH:mm without Z, keeping the raw string', () => {
    expect(parseLiveValue('30/11/2026 07:05', dt, GB)).toEqual({ rawValue: '30/11/2026 07:05', parsedValue: '2026-11-30T07:05', confidence: 'regional-profile', civil: true });
    expect(parseRegionalDateTime('01/01/2026 00:00', GB)).toBe('2026-01-01T00:00'); // midnight
    expect(parseRegionalDateTime('31/12/2026 23:59', GB)).toBe('2026-12-31T23:59');
    expect(parseRegionalDateTime('13/01/2026 10:00', GB)).toBe('2026-01-13T10:00'); // day > 12: day first
  });

  it('rejects impossible dates and times, roll-over, leap-year errors and other forms', () => {
    for (const s of ['31/02/2026 10:00', '29/02/2026 10:00', '01/13/2026 10:00', '00/01/2026 10:00', '01/01/2026 24:00', '01/01/2026 23:60', '1/1/2026 9:05', '01/01/26 10:00', '01/01/2026 10:00:00', '01/01/2026 10:00 AM', '01-01-2026 10:00', ' 01/01/2026 10:00', '01/01/2026', '2026/01/01 10:00']) {
      expect(parseRegionalDateTime(s, GB), s).toBeNull();
      expect(parseLiveValue(s, dt, GB).parsedValue, s).toBeUndefined();
    }
    expect(parseRegionalDateTime('29/02/2028 10:00', GB)).toBe('2028-02-29T10:00'); // leap year
    expect(parseRegionalDateTime('29/02/2100 10:00', GB)).toBeNull(); // not a leap year
    expect(parseRegionalDateTime('29/02/2000 10:00', GB)).toBe('2000-02-29T10:00');
  });

  it('without a DMY, 24-hour profile the slash form is ambiguous and stays text; ISO stays exact', () => {
    expect(parseLiveValue('05/06/2026 10:00', dt)).toEqual({ rawValue: '05/06/2026 10:00', confidence: 'ambiguous', warning: 'uncoerced-date' });
    expect(parseLiveValue('05/06/2026 10:00', dt, { ...GB, dateOrder: 'mdy' }).confidence).toBe('ambiguous');
    expect(parseLiveValue('05/06/2026 10:00', dt, { ...GB, time24: false }).confidence).toBe('ambiguous');
    expect(parseLiveValue('2026-06-05T10:00:00Z', dt, GB)).toMatchObject({ parsedValue: '2026-06-05T10:00:00.000Z', confidence: 'exact' });
  });

  it('date-only columns read the observed DD/MM/YYYY form with a DMY profile only (L2-TYPES-V08), never converted', () => {
    expect(parseLiveValue('05/06/2026', { type: 'date' }, GB)).toEqual({ rawValue: '05/06/2026', parsedValue: '2026-06-05', confidence: 'regional-profile' });
    expect(parseLiveValue('05/06/2026 00:00', { type: 'date' }, GB).parsedValue).toBeUndefined();
    expect(parseLiveValue('05/06/2026', { type: 'date' })).toMatchObject({ confidence: 'unsupported', warning: 'uncoerced-date' }); // no profile
    expect(parseLiveValue('05/06/2026', { type: 'date' }, { ...GB, dateOrder: 'mdy' }).parsedValue).toBeUndefined();
    for (const s of ['31/02/2026', '5/6/2026', '05-06-2026', '05/06/26', '00/01/2026']) expect(parseLiveValue(s, { type: 'date' }, GB).parsedValue, s).toBeUndefined();
    expect(parseLiveValue('2026-06-05', { type: 'date' }, GB)).toMatchObject({ parsedValue: '2026-06-05', confidence: 'exact' });
  });

  it('civil values are formatted, compared, filtered and aggregated as wall-clock times, never labelled UTC', () => {
    expect(formatDate('2026-11-30T07:05', false)).toBe('2026-11-30 07:05');
    expect(formatDate('2026-11-30T07:05', false)).not.toContain('UTC');
    const schema = listSchema([field('When', 'datetime')]);
    const recs = ['2026-01-15T10:30', '2026-03-01T00:00', '2026-02-10T23:59'].map((v, i) => ({ id: String(i), values: { When: v } }));
    expect(new Date(aggregate(recs, schema, { fn: 'max', field: 'When' }) as number).toISOString().slice(0, 16)).toBe('2026-03-01T00:00');
    expect(applyFilters(recs, schema, [{ field: 'When', op: 'after', value: '2026-02-01' }]).map((r) => r.id)).toEqual(['1', '2']);
    expect(applyFilters(recs, schema, [{ field: 'When', op: 'before', value: '2026-02-01' }]).map((r) => r.id)).toEqual(['0']);
  });
});

describe('Number: profile-driven, whole-string validation', () => {
  it('thousands, decimals, negatives and integers', () => {
    expect(parseRegionalNumber('9,999', GB)).toBe(9999);
    expect(parseRegionalNumber('9,999.50', GB)).toBe(9999.5);
    expect(parseRegionalNumber('-1,234,567.25', GB)).toBe(-1234567.25);
    expect(parseRegionalNumber('999', GB)).toBe(999);
    expect(parseRegionalNumber('0.5', GB)).toBe(0.5);
    expect(parseRegionalNumber('-0', GB)).toBe(0);
    expect(parseLiveValue('9,999', num, GB)).toEqual({ rawValue: '9,999', parsedValue: 9999, confidence: 'regional-profile' });
    expect(parseLiveValue('42', num, GB)).toEqual({ rawValue: '42', parsedValue: 42, confidence: 'exact' });
  });

  it('rejects malformed grouping, spaces, other signs, exponents, ambiguous separators and imprecise values', () => {
    for (const s of ['9,99', '99,99,999', ',999', '9,999,', '9,,999', '09,999', '1.234,5', '1,234.5.6', '9 999', ' 9,999', '9,999 ', '+9,999', '(9,999)', '9,999-', '1e5', 'NaN', 'Infinity', '٩٩٩', '1,234,567,890,123,456', '0.1234567890123456']) {
      expect(parseRegionalNumber(s, GB), s).toBeNull();
      const p = parseLiveValue(s, num, GB);
      expect(p.parsedValue, s).toBeUndefined();
      expect(p.rawValue).toBe(s);
    }
  });

  it('without a profile a grouped number is ambiguous text; with a profile that reuses one separator nothing is read', () => {
    expect(parseLiveValue('9,999', num)).toEqual({ rawValue: '9,999', confidence: 'ambiguous', warning: 'uncoerced-number' });
    expect(parseLiveValue('9.5', num)).toMatchObject({ parsedValue: 9.5, confidence: 'exact' });
    expect(parseRegionalNumber('9,999', { ...GB, decimalSeparator: ',' })).toBeNull();
    expect(parseRegionalNumber('9,999', { ...GB, digitGrouping: '3;2;0' })).toBeNull();
    expect(parseRegionalNumber('9 999,5', { ...GB, thousandSeparator: ' ', decimalSeparator: ',' })).toBe(9999.5); // separators come from the profile only
  });

  it('observed currency (leading symbol, minus first) and percent (whole percent with %) forms (L2-TYPES-V08)', () => {
    const cur = { type: 'currency' } as const;
    expect(parseLiveValue('£9,999.99', cur, GB)).toEqual({ rawValue: '£9,999.99', parsedValue: 9999.99, confidence: 'regional-profile' });
    expect(parseLiveValue('-£999.99', cur, GB).parsedValue).toBe(-999.99);
    expect(parseLiveValue('£0.50', cur, GB).parsedValue).toBe(0.5);
    for (const s of ['£-9.99', '££9.99', '9.99£', '£ 9.99', 'GBP 9.99', '£9,99', '-£', '£']) expect(parseLiveValue(s, cur, GB).parsedValue, s).toBeUndefined();
    expect(parseLiveValue('£9.99', cur)).toMatchObject({ confidence: 'unsupported', warning: 'uncoerced-number' }); // no profile
    expect(parseLiveValue('£9.99', num, GB).parsedValue).toBeUndefined(); // symbol only on currency columns
    expect(parseLiveValue('99%', num, GB)).toEqual({ rawValue: '99%', parsedValue: 0.99, confidence: 'regional-profile' });
    expect(parseLiveValue('7%', num, GB).parsedValue).toBe(0.07);
    expect(parseLiveValue('100%', num, GB).parsedValue).toBe(1);
    expect(parseLiveValue('-12.5%', num, GB).parsedValue).toBe(-0.125);
    for (const s of ['%', '99 %', '99%%', '%99']) expect(parseLiveValue(s, num, GB).parsedValue, s).toBeUndefined();
    expect(parseLiveValue('99%', { type: 'currency' }, GB).parsedValue).toBeUndefined();
  });
});

describe('Boolean, Lookup and Person', () => {
  it('observed Yes/No through the profile map; invariant true/false and 1/0; other words stay text', () => {
    expect(parseLiveValue('Yes', bool, GB)).toEqual({ rawValue: 'Yes', parsedValue: true, confidence: 'regional-profile' });
    expect(parseLiveValue('No', bool, GB)).toMatchObject({ parsedValue: false });
    expect(parseLiveValue('true', bool)).toMatchObject({ parsedValue: true, confidence: 'exact' });
    expect(parseLiveValue('0', bool)).toMatchObject({ parsedValue: false, confidence: 'exact' });
    expect(parseLiveValue('Yes', bool)).toMatchObject({ confidence: 'unsupported', warning: 'uncoerced-boolean' }); // no profile: no map
    expect(parseLiveValue('Tak', bool, GB)).toMatchObject({ confidence: 'unsupported', warning: 'uncoerced-boolean' }); // never translated
    expect(parseLiveValue('yes', bool, GB).parsedValue).toBeUndefined(); // exact label only
  });

  it('single lookup id;#display keeps the display text only; other shapes stay text', () => {
    expect(parseLiveValue('12;#Project Alpha', lookup)).toEqual({ rawValue: '12;#Project Alpha', parsedValue: 'Project Alpha', confidence: 'exact', hasId: true });
    expect(parseLiveValue(';#Project', lookup)).toMatchObject({ confidence: 'unsupported', warning: 'unverified-type' });
    expect(parseLiveValue('1;#A;#2;#B', lookup)).toMatchObject({ confidence: 'unsupported' }); // multi-lookup not implemented
    expect(parseLiveValue('Project Alpha', lookup)).toEqual({ rawValue: 'Project Alpha', parsedValue: 'Project Alpha', confidence: 'exact' }); // observed in L2-TYPES-V08
    const hostile = parseLiveValue('7;#<img src=x onerror=alert(1)>', lookup);
    expect(hostile.parsedValue).toBe('<img src=x onerror=alert(1)>'); // plain text; the renderers escape it
    expect(parseLiveValue('7;#javascript:alert(1)', lookup).parsedValue).toBe('javascript:alert(1)');
  });

  it('person stays display text; multi values ("; "-joined, L2-TYPES-V08) are split only when unambiguous', () => {
    expect(parseLiveValue('Example, Alex', { type: 'person' }, GB)).toEqual({ rawValue: 'Example, Alex', parsedValue: 'Example, Alex', confidence: 'exact' });
    expect(parseLiveValue('alex@example.com', { type: 'person' }).parsedValue).toBe('alex@example.com'); // never parsed as identity
    // one value: no separator at all
    expect(parseLiveValue('Example, Alex', { type: 'multi-person' }, GB)).toEqual({ rawValue: 'Example, Alex', parsedValue: ['Example, Alex'], confidence: 'regional-profile' });
    expect(parseLiveValue('Ref Łódź Żółw', { type: 'multi-lookup' }).parsedValue).toEqual(['Ref Łódź Żółw']);
    // several people or lookups: a value may contain "; " itself, so the cell stays text
    expect(parseLiveValue('Example, Alex; Site Visitors', { type: 'multi-person' }, GB)).toEqual({ rawValue: 'Example, Alex; Site Visitors', confidence: 'ambiguous', warning: 'ambiguous-multi' });
    expect(parseLiveValue('Ref A; Ref B', { type: 'multi-lookup' })).toMatchObject({ confidence: 'ambiguous', warning: 'ambiguous-multi' });
    expect(parseLiveValue('1;#A;#2;#B', { type: 'multi-lookup' })).toMatchObject({ confidence: 'unsupported', warning: 'unverified-type' });
    // multi-choice: split against the column's choices, only with exactly one parse
    const mc = { type: 'multi-choice' as const, metadata: { choices: ['Alpha', 'Beta', 'Gamma, Delta', 'Epsilon;Zeta', 'Łódź'] } };
    expect(parseLiveValue('Alpha; Epsilon;Zeta; Gamma, Delta', mc).parsedValue).toEqual(['Alpha', 'Epsilon;Zeta', 'Gamma, Delta']);
    expect(parseLiveValue('Beta; Łódź', mc).parsedValue).toEqual(['Beta', 'Łódź']);
    expect(parseLiveValue('Alpha; Unknown', mc)).toMatchObject({ confidence: 'ambiguous', warning: 'ambiguous-multi' }); // not a known choice
    expect(parseLiveValue('Alpha; Beta', { type: 'multi-choice' })).toMatchObject({ warning: 'ambiguous-multi' }); // no choices known
    const twoWays = { type: 'multi-choice' as const, metadata: { choices: ['A', 'B', 'A; B'] } };
    expect(parseLiveValue('A; B', twoWays)).toMatchObject({ confidence: 'ambiguous', warning: 'ambiguous-multi' }); // ["A","B"] or ["A; B"]
    expect(splitByChoices('A; B; A; B', ['A', 'B'])).toEqual(['A', 'B', 'A', 'B']);
    expect(splitByChoices('A; ', ['A'])).toBeNull();
    expect(splitByChoices(Array.from({ length: 150 }, () => 'A').join('; '), ['A'])).toBeNull(); // over 100 values
  });

  it('url and picture columns keep an https URL as text; everything else stays raw; location stays unverified', () => {
    expect(parseLiveValue('https://example.com/a?b=1&c=2', { type: 'url' })).toMatchObject({ parsedValue: 'https://example.com/a?b=1&c=2', confidence: 'exact' });
    expect(parseLiveValue('https://example.com/i.png', { type: 'image' }).parsedValue).toBe('https://example.com/i.png');
    for (const s of ['javascript:alert(1)', 'http://example.com', 'https://exa mple.com', '/sites/x', 'https://example.com/"onx=1']) expect(parseLiveValue(s, { type: 'url' }).parsedValue, s).toBeUndefined();
    expect(parseLiveValue('{"DisplayName":"X"}', { type: 'location' }, GB)).toMatchObject({ confidence: 'unsupported', warning: 'unverified-type' });
    expect(parseLiveValue('', { type: 'location' }, GB)).toEqual({ rawValue: '', parsedValue: null, confidence: 'exact' });
  });

  it('very long and Unicode strings are kept intact and never parsed by accident', () => {
    const long = '9'.repeat(5000);
    expect(parseLiveValue(long, num, GB).parsedValue).toBeUndefined();
    expect(parseLiveValue('١٢/٠١/٢٠٢٦ ١٠:٠٠', dt, GB).parsedValue).toBeUndefined();
    expect(coerceLiveValue('Zażółć 🎉', { type: 'text' }, GB).value).toBe('Zażółć 🎉');
  });
});

describe('Data Explorer interpretation text', () => {
  it('says what Studio will do, and that uncertain fields stay text', () => {
    expect(liveInterpretation(dt, GB)).toMatchObject({ status: 'regional', summary: 'Regional parsing enabled (DD/MM/YYYY HH:mm).' });
    expect(liveInterpretation(dt, GB).details.join(' ')).toContain('Timezone semantics: unverified');
    expect(liveInterpretation(num, GB).summary).toBe('Regional parsing enabled.');
    expect(liveInterpretation(bool, GB).summary).toBe('Observed Yes/No mapping.');
    expect(liveInterpretation(dt, undefined).summary).toBe('LiveData format not verified; values will remain text.');
    expect(liveInterpretation({ type: 'multi-person' }, GB).summary).toBe('Experimental: display values separated by "; ".');
    expect(liveInterpretation({ type: 'date' }, GB).summary).toBe('Regional parsing enabled (DD/MM/YYYY).');
    expect(liveInterpretation({ type: 'date' }, undefined).summary).toBe('LiveData format not verified; values will remain text.');
    expect(liveInterpretation({ type: 'location' }, GB).details.join(' ')).toContain('delivered empty');
    expect(liveInterpretation({ type: 'taxonomy' }, GB).status).toBe('unverified');
    expect(liveInterpretation({ type: 'currency' }, GB).details.join(' ')).toContain('currency symbol');
  });
});

// ---------------------------------------------------------------- pipeline, runtime parity and ZERO_DATA_AT_REST
const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const KEY = listSpItemUrl(WEB, LIST_ID);
const schema = listSchema([field('Title', 'text'), field('Amount', 'number'), field('Due', 'datetime'), field('Done', 'boolean'), field('ID', 'counter', { system: true })]);
const SENT = { amount: '73,821.55', due: '17/03/2031 13:37', title: 'SPHS_SECRET_REGIONAL_ROW_61403' };
const rows = [
  ['1', SENT.title, SENT.amount, SENT.due, 'Yes'],
  ['2', 'B', '1,000', '01/02/2031 09:00', 'No'],
  ['3', 'C', 'n/a', '31/02/2031 09:00', 'Maybe'],
];
const results = () => ({ [KEY]: { spItemUrl: KEY, format: 'rows', content: JSON.stringify({ headers: ['ID', 'Title', 'Amount', 'Due', 'Done'], rows }) } });
const source = (regional?: RegionalProfile): DataSource => ({
  id: 'rg',
  displayName: 'Synthetic list',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
  schema,
  fieldSettings: { Title: { include: true }, Amount: { include: true }, Due: { include: true }, Done: { include: true }, ID: { include: false } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true, ...(regional ? { regional } : {}) },
});
const b = (fields: string[]) => ({ dataSourceId: 'rg', fields, filters: [], sorts: [], mode: 'live' as const });
const sum: DataKpiComponent = { id: 'ks', type: 'dataKpi', label: 'Total amount', calc: { fn: 'sum', field: 'Amount' }, prefix: '', suffix: '', emptyText: 'No value', binding: b(['Amount']) };
const latest: DataKpiComponent = { id: 'kl', type: 'dataKpi', label: 'Latest due', calc: { fn: 'max', field: 'Due' }, prefix: '', suffix: '', emptyText: 'No value', binding: b(['Due']) };
const done: DataKpiComponent = { id: 'kd', type: 'dataKpi', label: 'Done', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: 'No value', binding: { ...b([]), filters: [{ field: 'Done', op: 'equals', value: true }] } };
const table: DataTableComponent = { id: 'tb', type: 'dataTable', caption: 'Items', showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'No rows to show.', binding: b(['Title', 'Amount', 'Due', 'Done']) };
function project(regional?: RegionalProfile): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: 'interactive-safe', dataSources: [source(regional)], components: [sum, latest, done, table] } };
}
function editorKpi(c: DataKpiComponent, regional?: RegionalProfile): string {
  const pr = projectListLiveData(results()[KEY], ['Amount', 'Due', 'Done'], schema, regional);
  if (!pr.ok) throw new Error('projection failed');
  const r = resolveData(c, [source(regional)], { target: 'export', previews: {}, connected: [], live: { rg: { records: pr.value.records, deliveredRows: pr.value.deliveredRows, loadedAt: '' } } });
  return kpiViewModel(c, r, 'en').value;
}
async function runtimeDoc(html: string): Promise<Document> {
  const errors: string[] = [];
  const vc = new VirtualConsole();
  vc.on('jsdomError', (e) => errors.push(String(e)));
  const dom = new JSDOM(html, { runScripts: 'dangerously', virtualConsole: vc, beforeParse: (w) => void ((w as unknown as { __LD_RESULTS__: unknown }).__LD_RESULTS__ = structuredClone(results())) });
  await new Promise((r) => setTimeout(r, 20));
  if (errors.length) throw new Error(errors.join(' | '));
  return dom.window.document;
}
const kpiText = (doc: Document, label: string) => [...doc.querySelectorAll('[data-sphs-list-live="kpi"]')].find((s) => s.textContent?.includes(label));

describe('KPIs, transforms and runtime parity with a regional profile', () => {
  it('editor pipeline: sums grouped numbers, finds the latest civil date-time, counts Yes; reports exclusions', () => {
    expect(editorKpi(sum, GB)).toBe('74,821.55');
    expect(editorKpi(latest, GB)).toBe('2031-03-17 13:37');
    expect(editorKpi(done, GB)).toBe('1');
    expect(editorKpi(sum)).toBe('No value'); // without a profile nothing is guessed
  });

  it('runtime renders the same values as the editor and explains excluded values and the time zone', async () => {
    const doc = await runtimeDoc(renderPage(project(GB), undefined, undefined, { listLive: true }));
    const s = kpiText(doc, 'Total amount');
    expect(s?.querySelector('.sphs-kpi__value')?.textContent).toBe(editorKpi(sum, GB));
    expect(s?.textContent).toContain('2 of 3 values were read as numbers; 1 value could not be read as numbers and was excluded.');
    const l = kpiText(doc, 'Latest due');
    expect(l?.querySelector('.sphs-kpi__value')?.textContent).toBe(editorKpi(latest, GB));
    expect(l?.textContent).toContain('the time zone is not verified');
    expect(l?.textContent).not.toContain('UTC');
    expect(kpiText(doc, 'Done')?.querySelector('.sphs-kpi__value')?.textContent).toBe('1');
    const t = doc.querySelector('[data-sphs-list-live="table"]');
    expect(t?.getAttribute('data-sphs-state')).toBe('TYPE_WARNING');
    expect(t?.textContent).toContain('2031-03-17 13:37');
    expect(t?.textContent).toContain('31/02/2031 09:00'); // invalid date kept as the original text
    expect(t?.textContent).toContain('Date-times are shown as SharePoint delivered them; their time zone is not verified.');
  });

  it('without a profile the runtime keeps regional values as text, as before', async () => {
    const doc = await runtimeDoc(renderPage(project(), undefined, undefined, { listLive: true }));
    expect(kpiText(doc, 'Total amount')?.querySelector('.sphs-kpi__value')?.textContent).toBe('No value');
    expect(doc.querySelector('[data-sphs-list-live="table"]')?.textContent).toContain('17/03/2031 13:37');
  });

  it('ZERO_DATA_AT_REST: the profile is saved and exported, row values and parsed values are not', async () => {
    const p = project(GB);
    const saved = JSON.stringify(projectAtRest(p));
    expect(saved).toContain('"dateOrder":"dmy"');
    const loaded = parseProject(JSON.parse(saved));
    expect(loaded.ok && loaded.project.page.dataSources[0]?.live?.regional?.dateOrder).toBe('dmy');
    const html = renderPage(p, undefined, undefined, { listLive: true });
    const doc = await runtimeDoc(html);
    for (const text of [saved, html, ...[...doc.querySelectorAll('[data-sphs-cfg]')].map((e) => e.getAttribute('data-sphs-cfg') ?? '')]) {
      for (const v of [SENT.amount, '73821.55', SENT.due, '2031-03-17', SENT.title]) expect(text.includes(v), v).toBe(false);
    }
    expect(html).not.toContain('Dublin'); // time zone metadata stays in the project, not in the page
  });
});

describe('observed LiveData shapes with an auto-discovered profile: KPIs, filters and date charts (synthetic, shape-faithful)', () => {
  // the L2-TYPES shapes: DD/MM/YYYY HH:mm (24-hour, no seconds or zone), grouped numbers, plain digits
  const shapes = [
    ['1', 'A', '9,999', '15/01/2026 09:05', 'Yes'],
    ['2', 'B', '250', '02/02/2026 17:40', 'No'],
    ['3', 'C', '1,250', '28/02/2026 23:59', 'Yes'],
    ['4', 'D', '12', '01/03/2026 00:00', 'No'],
  ];
  const auto = regionalProfileFromSharePoint(RS, TZ, '2026-11-30T08:10:00.000Z', 'sharepoint-web-regional-settings') as RegionalProfile;
  const recs = () => {
    const pr = projectListLiveData({ spItemUrl: KEY, format: 'rows', content: JSON.stringify({ headers: ['ID', 'Title', 'Amount', 'Due', 'Done'], rows: shapes }) }, ['Amount', 'Due', 'Done'], schema, auto);
    if (!pr.ok) throw new Error('projection');
    return pr.value;
  };
  const kpi = (fn: DataKpiComponent['calc']['fn'], f: string, filters: DataKpiComponent['binding']['filters'] = []) => {
    const v = recs();
    const c: DataKpiComponent = { id: 'k', type: 'dataKpi', label: 'k', calc: { fn, field: f }, prefix: '', suffix: '', emptyText: 'No value', binding: { ...b([f]), filters } };
    const r = resolveData(c, [source(auto)], { target: 'export', previews: {}, connected: [], live: { rg: { records: v.records, deliveredRows: v.deliveredRows, loadedAt: '' } } });
    return kpiViewModel(c, r, 'en');
  };

  it('Latest and Earliest Created become usable (civil values, no UTC label), with the time zone note', () => {
    expect(kpi('max', 'Due').value).toBe('2026-03-01 00:00');
    expect(kpi('min', 'Due').value).toBe('2026-01-15 09:05');
    expect(kpi('max', 'Due').description).toContain('the time zone is not verified');
    expect(kpi('max', 'Due').description).not.toContain('excluded');
    expect(recs().warnings.find((w) => w.code === 'civil-datetime')).toMatchObject({ field: 'Due', count: 4 });
  });

  it('numeric Sum, Average, Min and Max over grouped and plain values', () => {
    expect(kpi('sum', 'Amount').value).toBe('11,511');
    expect(kpi('average', 'Amount').value).toBe('2,877.75');
    expect(kpi('min', 'Amount').value).toBe('12');
    expect(kpi('max', 'Amount').value).toBe('9,999');
  });

  it('date filters and Yes/No filters work on the parsed values', () => {
    expect(kpi('count', 'Due', [{ field: 'Due', op: 'after', value: '2026-02-01' }]).value).toBe('3');
    expect(kpi('count', 'Due', [{ field: 'Due', op: 'before', value: '2026-02-01' }]).value).toBe('1');
    expect(kpi('count', 'Done', [{ field: 'Done', op: 'equals', value: true }]).value).toBe('2');
  });

  it('a chart groups the civil date-times by month in date order', async () => {
    const { chartViewModel } = await import('../src/core/data/chart');
    const vm = chartViewModel(recs().records, schema, { type: 'line', title: 't', groupBy: 'Due', agg: 'count', bucket: 'month' });
    expect(vm.ok && vm.points.map((p) => [p.label, p.value])).toEqual([['2026-01', 1], ['2026-02', 2], ['2026-03', 1]]);
    const sum = chartViewModel(recs().records, schema, { type: 'bar', title: 't', groupBy: 'Due', agg: 'sum', valueField: 'Amount', bucket: 'month', order: 'label' });
    expect(sum.ok && sum.points.map((p) => [p.label, p.value])).toEqual([['2026-01', 9999], ['2026-02', 1500], ['2026-03', 12]]);
  });

  it('ZERO_DATA_AT_REST: an auto-discovered profile is saved; the values used to check it are not', () => {
    const p = { ...project(), page: { ...project().page, dataSources: [{ ...source(), regional: auto }] } };
    const saved = JSON.stringify(projectAtRest(p));
    expect(saved).toContain('"origin":"sharepoint-web-regional-settings"');
    expect(saved).toContain('"liveDataTimeZoneSemantics":"unknown"');
    for (const v of ['9,999', '15/01/2026 09:05', '2026-01-15T09:05', '11511', '1,250']) expect(saved.includes(v), v).toBe(false);
    const html = renderPage(p, undefined, undefined, { listLive: true });
    expect(html).toContain('&quot;dateOrder&quot;:&quot;dmy&quot;');
    expect(html).not.toContain('Dublin');
    expect(html).not.toContain('retrievedAt');
  });
});

describe('T05-03 follow-up: the editor shows every discovered regional fact', () => {
  it('lists separators, grouping and negative sign, and keeps the LiveData time zone unverified', async () => {
    const { describeRegionalProfile } = await import('../src/core/livedata/list/regional');
    const facts = Object.fromEntries(describeRegionalProfile(GB).map((f) => [f.label, f.value]));
    expect(facts.Time).toBe('24-hour, separator ":"');
    expect(facts.Separators).toBe('decimal ".", thousands ",", grouping 3;0, negative sign "-"');
    expect(facts['LiveData timezone semantics']).toBe('Not verified');
  });
});
