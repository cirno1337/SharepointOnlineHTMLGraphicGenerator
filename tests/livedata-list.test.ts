import { describe, expect, it } from 'vitest';
import { coerceLiveValue } from '../src/core/livedata/list/coerce';
import { LIST_LIMITS } from '../src/core/livedata/list/constants';
import { lookupListResult, parseListResult, sanitizeHostCode } from '../src/core/livedata/list/parse';
import { projectListLiveData } from '../src/core/livedata/list/project';
import { field, LIST_CONTENT, LIST_FX, LIST_KEY, LIST_SCHEMA, listSchema, withContent } from './listLiveFixtures';

const code = (r: { ok: boolean; code?: string }) => (r.ok ? 'ok' : r.code);

describe('List LiveData parser (observed format "rows")', () => {
  it('fixture is shape-faithful: 78 internal-name headers incl. system and person fields, 23 positional string rows', () => {
    expect(LIST_FX.key.startsWith('list:')).toBe(true);
    expect(Object.keys(LIST_FX.result).sort()).toEqual(['content', 'format', 'spItemUrl']);
    expect(LIST_CONTENT.headers).toHaveLength(78);
    for (const s of ['ID', 'Author', 'Editor', 'GUID', '_ComplianceTag', 'AppAuthor']) expect(LIST_CONTENT.headers).toContain(s);
    expect(LIST_CONTENT.rows).toHaveLength(23);
    expect(LIST_CONTENT.rows.every((r) => r.length === 78 && r.every((c) => typeof c === 'string'))).toBe(true);
  });

  it('valid payload and lookup by spItemUrl', () => {
    const g = { [LIST_KEY]: LIST_FX.result };
    const l = lookupListResult(g, LIST_KEY);
    expect(l.ok).toBe(true);
    const p = parseListResult(l.ok ? l.raw : null);
    expect(p.ok && p.value.rows.length).toBe(23);
    expect(lookupListResult(undefined, LIST_KEY)).toEqual({ ok: false, code: 'no-results-global' });
    expect(lookupListResult({}, LIST_KEY)).toEqual({ ok: false, code: 'no-prefetch' });
    expect(lookupListResult({ other: 1 }, LIST_KEY)).toEqual({ ok: false, code: 'no-prefetch' });
  });

  it('empty list, missing rows, zero headers, missing content, wrong format, malformed JSON', () => {
    expect(parseListResult(withContent({ headers: ['Title'], rows: [] }))).toMatchObject({ ok: true, value: { rows: [] } });
    expect(parseListResult(withContent({ headers: ['Title'] }))).toMatchObject({ ok: true, value: { rows: [] } });
    expect(code(parseListResult(withContent({ headers: [], rows: [] })))).toBe('no-headers');
    expect(code(parseListResult({ format: 'rows' }))).toBe('missing-content');
    expect(code(parseListResult({ ...LIST_FX.result, format: 'xlsx-sheets' }))).toBe('unsupported-format');
    expect(code(parseListResult({ ...LIST_FX.result, format: undefined }))).toBe('unsupported-format');
    expect(code(parseListResult(withContent('{"headers":')))).toBe('malformed-json');
    expect(code(parseListResult(withContent('[1,2]')))).toBe('malformed-json');
    expect(code(parseListResult({ ...LIST_FX.result, content: 5 }))).toBe('malformed-json');
    expect(code(parseListResult('rows'))).toBe('unsupported-format');
    expect(code(parseListResult(null))).toBe('no-prefetch');
  });

  it('host error and errorCode: sanitized code only, never the message', () => {
    expect(parseListResult({ error: 'Access denied for alex@contoso.com', errorCode: 'accessDenied' })).toEqual({ ok: false, code: 'host-error', hostErrorCode: 'accessDenied' });
    expect(parseListResult({ error: 'x', errorCode: '<script>alert(1)</script>' })).toEqual({ ok: false, code: 'host-error' });
    expect(parseListResult({ ...LIST_FX.result, errorCode: 'throttled' })).toEqual({ ok: false, code: 'host-error', hostErrorCode: 'throttled' });
    expect(parseListResult({ error: { nested: true } })).toEqual({ ok: false, code: 'host-error' });
    expect(sanitizeHostCode('a'.repeat(61))).toBeUndefined();
  });

  it('duplicate, too many, hostile and prototype-key headers are refused', () => {
    expect(code(parseListResult(withContent({ headers: ['Title', 'Title'], rows: [] })))).toBe('duplicate-header');
    expect(code(parseListResult(withContent({ headers: Array.from({ length: LIST_LIMITS.maxHeaders + 1 }, (_, i) => `F${i}`), rows: [] })))).toBe('too-many-headers');
    for (const h of ['__proto__', 'constructor', 'prototype', 'Has space', '<img>', '1Starts', '', 'x'.repeat(200), 'a"b']) {
      expect(code(parseListResult(withContent({ headers: ['Title', h], rows: [] }))), h).toBe('bad-header');
    }
    expect(code(parseListResult(withContent({ headers: ['Title', 7], rows: [] })))).toBe('bad-header');
  });

  it('short rows are padded, wider rows and non-array rows refused, too many rows refused', () => {
    const p = parseListResult(withContent({ headers: ['Title', 'B', 'C'], rows: [['a'], ['a', 'b', 'c']] }));
    expect(p).toMatchObject({ ok: true, value: { rows: [['a', '', ''], ['a', 'b', 'c']], paddedRows: 1 } });
    expect(code(parseListResult(withContent({ headers: ['Title'], rows: [['a', 'b']] })))).toBe('row-too-wide');
    expect(code(parseListResult(withContent({ headers: ['Title'], rows: [{ Title: 'x' }] })))).toBe('bad-rows');
    expect(code(parseListResult(withContent({ headers: ['Title'], rows: 'x' })))).toBe('bad-rows');
    expect(code(parseListResult(withContent({ headers: ['Title'], rows: Array.from({ length: LIST_LIMITS.maxRows + 1 }, () => ['a']) })))).toBe('too-many-rows');
  });

  it('payload limit, very large values, null-like cells, Unicode, HTML and formula-like text stay inert', () => {
    expect(code(parseListResult(withContent('x'.repeat(LIST_LIMITS.maxContentChars + 1))))).toBe('payload-too-large');
    const big = 'y'.repeat(LIST_LIMITS.maxValueChars + 50);
    const hostile = ['<img src=x onerror=alert(1)>', '=HYPERLINK("http://evil")', 'Zażółć 😀 ‮', '{{constructor}}', '</script><script>x</script>'];
    const p = parseListResult(withContent({ headers: ['Title', 'B', 'C', 'D', 'E', 'F', 'G'], rows: [[big, null, 3, true, { o: 1 }, [1], hostile.join('|')]] }));
    expect(p.ok).toBe(true);
    if (!p.ok) return;
    const [r] = p.value.rows as [string[]];
    expect(r[0]).toHaveLength(LIST_LIMITS.maxValueChars);
    expect(r.slice(1, 6)).toEqual(['', '3', 'true', '', '']);
    expect(r[6]).toBe(hostile.join('|'));
  });
});

describe('List LiveData projection (default deny)', () => {
  it('only approved, schema-known, delivered fields survive; sensitive extra fields never appear', () => {
    const p = projectListLiveData(LIST_FX.result, ['Title', 'SyntheticCol12'], LIST_SCHEMA);
    expect(p.ok).toBe(true);
    if (!p.ok) return;
    expect(p.value.fields.map((f) => f.internalName)).toEqual(['Title', 'SyntheticCol12']);
    expect(p.value.records).toHaveLength(23);
    expect(p.value.deliveredFieldCount).toBe(78);
    for (const r of p.value.records) expect(Object.keys(r.values).sort()).toEqual(['SyntheticCol12', 'Title']);
    const dump = JSON.stringify(p);
    for (const leak of ['Alex Example', '00000000-0000-4000', 'Author', 'Editor', 'GUID', '_ComplianceTag', 'SyntheticCol1"']) expect(dump, leak).not.toContain(leak);
    expect(Object.getPrototypeOf(p.value.records[0]!.values)).toBeNull();
    expect(p.value.records[0]!.id).toBe('1');
  });

  it('system fields are excluded unless explicitly approved; approved person field is display text only', () => {
    const none = projectListLiveData(LIST_FX.result, ['Title'], LIST_SCHEMA);
    expect(none.ok && none.value.fields.some((f) => f.system)).toBe(false);
    const withAuthor = projectListLiveData(LIST_FX.result, ['Title', 'Author'], LIST_SCHEMA);
    expect(withAuthor.ok && withAuthor.value.records[0]!.values.Author).toBe('Alex Example');
  });

  it('missing and unknown fields produce controlled warnings, not errors; duplicates and prototype names are ignored', () => {
    const p = projectListLiveData(LIST_FX.result, ['Title', 'Gone', 'NotInSchema', 'Title', '__proto__'], listSchema([field('Title', 'text'), field('Gone', 'text')]));
    expect(p.ok).toBe(true);
    if (!p.ok) return;
    expect(p.value.fields.map((f) => f.internalName)).toEqual(['Title']);
    expect(p.value.warnings).toEqual(expect.arrayContaining([{ code: 'field-missing', field: 'Gone' }, { code: 'field-not-in-schema', field: 'NotInSchema' }]));
  });

  it('malicious unused fields have no effect, and parse failures are passed through with their code', () => {
    const rows = [['ok', '<script>x</script>', '__proto__']];
    const p = projectListLiveData(withContent({ headers: ['Title', 'Evil', 'AlsoEvil'], rows }), ['Title'], LIST_SCHEMA);
    expect(p.ok && JSON.stringify(p.value)).not.toMatch(/script|__proto__|Evil/);
    expect(projectListLiveData(withContent({ headers: ['Title', 'Title'], rows: [] }), ['Title'], LIST_SCHEMA)).toEqual({ ok: false, code: 'duplicate-header' });
    expect(projectListLiveData({ error: 'denied', errorCode: 'accessDenied' }, ['Title'], LIST_SCHEMA)).toEqual({ ok: false, code: 'host-error', hostErrorCode: 'accessDenied' });
  });

  it('volume warnings and coercion warnings carry counts and approved names only', () => {
    const rows = Array.from({ length: 600 }, (_, i) => [String(i + 1), i % 2 ? '12.5' : '1 234,5']);
    const p = projectListLiveData(withContent({ headers: ['ID', 'SyntheticCol13'], rows }), ['SyntheticCol13'], LIST_SCHEMA);
    expect(p.ok).toBe(true);
    if (!p.ok) return;
    expect(p.value.warnings).toEqual(expect.arrayContaining([{ code: 'rows-over-500', count: 600 }, { code: 'uncoerced-number', field: 'SyntheticCol13', count: 300 }]));
    expect(p.value.records[1]!.values.SyntheticCol13).toBe(12.5);
    expect(p.value.records[0]!.values.SyntheticCol13).toBe('1 234,5');
  });
});

describe('List LiveData coercion (conservative)', () => {
  const t = (type: Parameters<typeof field>[1], raw: string) => coerceLiveValue(raw, { type });
  it('text-like stays text; person stays a display string', () => {
    expect(t('text', '<b>x</b>')).toEqual({ value: '<b>x</b>' });
    expect(t('person', 'Alex Example')).toEqual({ value: 'Alex Example' });
    expect(t('choice', 'Open')).toEqual({ value: 'Open' });
    expect(t('text', '')).toEqual({ value: null });
  });
  it('numbers: invariant form only; localized, grouped, NaN and Infinity stay text with a warning', () => {
    expect(t('number', '42')).toEqual({ value: 42 });
    expect(t('number', '-3.25')).toEqual({ value: -3.25 });
    expect(t('currency', '1e3')).toEqual({ value: 1000 });
    for (const bad of ['1,5', '1 234', '1.234,5', 'NaN', 'Infinity', '-Infinity', '0x10', '12abc', ' 12', '+5', '01', '1e999']) {
      expect(t('number', bad), bad).toEqual({ value: bad, warning: 'uncoerced-number' });
    }
  });
  it('booleans: only true/false/1/0; anything else stays text with a warning (never false)', () => {
    expect(t('boolean', 'true')).toEqual({ value: true });
    expect(t('boolean', 'FALSE')).toEqual({ value: false });
    expect(t('boolean', '1')).toEqual({ value: true });
    expect(t('boolean', '0')).toEqual({ value: false });
    expect(t('boolean', 'Yes')).toEqual({ value: 'Yes', warning: 'uncoerced-boolean' });
    expect(t('boolean', 'Tak')).toEqual({ value: 'Tak', warning: 'uncoerced-boolean' });
  });
  it('dates: strict ISO only, UTC explicit, no roll-over, localized forms stay text', () => {
    expect(t('date', '2026-03-01')).toEqual({ value: '2026-03-01' });
    expect(t('date', '2026-03-01T23:30:00Z')).toEqual({ value: '2026-03-01T23:30:00Z', warning: 'uncoerced-date' }); // zone of date-only values is unobserved
    expect(t('datetime', '2026-03-01T10:00:00Z')).toEqual({ value: '2026-03-01T10:00:00.000Z' });
    expect(t('datetime', '2026-03-01T10:00:00+02:00')).toEqual({ value: '2026-03-01T08:00:00.000Z' });
    for (const bad of ['2026-02-31', '01/03/2026', '1.3.2026', '2026-03-01 10:00', '2026-03-01T10:00:00', '2026-13-01', 'today']) {
      expect(t('datetime', bad).warning, bad).toBe('uncoerced-date');
    }
    expect(t('date', '2026-02-31')).toEqual({ value: '2026-02-31', warning: 'uncoerced-date' });
  });
  it('unverified types (multi-choice, lookup, url, taxonomy...) stay text with a warning; no separator parsing', () => {
    for (const ty of ['multi-choice', 'multi-person', 'lookup', 'multi-lookup', 'url', 'image', 'location', 'taxonomy'] as const) {
      expect(t(ty, 'a;#b')).toEqual({ value: 'a;#b', warning: 'unverified-type' });
    }
  });
});
