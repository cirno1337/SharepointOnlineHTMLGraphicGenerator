import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { MAX_LIST_CONTENT_CHARS, MAX_LIST_ROWS, readListRows } from '../src/core/livedata/research/listRows';

/** L1 research: the observed SharePoint List LiveData shape, synthetic values only (tests/fixtures/livedata-list). */
const fx = JSON.parse(readFileSync('tests/fixtures/livedata-list/valid.json', 'utf8')) as { key: string; result: { spItemUrl: string; format: string; content: string } };
const content = JSON.parse(fx.result.content) as { headers: string[]; rows: string[][] };
const withContent = (c: unknown) => ({ ...fx.result, content: typeof c === 'string' ? c : JSON.stringify(c) });

describe('L1 list rows reader (research, not in any runtime)', () => {
  it('fixture is shape-faithful: 78 internal names incl. system and person fields, 23 positional string rows', () => {
    expect(fx.key.startsWith('list:')).toBe(true);
    expect(fx.result.spItemUrl).toBe(fx.key);
    expect(Object.keys(fx.result).sort()).toEqual(['content', 'format', 'spItemUrl']);
    expect(content.headers).toHaveLength(78);
    for (const s of ['ID', 'Author', 'Editor', 'GUID', '_ComplianceTag', 'AppAuthor']) expect(content.headers).toContain(s);
    expect(content.rows).toHaveLength(23);
    expect(content.rows.every((r) => r.length === 78 && r.every((c) => typeof c === 'string'))).toBe(true);
  });

  it('valid result: projects to the allow-listed fields only and drops everything else on read', () => {
    const r = readListRows(fx.result, { includeFields: ['Title', 'SyntheticCol12'] });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.fields).toEqual(['Title', 'SyntheticCol12']);
    expect(r.items).toHaveLength(23);
    expect(r.totalRows).toBe(23);
    for (const it of r.items) expect(Object.keys(it).sort()).toEqual(['SyntheticCol12', 'Title']);
    expect(JSON.stringify(r)).not.toMatch(/Alex Example|00000000-0000-4000/);
    expect(Object.getPrototypeOf(r.items[0])).toBeNull();
  });

  it('empty result, missing field and row cap', () => {
    const empty = readListRows(withContent({ headers: content.headers, rows: [] }), { includeFields: ['Title'] });
    expect(empty).toMatchObject({ ok: true, items: [], totalRows: 0 });
    const missing = readListRows(fx.result, { includeFields: ['Title', 'NotThere'] });
    expect(missing).toMatchObject({ ok: true, missingFields: ['NotThere'] });
    const capped = readListRows(fx.result, { includeFields: ['Title'], maxRows: 5 });
    expect(capped).toMatchObject({ ok: true, totalRows: 23, truncated: true });
    if (capped.ok) expect(capped.items).toHaveLength(5);
  });

  it('null cells become empty text; Unicode and hostile text stay inert strings', () => {
    const rows = content.rows.slice(0, 2).map((r) => r.slice());
    const ti = content.headers.indexOf('Title');
    (rows[0] as (string | null)[])[ti] = null;
    rows[1]![ti] = 'Zażółć 😀 <img src=x onerror=alert(1)> {{x}} =1+1';
    const r = readListRows(withContent({ headers: content.headers, rows }), { includeFields: ['Title'] });
    expect(r.ok && r.items.map((i) => i.Title)).toEqual(['', 'Zażółć 😀 <img src=x onerror=alert(1)> {{x}} =1+1']);
  });

  it('refuses malformed, oversized, duplicate, prototype-polluting and wrong-format payloads', () => {
    const opts = { includeFields: ['Title'] };
    expect(readListRows(undefined, opts)).toEqual({ ok: false, error: 'no-result' });
    expect(readListRows({ ...fx.result, format: 'csv' }, opts)).toEqual({ ok: false, error: 'wrong-format' });
    expect(readListRows({ error: 'x', errorCode: 'access-denied' }, opts)).toEqual({ ok: false, error: 'host-error', detail: 'access-denied' });
    expect(readListRows(withContent('{"headers":'), opts)).toEqual({ ok: false, error: 'malformed-json' });
    expect(readListRows(withContent('x'.repeat(MAX_LIST_CONTENT_CHARS + 1)), opts)).toEqual({ ok: false, error: 'content-too-large' });
    expect(readListRows(withContent({ headers: ['Title', 'Title'], rows: [] }), opts)).toEqual({ ok: false, error: 'duplicate-headers' });
    expect(readListRows(withContent({ headers: ['Title', '__proto__'], rows: [] }), opts)).toEqual({ ok: false, error: 'bad-headers' });
    expect(readListRows(withContent({ headers: ['Title', 'Has space'], rows: [] }), opts)).toEqual({ ok: false, error: 'bad-headers' });
    expect(readListRows(withContent({ headers: ['Title'], rows: [['a', 'b']] }), opts)).toEqual({ ok: false, error: 'bad-row' });
    expect(readListRows(withContent({ headers: ['Title'], rows: [{ Title: 'keyed' }] }), opts)).toEqual({ ok: false, error: 'bad-row' });
    expect(readListRows(withContent({ headers: ['Title'], rows: Array.from({ length: MAX_LIST_ROWS + 1 }, () => ['a']) }), opts)).toEqual({ ok: false, error: 'too-many-rows' });
    const proto = readListRows(withContent({ headers: ['Title', 'constructor'], rows: [] }), { includeFields: ['constructor'] });
    expect(proto).toEqual({ ok: false, error: 'bad-headers' });
  });

  it('is not imported by the editor, exporter or runtime', () => {
    for (const f of ['src/core/livedata/runtime.src.js', 'src/core/livedata/provider.ts', 'src/core/export/exporter.ts'].filter((p) => { try { readFileSync(p); return true; } catch { return false; } })) {
      expect(readFileSync(f, 'utf8')).not.toContain('research/listRows');
    }
  });
});
