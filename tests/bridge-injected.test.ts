import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { restPlan } from '../src/core/bridge/allowlist';
import { validateResult } from '../src/core/bridge/minimized';
import { readerMain } from '../browser-bridge-extension/src/injected';
import { FIXTURE_LIST_ID } from './dataFixtures';
import { defaultSharePoint, runReader, type FakePage } from './bridgeHarness';

const JOB = 'j'.repeat(20);
const base = { jobId: JOB, personFields: [] as string[], lookupFields: [] as string[] };
const parse = (s: string) => JSON.parse(s) as Record<string, unknown>;
const P = restPlan;

describe('injected reader (runs in an empty sandbox whose only global is fetch)', () => {
  it('is self-contained: no imports, no closure variables', async () => {
    const page: FakePage = { calls: [] };
    const out = parse(await runReader(page, { ...base, op: 'LISTS', path: `/sites/Projects${P.lists()}` }));
    expect(out.ok).toBe(true);
    expect(readerMain.toString()).not.toMatch(/\bimport\b|\brequire\b|\bdocument\b|\bwindow\b|\blocalStorage\b|\bcookie\b|\bXMLHttpRequest\b|\bWebSocket\b|\beval\b|new Function/);
  });

  it('the built extension contains the same self-contained function', () => {
    const dist = 'browser-bridge-extension/dist';
    if (!existsSync(dist)) return;
    const file = readdirSync(dist).filter((f) => f.endsWith('.js')).map((f) => `${dist}/${f}`).find((f) => readFileSync(f, 'utf8').includes('async function readerMain'));
    expect(file).toBeTruthy();
    const src = readFileSync(file as string, 'utf8');
    const start = src.indexOf('async function readerMain');
    // cut the function by brace matching
    let depth = 0;
    let end = start;
    for (let i = src.indexOf('{', src.indexOf(')', start)); i < src.length; i++) {
      if (src[i] === '{') depth++;
      if (src[i] === '}' && --depth === 0) {
        end = i + 1;
        break;
      }
    }
    return runReader({ calls: [] }, { ...base, op: 'LISTS', path: `/sites/Projects${P.lists()}` }, src.slice(start, end)).then((r) => expect(parse(r).ok).toBe(true));
  });

  it('issues exactly one GET with the fixed header, same-origin credentials and no body', async () => {
    const page: FakePage = { calls: [] };
    await runReader(page, { ...base, op: 'LIST_FIELDS', path: `/sites/Projects${P.fields(FIXTURE_LIST_ID)}` });
    expect(page.calls).toHaveLength(1);
    expect(page.calls[0]!.init).toEqual({ method: 'GET', credentials: 'same-origin', redirect: 'error', cache: 'no-store', headers: { Accept: 'application/json;odata=nometadata' } });
  });

  it('refuses unsafe paths and unknown operations without any request', async () => {
    for (const path of ['https://evil.example/x', '//evil.example/x', 'relative/path', '/a\\b', '/a\u0000b', '/a://b', `/${'a'.repeat(1600)}`]) {
      const page: FakePage = { calls: [] };
      expect(parse(await runReader(page, { ...base, op: 'LISTS', path })).ok).toBe(false);
      expect(page.calls).toHaveLength(0);
    }
    const page: FakePage = { calls: [] };
    expect(parse(await runReader(page, { ...base, op: 'WRITE', path: '/sites/x/_api/web' })).ok).toBe(false);
    expect(page.calls).toHaveLength(0);
  });

  it('minimizes lists and fields: only normalization properties, no descriptions, no formatting JSON, bounded schema XML', async () => {
    const page: FakePage = { calls: [] };
    const lists = parse(await runReader(page, { ...base, op: 'LISTS', path: `/sites/Projects${P.lists()}` }));
    expect(JSON.stringify(lists)).not.toMatch(/secret description|EffectiveBasePermissions|SchemaXml/);
    expect(Object.keys((lists.data as { value: object[] }).value[0]!).sort()).toEqual(['BaseTemplate', 'Hidden', 'Id', 'ItemCount', 'RootFolder', 'Title']);
    const fields = parse(await runReader(page, { ...base, op: 'LIST_FIELDS', path: `/sites/Projects${P.fields(FIXTURE_LIST_ID)}` }));
    const text = JSON.stringify(fields);
    expect(text).not.toMatch(/CustomFormatter|private note|elmType|"Description":/);
    const rows = (fields.data as { value: Record<string, unknown>[] }).value;
    expect(rows.length).toBeGreaterThan(10);
    for (const r of rows) {
      expect(String(r.SchemaXml)).toMatch(/^<Field( (Decimals|Format|ResultType|Percentage)="[A-Za-z0-9_.-]+")*\/>$/);
      expect(String(r.SchemaXml).length).toBeLessThan(200);
    }
  });

  it('keeps only requested columns, reduces people to Title and lookups to {displayValue, hasId}, drops other objects', async () => {
    const page: FakePage = {
      calls: [],
      respond: () => ({
        status: 200,
        body: {
          value: [
            { Id: 1, ID: 1, Title: 'A', Owner: { Title: 'Pat', EMail: 'pat@example.com', Id: 9, Name: 'i:0#.f|membership|pat@example.com' }, Proj: { Title: 'P1', Id: 3 }, Link: { Url: 'https://x', Description: 'd' }, Tags: ['a', 'b'], Owners: [{ Title: 'Q', EMail: 'q@example.com' }], Secret: 'x', __proto__x: 1, Count: 2, Done: false, Empty: null },
          ],
        },
      }),
    };
    const path = `/sites/Projects${P.items(FIXTURE_LIST_ID, 26, [{ internalName: 'Title', type: 'text' }, { internalName: 'Owner', type: 'person' }, { internalName: 'Proj', type: 'lookup' }, { internalName: 'Link', type: 'url' }, { internalName: 'Tags', type: 'multi-choice' }, { internalName: 'Owners', type: 'multi-person' }, { internalName: 'Count', type: 'number' }, { internalName: 'Done', type: 'boolean' }, { internalName: 'Empty', type: 'text' }])}`;
    const out = parse(await runReader(page, { ...base, op: 'LIST_ITEMS_PREVIEW', path, personFields: ['Owner', 'Owners'], lookupFields: ['Proj'] }));
    const row = (out.data as { value: Record<string, unknown>[] }).value[0]!;
    expect(row).toEqual({ Id: 1, ID: 1, Title: 'A', Owner: { Title: 'Pat' }, Proj: { displayValue: 'P1', hasId: true }, Link: null, Tags: ['a', 'b'], Owners: [{ Title: 'Q' }], Count: 2, Done: false, Empty: null });
    expect(JSON.stringify(out)).not.toMatch(/pat@example|membership|Secret|https:\/\/x/);
  });

  it('transfers at most 25 rows and discards the 26th inside the tab', async () => {
    const page: FakePage = { calls: [] };
    const path = `/sites/Projects${P.items(FIXTURE_LIST_ID, 26, [{ internalName: 'Title', type: 'text' }])}`;
    const out = parse(await runReader(page, { ...base, op: 'LIST_ITEMS_PREVIEW', path }));
    const data = out.data as { value: unknown[]; truncated: boolean };
    expect(data.value).toHaveLength(25);
    expect(data.truncated).toBe(true);
    // fewer rows than the limit: not truncated
    const few = parse(await runReader({ calls: [], respond: () => ({ status: 200, body: { value: [{ Title: 'a' }, { Title: 'b' }] } }) }, { ...base, op: 'LIST_ITEMS_PREVIEW', path }));
    expect((few.data as { truncated: boolean }).truncated).toBe(false);
  });

  it('treats hostile titles, names and cells as inert capped text and never copies prototype keys', async () => {
    const hostile = '<img src=x onerror=alert(1)><script>fetch("//evil")</script>'.repeat(100);
    const page: FakePage = {
      calls: [],
      respond: () => ({ status: 200, text: `{"value":[{"Title":${JSON.stringify(hostile)},"__proto__":{"polluted":true},"constructor":"c","Id":1}]}` }),
    };
    const path = `/sites/Projects${P.items(FIXTURE_LIST_ID, 26, [{ internalName: 'Title', type: 'text' }, { internalName: '__proto__', type: 'text' }, { internalName: 'constructor', type: 'text' }])}`;
    const out = parse(await runReader(page, { ...base, op: 'LIST_ITEMS_PREVIEW', path }));
    const row = (out.data as { value: Record<string, unknown>[] }).value[0]!;
    expect(String(row.Title).length).toBeLessThanOrEqual(2000);
    expect(Object.keys(row)).toEqual(['Title', 'Id']);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    // and the companion/Studio validation accepts it as plain data
    const validated = validateResult({ jobId: JOB, op: 'LIST_ITEMS_PREVIEW' }, JSON.stringify(out));
    expect(validated.ok).toBe(true);
  });

  it('maps failures: http errors keep the status, redirects/network errors, malformed JSON and oversize responses', async () => {
    const run = (respond: NonNullable<FakePage['respond']>) => runReader({ calls: [], respond }, { ...base, op: 'LISTS', path: `/sites/Projects${P.lists()}` }).then(parse);
    expect(await run(() => ({ status: 403 }))).toMatchObject({ ok: false, code: 'http-error', status: 403 });
    expect(await run(() => ({ status: 0, throws: true }))).toMatchObject({ ok: false, code: 'network' });
    expect(await run(() => ({ status: 200, text: '<html>login</html>' }))).toMatchObject({ ok: false, code: 'malformed-json' });
    expect(await run(() => ({ status: 200, text: 'x'.repeat(5 * 1024 * 1024 + 1) }))).toMatchObject({ ok: false, code: 'response-too-large' });
    expect(await run(() => ({ status: 200, body: {}, headers: { 'content-length': String(6 * 1024 * 1024) } }))).toMatchObject({ ok: false, code: 'response-too-large' });
    const big = { value: Array.from({ length: 500 }, (_, i) => ({ InternalName: `F${i}`, Choices: Array.from({ length: 25 }, () => 'c'.repeat(255)) })) };
    expect(await runReader({ calls: [], respond: () => ({ status: 200, body: big }) }, { ...base, op: 'LIST_FIELDS', path: `/sites/Projects${P.fields(FIXTURE_LIST_ID)}` }).then(parse)).toMatchObject({ ok: false, code: 'response-too-large' });
  });

  it('the default fake SharePoint exposes the junk the reader must drop (guards the tests above)', () => {
    expect(JSON.stringify(defaultSharePoint(`/sites/Projects${P.lists()}`))).toContain('secret description');
  });
});
