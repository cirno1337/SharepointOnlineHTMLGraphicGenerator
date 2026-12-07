import { JSDOM, VirtualConsole } from 'jsdom';
import { describe, expect, it } from 'vitest';
import { generatedListRuntimeModule, buildListRuntime } from '../scripts/make-list-runtime';
import type { DataCardsComponent, DataComponent, DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import type { DataSource } from '../src/core/data/types';
import { kpiViewModel, resolveData, tableViewModel } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { compileListManifestEntry, isValidListManifestEntry, listSpItemUrl, maskListLive } from '../src/core/livedata/list/provider';
import { projectListLiveData } from '../src/core/livedata/list/project';
import { LIST_RUNTIME_SOURCE } from '../src/core/livedata/list/runtime';
import { emptyProject, parseProject, type Project } from '../src/core/project';
import { validateHtml, validateProject } from '../src/core/validate';
import { readFileSync } from 'node:fs';
import { LIST_FX, LIST_SCHEMA, withContent } from './listLiveFixtures';

const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const KEY = listSpItemUrl(WEB, LIST_ID);
const source: DataSource = {
  id: 'live1',
  displayName: 'Synthetic list',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
  schema: LIST_SCHEMA,
  fieldSettings: Object.fromEntries(LIST_SCHEMA.fields.map((f) => [f.internalName, { include: !f.system }])),
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true },
};
const binding = (fields: string[], extra: Partial<DataTableComponent['binding']> = {}) => ({ dataSourceId: 'live1', fields, filters: [], sorts: [], mode: 'live' as const, ...extra });
const table: DataTableComponent = { id: 't1', type: 'dataTable', caption: 'Items', showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'No rows to show.', binding: binding(['Title', 'SyntheticCol12'], { sorts: [{ field: 'Title', direction: 'asc' }] }) };
const kpi: DataKpiComponent = { id: 'k1', type: 'dataKpi', label: 'Open items', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: 'No value', binding: binding([], { filters: [{ field: 'SyntheticCol12', op: 'equals', value: 'Open' }] }) };
const cards: DataCardsComponent = { id: 'c1', type: 'dataCards', caption: 'Cards', titleField: 'Title', statusField: 'SyntheticCol12', columns: 3, density: 'comfortable', statusAccent: true, maxCards: 12, emptyText: 'No items to show.', binding: binding(['Title', 'SyntheticCol12']) };

function project(components: DataComponent[], ds: DataSource[] = [source]): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: 'interactive-safe', dataSources: ds, components: [...p.page.components, ...components] } };
}

async function run(html: string, results: unknown): Promise<{ doc: Document; posted: unknown[]; fetches: number; errors: string[] }> {
  const posted: unknown[] = [];
  let fetches = 0;
  const errors: string[] = [];
  const virtualConsole = new VirtualConsole();
  virtualConsole.on('jsdomError', (e) => errors.push(String(e)));
  const dom = new JSDOM(html, {
    runScripts: 'dangerously',
    virtualConsole,
    beforeParse(w) {
      if (results !== undefined) (w as unknown as { __LD_RESULTS__: unknown }).__LD_RESULTS__ = structuredClone(results);
      w.postMessage = ((m: unknown) => posted.push(m)) as typeof w.postMessage;
      (w as unknown as { fetch: () => never }).fetch = () => {
        fetches++;
        throw new Error('no network');
      };
    },
  });
  await new Promise((r) => setTimeout(r, 20));
  if (errors.length) throw new Error(errors.join(' | '));
  return { doc: dom.window.document, posted, get fetches() { return fetches; }, errors };
}

const ok = { [KEY]: { ...LIST_FX.result, spItemUrl: KEY } };

describe('List LiveData manifest and export', () => {
  it('emits only the minimum observed entry (kind, spItemUrl, webUrl, listId), no marker, label, cslViewLink or sharing link', async () => {
    const html = renderPage(project([table]), undefined, undefined, { listLive: true });
    const m = /<script type="application\/json" class="ka-livedata-manifest">([\s\S]*?)<\/script>/.exec(html);
    expect(m).toBeTruthy();
    const entries = JSON.parse(m![1]!) as Record<string, unknown>[];
    expect(entries).toEqual([{ kind: 'list', spItemUrl: KEY, webUrl: WEB, listId: LIST_ID }]);
    expect(isValidListManifestEntry(entries[0])).toBe(true);
    expect(m![1]).not.toMatch(/label|sharing|:x:\/|guestaccess|cslViewLink/i);
    expect(html).not.toMatch(/ms-sp-authoring-source|cslViewLink|guestaccess|sharing/i);
    expect(html).toContain(`<script>\n${LIST_RUNTIME_SOURCE}\n</script>`);
    expect(validateHtml(html, { profile: 'interactive-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('refuses malformed list entries and identifiers in the validator and compiler', async () => {
    for (const bad of [{ kind: 'list', spItemUrl: KEY, webUrl: WEB }, { kind: 'list', spItemUrl: KEY, webUrl: WEB, listId: LIST_ID, label: 'x' }, { kind: 'file', spItemUrl: KEY, webUrl: WEB, listId: LIST_ID }, { kind: 'list', spItemUrl: `${KEY}x`, webUrl: WEB, listId: LIST_ID }, { kind: 'list', spItemUrl: listSpItemUrl('https://evil.example/sites/x', LIST_ID), webUrl: 'https://evil.example/sites/x', listId: LIST_ID }]) {
      expect(isValidListManifestEntry(bad), JSON.stringify(bad)).toBe(false);
    }
    expect(compileListManifestEntry({ ...source, live: { ...source.live!, webUrl: 'javascript:alert(1)' } })).toBeNull();
    expect(maskListLive(WEB, LIST_ID)).toBe('con***.sharepoint.com/…/1111…');
    const html = renderPage(project([table]), undefined, undefined, { listLive: true }).replace(`"listId":"${LIST_ID}"`, '"listId":"x"');
    expect(validateHtml(html, { profile: 'interactive-safe' }).some((i) => i.code === 'manifest-invalid')).toBe(true);
  });

  it('exports no unused field names and no row; the config carries only the needed fields', async () => {
    const html = renderPage(project([table, kpi]), undefined, undefined, { listLive: true });
    for (const leak of ['Author', 'Editor', '_ComplianceTag', 'GUID', 'Alex Example', 'Synthetic item', 'SyntheticCol13']) expect(html, leak).not.toContain(leak);
  });

  it('is blocked unless the experimental build flag, the acknowledgement and Interactive Safe allow it (no tenant-test flag)', async () => {
    const codes = (o: Parameters<typeof validateProject>[1], p = project([table])) => validateProject(p, o).filter((i) => i.severity === 'error').map((i) => i.code);
    expect(codes({})).toContain('data-live-disabled');
    expect(codes({ listLiveEnabled: true })).toEqual([]);
    expect(codes({ listLiveEnabled: true }, project([table], [{ ...source, live: { ...source.live!, acknowledgedExperimental: false } }]))).toContain('list-live-unacknowledged');
    const staticP = project([table]);
    expect(codes({ listLiveEnabled: true }, { ...staticP, page: { ...staticP.page, exportProfile: 'static-safe' } })).toContain('list-live-needs-interactive');
    const warnings = validateProject(project([table]), { listLiveEnabled: true }).map((i) => i.message).join('\n');
    expect(warnings).toContain("SharePoint's HTML Page host may deliver additional readable list fields to the page runtime. Studio uses only the fields selected for this component.");
    expect(warnings).toContain('List records are loaded by SharePoint when the page opens. Studio does not embed list rows in the HTML file.');
    expect(warnings).toContain('Studio has observed List LiveData only on a small test list.');
  });

  it('persists the live configuration but never rows; invalid identifiers are refused at load', async () => {
    const p = project([table]);
    const text = JSON.stringify(p);
    expect(parseProject(JSON.parse(text)).ok).toBe(true);
    expect(text).not.toMatch(/Alex Example|Synthetic item/);
    const bad = { ...p, page: { ...p.page, dataSources: [{ ...source, live: { ...source.live, webUrl: 'https://evil.example/x' } }] } };
    expect(parseProject(JSON.parse(JSON.stringify(bad))).ok).toBe(false);
  });

  it('the generated runtime is current (rebuilt from the TypeScript entry)', async () => {
    const built = await buildListRuntime();
    expect(readFileSync('src/core/livedata/list/runtime.generated.ts', 'utf8').replace(/\r\n/g, '\n')).toBe(generatedListRuntimeModule(built));
  }, 60_000);
});

describe('List LiveData runtime in a page (jsdom, synthetic __LD_RESULTS__)', () => {
  it('renders Table, KPI and Cards from projected rows only, matching the editor view models (parity)', async () => {
    const { doc, fetches } = await run(renderPage(project([table, kpi, cards]), undefined, undefined, { listLive: true }), ok);
    const t = doc.querySelector('[data-sphs-list-live="table"]')!;
    expect(t.getAttribute('data-sphs-state')).toBe('LIVE');
    // editor-side expectation from the same fixture through the TS pipeline
    const proj = projectListLiveData(LIST_FX.result, ['Title', 'SyntheticCol12'], LIST_SCHEMA);
    if (!proj.ok) throw new Error('fixture');
    const ctx = { target: 'export' as const, previews: {}, connected: [], live: { live1: { records: proj.value.records, deliveredRows: 23, loadedAt: 'x' } } };
    const tvm = tableViewModel(table, resolveData(table, [source], ctx));
    const rows = [...t.querySelectorAll('tbody tr')].map((r) => [...r.querySelectorAll('td')].map((d) => d.textContent));
    expect(rows).toEqual(tvm.rows);
    expect(t.querySelector('caption')?.textContent).toBe('Items');
    expect(t.querySelector('th[aria-sort="ascending"]')?.textContent).toBe('Title');
    const k = doc.querySelector('[data-sphs-list-live="kpi"]')!;
    const kProj = projectListLiveData(LIST_FX.result, ['SyntheticCol12'], LIST_SCHEMA);
    if (!kProj.ok) throw new Error('fixture');
    const kvm = kpiViewModel(kpi, resolveData(kpi, [source], { ...ctx, live: { live1: { records: kProj.value.records, deliveredRows: 23, loadedAt: 'x' } } }));
    expect(k.querySelector('.sphs-kpi__value')?.textContent).toBe(kvm.value);
    expect(k.textContent).toContain('Calculated from the LiveData rows SharePoint currently delivered to you (23 rows).');
    expect(doc.querySelectorAll('[data-sphs-list-live="cards"] li')).toHaveLength(12);
    const text = doc.body.textContent ?? '';
    for (const leak of ['Alex Example', '00000000-0000-4000', '2026-01-0']) expect(text, leak).not.toContain(leak);
    expect(doc.querySelector('.sphs-list-live__meta')?.textContent).toMatch(/^Loaded from SharePoint at /);
    expect(fetches).toBe(0);
  });

  it('D-055: a live KPI shows its icon, badge and target progress as text, matching the editor view model', async () => {
    const rich: DataKpiComponent = { ...kpi, icon: 'target', badge: 'Live', target: { value: 20, label: 'goal' } };
    const html = renderPage(project([rich]), undefined, undefined, { listLive: true });
    expect(html).toContain('sphs-kpi--rich');
    const { doc, fetches } = await run(html, ok);
    const k = doc.querySelector('[data-sphs-list-live="kpi"]')!;
    expect(k.getAttribute('data-sphs-state')).toBe('LIVE');
    const kProj = projectListLiveData(LIST_FX.result, ['SyntheticCol12'], LIST_SCHEMA);
    if (!kProj.ok) throw new Error('fixture');
    const kvm = kpiViewModel(rich, resolveData(rich, [source], { target: 'export', previews: {}, connected: [], live: { live1: { records: kProj.value.records, deliveredRows: 23, loadedAt: 'x' } } }));
    expect(kvm.progressText).toMatch(/% of goal$/);
    expect(k.querySelector('.sphs-kpi__badge')?.textContent).toBe('Live');
    expect(k.querySelector('.sphs-kpi__icon svg')).not.toBeNull();
    expect(k.querySelector('.sphs-kpi__progress-text')?.textContent).toBe(kvm.progressText);
    const step = Math.round(Math.min(100, kvm.progress!) / 5) * 5;
    expect(k.querySelector(`.sphs-kpi__fill.sphs-p-${step}`)).not.toBeNull();
    expect(k.querySelector('.sphs-kpi__bar')?.getAttribute('aria-hidden')).toBe('true');
    expect(fetches).toBe(0);
  });

  it('every failure is a state of its own; one failing component does not affect another', async () => {
    const other: DataSource = { ...source, id: 'live2', live: { ...source.live!, listId: '22222222-2222-4333-8444-555555555555' } };
    const t2: DataTableComponent = { ...table, id: 't2', caption: 'Other', binding: { ...table.binding, dataSourceId: 'live2' } };
    const key2 = listSpItemUrl(WEB, other.live!.listId);
    const state = async (results: unknown, comps: DataComponent[] = [table, t2], ds: DataSource[] = [source, other]) => {
      const { doc } = await run(renderPage(project(comps, ds), undefined, undefined, { listLive: true }), results);
      return [...doc.querySelectorAll('[data-sphs-list-live]')].map((s) => [s.getAttribute('data-sphs-state'), s.querySelector('.sphs-list-live__body')?.textContent]);
    };
    const s1 = (await state({ ...ok, [key2]: { error: 'Access denied for alex@contoso.com', errorCode: 'accessDenied' } }));
    expect(s1[0]![0]).toBe('LIVE');
    expect(s1[1]).toEqual(['HOST_ACCESS_DENIED', 'SharePoint did not deliver this list to you. You may not have access to the list.']);
    expect(JSON.stringify(s1)).not.toContain('alex@');
    expect((await state(undefined))[0]![0]).toBe('NO_PREFETCH');
    expect((await state(undefined))[0]![1]).toContain('Live data is unavailable in the SharePoint editor');
    expect((await state({ [KEY]: withContent('{"headers":') }))[0]![0]).toBe('MALFORMED_DATA');
    expect((await state({ [KEY]: { ...LIST_FX.result, format: 'xlsx-sheets' } }))[0]![0]).toBe('UNSUPPORTED_FORMAT');
    expect((await state({ [KEY]: withContent({ headers: ['ID', 'Title'], rows: [['1', 'a']] }) }))[0]![0]).toBe('FIELD_MISSING');
    expect((await state({ [KEY]: { ...LIST_FX.result, errorCode: 'throttled' } }))[0]![0]).toBe('HOST_ERROR');
  });

  it('a live component has no data fallback: a snapshot is neither exported nor shown (ZERO_DATA_AT_REST)', async () => {
    const snap: DataTableComponent = { ...table, binding: { ...table.binding, snapshot: { takenAt: '2026-11-01T10:00:00.000Z', confirmedAt: '2026-11-01T10:00:00.000Z', fields: ['Title', 'SyntheticCol12'], rows: [{ id: '1', values: { Title: 'Snapshot row', SyntheticCol12: 'Open' } }], partial: false, filtersKey: '[]' } } };
    const html = renderPage(project([snap]), undefined, undefined, { listLive: true });
    expect(html).not.toContain('Snapshot row');
    const { doc } = await run(html, undefined);
    const s = doc.querySelector('[data-sphs-list-live]')!;
    expect(s.getAttribute('data-sphs-state')).toBe('NO_PREFETCH');
    expect(s.textContent).not.toContain('Snapshot row');
    expect(s.textContent).not.toContain('Loaded from SharePoint');
  });

  it('Refresh posts only the fixed observed message, with a cooldown; hostile values stay text', async () => {
    const hostile = withContent({ headers: ['ID', 'Title', 'SyntheticCol12'], rows: [['1', '<img src=x onerror=alert(1)>', 'Open']] });
    const { doc, posted } = await run(renderPage(project([table]), undefined, undefined, { listLive: true }), { [KEY]: hostile });
    const btn = doc.querySelector<HTMLButtonElement>('.sphs-list-live__refresh')!;
    expect(btn.hidden).toBe(false);
    btn.click();
    btn.click();
    expect(posted).toEqual([{ type: 'ka-html-viewer-refresh' }]);
    expect(doc.querySelector('img')).toBeNull();
    expect(doc.querySelector('tbody td')?.textContent).toBe('<img src=x onerror=alert(1)>');
  });

  it('type warnings are shown as a state with generic text, never values', async () => {
    const t: DataTableComponent = { ...table, binding: { ...table.binding, fields: ['Title', 'SyntheticCol13'] } };
    const { doc } = await run(renderPage(project([t]), undefined, undefined, { listLive: true }), { [KEY]: withContent({ headers: ['ID', 'Title', 'SyntheticCol13'], rows: [['1', 'a', '1,5']] }) });
    const s = doc.querySelector('[data-sphs-list-live]')!;
    expect(s.getAttribute('data-sphs-state')).toBe('TYPE_WARNING');
    expect(s.querySelector('.sphs-list-live__meta')?.textContent).toContain('shown as text');
  });
});

describe('Interactive table (live, Interactive Safe)', () => {
  const it2: DataTableComponent = { ...table, interactive: { search: true, sortable: true, pageSize: 10 } };
  it('pure state: search over projected columns only, sort, pages, bounded search text', async () => {
    const { interactiveTableState } = await import('../src/core/data/interactiveTable');
    const proj = projectListLiveData(LIST_FX.result, ['Title', 'SyntheticCol12'], LIST_SCHEMA);
    if (!proj.ok) throw new Error('fixture');
    const fields = proj.value.fields;
    const all = interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: '', page: 1, pageSize: 10 });
    expect(all).toMatchObject({ total: 23, matched: 23, pageCount: 3, page: 1, firstShown: 1, lastShown: 10 });
    expect(all.rows).toHaveLength(10);
    const last = interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: '', page: 99, pageSize: 10 });
    expect(last).toMatchObject({ page: 3, firstShown: 21, lastShown: 23 });
    const open = interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: 'OPEN', page: 1, pageSize: 25 });
    expect(open.matched).toBe(proj.value.records.filter((r) => r.values.SyntheticCol12 === 'Open').length);
    // a value of an unprojected field can never be found
    expect(interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: 'Alex Example', page: 1, pageSize: 25 }).matched).toBe(0);
    const desc = interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: '', sort: { field: 'Title', direction: 'desc' }, page: 1, pageSize: 25 });
    expect(desc.columns[0]!.sort).toBe('descending');
    expect(desc.rows[0]![0]! > desc.rows[1]![0]!).toBe(true);
    expect(interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: '', sort: { field: 'Author', direction: 'asc' }, page: 1, pageSize: 25 }).columns.some((c) => c.sort)).toBe(false);
    expect(interactiveTableState(proj.value.records, fields, LIST_SCHEMA, { search: 'x'.repeat(5000), page: 1, pageSize: 25 }).matched).toBe(0);
  });

  it('runtime: search, sort buttons with aria-sort, pager and live status, all as text', async () => {
    const { doc } = await run(renderPage(project([it2]), undefined, undefined, { listLive: true }), ok);
    const s = doc.querySelector('[data-sphs-list-live]')!;
    expect(s.querySelectorAll('tbody tr')).toHaveLength(10);
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toBe('LiveData: Showing 1–10 of 23 rows. Page 1 of 3. Sorted by Title, ascending.');
    const next = [...s.querySelectorAll('button')].find((b) => b.textContent === 'Next page') as HTMLButtonElement;
    next.click();
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toContain('Page 2 of 3');
    const input = s.querySelector('input[type="search"]') as HTMLInputElement;
    expect(input.closest('label')?.textContent).toContain('Search Items');
    input.value = 'synthetic item 1';
    input.dispatchEvent(new (doc.defaultView as Window & typeof globalThis).Event('input'));
    await new Promise((r) => setTimeout(r, 260)); // search is debounced
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toMatch(/matching rows \(23 in total\)/);
    const sortBtn = s.querySelector('th button.sphs-itable__sort') as HTMLButtonElement;
    sortBtn.click(); // the initial sort is Title ascending: one click reverses it
    expect(s.querySelector('th[aria-sort]')?.getAttribute('aria-sort')).toBe('descending');
    input.value = '<img src=x onerror=alert(1)>';
    input.dispatchEvent(new (doc.defaultView as Window & typeof globalThis).Event('input'));
    await new Promise((r) => setTimeout(r, 260)); // search is debounced
    expect(s.querySelector('img')).toBeNull();
    expect(s.querySelector('tbody td')?.textContent).toBe('No rows match the search.');
    // clear search restores every row and returns focus to the search box
    const clear = [...s.querySelectorAll('button')].find((b) => b.textContent === 'Clear search') as HTMLButtonElement;
    expect(clear.disabled).toBe(false);
    clear.click();
    expect(input.value).toBe('');
    expect(clear.disabled).toBe(true);
    expect(doc.activeElement).toBe(input);
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toContain('of 23 rows');
  });

  it('runtime: first and last page buttons in a labelled pager group', async () => {
    const { doc } = await run(renderPage(project([it2]), undefined, undefined, { listLive: true }), ok);
    const s = doc.querySelector('[data-sphs-list-live]')!;
    const btn = (t: string) => [...s.querySelectorAll('button')].find((b) => b.textContent === t) as HTMLButtonElement;
    expect(s.querySelector('[role="group"].sphs-itable__pager')?.getAttribute('aria-label')).toBe('Items pages');
    expect(btn('First page').disabled).toBe(true);
    btn('Last page').click();
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toContain('Page 3 of 3');
    expect(btn('Last page').disabled).toBe(true);
    expect(btn('Next page').disabled).toBe(true);
    btn('First page').click();
    expect(s.querySelector('[role="status"].sphs-data-note')?.textContent).toContain('Page 1 of 3');
  });

  it('interactive tables are refused outside live mode', () => {
    const snapT: DataTableComponent = { ...it2, binding: { ...it2.binding, mode: 'snapshot' } };
    expect(validateProject(project([snapT]), { listLiveEnabled: true }).some((i) => i.code === 'table-interactive-needs-live')).toBe(true);
  });
});

describe('audit regressions (List LiveData provider audit)', () => {
  it('H1: the exposure notice is shown: projection limits display, not delivery', () => {
    const msgs = validateProject(project([table]), { listLiveEnabled: true }).map((i) => i.message).join('\n');
    expect(msgs).toContain('Use Live SharePoint List only when everyone who can view this page is permitted to read the source list. SharePoint may deliver additional readable list fields to the page runtime even when components display only selected columns.');
  });

  it('H2 (superseded by ZERO_DATA_AT_REST): a live configuration carries no snapshot and no row', () => {
    const rows = Array.from({ length: 25 }, (_, i) => ({ id: String(i + 1), values: { Title: `Row ${i + 1}`, SyntheticCol12: i % 2 ? 'Open' : 'Done', SyntheticCol13: 900000 + i } }));
    const t: DataTableComponent = { ...table, maxRows: 5, binding: { ...table.binding, fields: ['Title'], sorts: [], filters: [{ field: 'SyntheticCol12', op: 'equals', value: 'Open' }], snapshot: { takenAt: '2026-11-01T10:00:00.000Z', confirmedAt: '2026-11-01T10:00:00.000Z', fields: ['Title', 'SyntheticCol12', 'SyntheticCol13'], rows, partial: false, filtersKey: JSON.stringify([{ field: 'SyntheticCol12', op: 'equals', value: 'Open' }]) } } };
    const html = renderPage(project([t]), undefined, undefined, { listLive: true });
    expect(html).not.toContain('9000');
    expect(html).not.toContain('Row 1&quot;');
    const cfg = JSON.parse(/data-sphs-cfg="([^"]*)"/.exec(html)![1]!.replace(/&quot;/g, '"').replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')) as { comp: DataTableComponent; fields: { internalName: string; id: string }[] };
    expect(cfg.comp.binding.snapshot).toBeUndefined();
    expect(html).not.toContain('Row 1');
    expect(cfg.comp.binding.filters).toEqual([{ field: 'SyntheticCol12', op: 'equals', value: 'Open' }]); // CONFIGURATION_VALUE, allowed
    expect(cfg.fields.every((f) => f.id === f.internalName)).toBe(true); // L1: no field GUIDs or native schema
  });

  it('H3: a live component may only use columns selected for reading in the data source', () => {
    const t: DataTableComponent = { ...table, binding: { ...table.binding, fields: ['Title', 'Author'] } };
    const issues = validateProject(project([t]), { listLiveEnabled: true });
    expect(issues.some((i) => i.code === 'list-live-field-not-approved' && i.severity === 'error')).toBe(true);
    const html = renderPage(project([t]), undefined, undefined, { listLive: true });
    expect(html).not.toContain('data-sphs-list-live="table"');
    expect(html).not.toContain('ka-livedata-manifest');
    const approved = { ...source, fieldSettings: { ...source.fieldSettings, Author: { include: true } } };
    const w = validateProject(project([t], [approved]), { listLiveEnabled: true });
    expect(w.some((i) => i.code === 'list-live-sensitive-field' && i.severity === 'warning')).toBe(true);
  });

  it('M2: without the build flag renderPage emits no List LiveData manifest or runtime', () => {
    const html = renderPage(project([table]));
    expect(html).not.toContain('ka-livedata-manifest');
    expect(html).not.toContain(LIST_RUNTIME_SOURCE.slice(0, 200));
  });

  it('M4: locale-formatted dates are never parsed, and KPIs say how many values were excluded', async () => {
    const { applyFilters } = await import('../src/core/data/transform');
    const sch = { ...LIST_SCHEMA, fields: [...LIST_SCHEMA.fields, { ...LIST_SCHEMA.fields[0]!, internalName: 'When', displayName: 'When', type: 'date' as const }] };
    const recs = [{ id: '1', values: { When: '03/04/2026' } }, { id: '2', values: { When: '2026-04-03' } }];
    expect(applyFilters(recs, sch, [{ field: 'When', op: 'after', value: '2026-01-01' }]).map((r) => r.id)).toEqual(['2']);
    const k: DataKpiComponent = { ...kpi, calc: { fn: 'sum', field: 'SyntheticCol13' }, binding: { ...kpi.binding, filters: [], fields: ['SyntheticCol13'] } };
    const { doc } = await run(renderPage(project([k]), undefined, undefined, { listLive: true }), { [KEY]: withContent({ headers: ['ID', 'SyntheticCol13'], rows: [['1', '5'], ['2', '1,5'], ['3', '7']] }) });
    expect(doc.querySelector('.sphs-kpi__value')?.textContent).toBe('12');
    expect(doc.querySelector('[data-sphs-list-live]')?.textContent).toContain('1 value could not be read as numbers and was excluded.');
  });

  it('L5: each manifest entry kind needs its own runtime; duplicate list entries are refused', () => {
    const html = renderPage(project([table]), undefined, undefined, { listLive: true });
    const noRuntime = html.replace(`<script>\n${LIST_RUNTIME_SOURCE}\n</script>`, '');
    expect(validateHtml(noRuntime, { profile: 'interactive-safe' }).some((i) => i.code === 'list-manifest-without-runtime' || i.code === 'manifest-without-runtime')).toBe(true);
    const entry = JSON.stringify({ kind: 'list', spItemUrl: KEY, webUrl: WEB, listId: LIST_ID });
    const dup = html.replace(`[${entry}]`, `[${entry},${entry}]`);
    expect(validateHtml(dup, { profile: 'interactive-safe' }).some((i) => i.code === 'manifest-invalid')).toBe(true);
  });
});

describe('audit M1: the validator checks each live list configuration', () => {
  it('a placeholder pointing elsewhere or asking for extra fields is refused', () => {
    const html = renderPage(project([table]), undefined, undefined, { listLive: true });
    expect(validateHtml(html, { profile: 'interactive-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    const extra = html.replace('&quot;fields&quot;:[', '&quot;fields&quot;:[{&quot;internalName&quot;:&quot;Author&quot;},');
    expect(validateHtml(extra, { profile: 'interactive-safe' }).some((i) => i.code === 'list-live-config-invalid')).toBe(true);
    const repointed = html.replace('&quot;src&quot;:0', '&quot;src&quot;:5');
    expect(validateHtml(repointed, { profile: 'interactive-safe' }).some((i) => i.code === 'list-live-config-invalid')).toBe(true);
  });
});

describe('audit M6: denial never looks like an empty list', () => {
  const st = async (res: unknown, comps: DataComponent[] = [table, kpi]) => {
    const { doc } = await run(renderPage(project(comps), undefined, undefined, { listLive: true }), res);
    return [...doc.querySelectorAll('[data-sphs-list-live]')].map((s) => [s.getAttribute('data-sphs-state'), s.querySelector('.sphs-list-live__body')?.textContent]);
  };
  it('a "rows" result without readable content (observed for a viewer without list access) is NOT_DELIVERED, not empty', async () => {
    for (const res of [{ [KEY]: { spItemUrl: KEY, format: 'rows', content: null } }, { [KEY]: { spItemUrl: KEY, format: 'rows' } }, { [KEY]: withContent({ headers: [], rows: [] }) }]) {
      const s = await st(res);
      for (const [state, text] of s) {
        expect(state).toBe('NOT_DELIVERED');
        expect(text).toContain('You may not have access to the list');
        expect(text).not.toMatch(/No rows to show|^0$/);
      }
    }
  });
  it('headers with zero rows is NO_ROWS_DELIVERED: the KPI does not claim 0 and the table does not claim the list is empty', async () => {
    const s = await st({ [KEY]: withContent({ headers: ['ID', 'Title', 'SyntheticCol12'], rows: [] }) });
    for (const [state, text] of s) {
      expect(state).toBe('NO_ROWS_DELIVERED');
      expect(text).toBe('SharePoint delivered no list rows. The list may be empty, or you may not have access to it.');
    }
  });
});

describe('feature gating after L2-PERM (temporary tenant-test gate removed)', () => {
  it('default build: no List LiveData export (no manifest, no runtime, validation error)', () => {
    const html = renderPage(project([table]));
    expect(html).not.toContain('ka-livedata-manifest');
    expect(html).not.toContain('data-sphs-list-live=');
    expect(validateProject(project([table]), {}).some((i) => i.code === 'data-live-disabled' && i.severity === 'error')).toBe(true);
  });
  it('experimental build: export available after acknowledgement and validation, with no extra flag', () => {
    const html = renderPage(project([table]), undefined, undefined, { listLive: true });
    expect(html).toContain('ka-livedata-manifest');
    expect(validateHtml(html, { profile: 'interactive-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateProject(project([table]), { listLiveEnabled: true }).filter((i) => i.severity === 'error')).toEqual([]);
    const unack = validateProject(project([table], [{ ...source, live: { ...source.live!, acknowledgedExperimental: false } }]), { listLiveEnabled: true }).find((i) => i.code === 'list-live-unacknowledged');
    expect(unack?.message).toContain('Everyone who can view this page should also be permitted to read the source SharePoint list.');
  });
  it('no source, test, script or e2e file still depends on the removed tenant-test flag', async () => {
    const { execFileSync } = await import('node:child_process');
    const files = execFileSync('git', ['ls-files', 'src', 'scripts', 'e2e', 'tests', 'package.json', 'playwright.config.ts', 'vite.config.ts'], { encoding: 'utf8' }).split('\n').filter(Boolean).filter((f) => f !== 'tests/livedata-list-runtime.test.ts');
    const bad = files.filter((f) => /LIST_LIVE_TENANT_TEST|listLivePermissionTest|LIST_LIVE_PERMISSION_TEST|list-live-permission-gate/.test(readFileSync(f, 'utf8')));
    expect(bad).toEqual([]);
  });
});
