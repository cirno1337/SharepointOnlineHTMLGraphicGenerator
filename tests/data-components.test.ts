import { describe, expect, it } from 'vitest';
import { DataBindingSchema, FILTER_OPS, filterValueFor, isCalcValid, validAggregations, validFilterOps, type DataCardsComponent, type DataComponent, type DataKpiComponent, type DataTableComponent } from '../src/core/data/binding';
import { draftCards, draftFromSuggestion, draftKpi, draftTable } from '../src/core/data/drafts';
import { buildSnapshot, SNAPSHOT_CONSENT, snapshotSummary } from '../src/core/data/snapshot';
import { createDataSource, includedFields } from '../src/core/data/source';
import { suggest } from '../src/core/data/suggest';
import { cardsViewModel, formatValue, kpiViewModel, resolveData, tableViewModel, type DataContext, type PreviewSample } from '../src/core/data/viewModel';
import { exportContext, renderPage } from '../src/core/export/render';
import { emptyProject, parseProject, type Project } from '../src/core/project';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { DATA_LIVE_DISABLED_ERROR, DATA_PREVIEW_EXPORT_ERROR, validateHtml, validateProject } from '../src/core/validate';
import { FIXTURE_LIST_ID, fixtureItems, fixtureNativeSchema } from './dataFixtures';

const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'edge', now: () => '2026-11-27T00:00:00.000Z' });
const created = createDataSource({ id: 'src1', schema, connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'Projects', listTitle: 'Issues', listId: FIXTURE_LIST_ID });
// every visible column ticked, as a user who wants to build components from them would have it
const source = { ...created, fieldSettings: Object.fromEntries(schema.fields.map((f) => [f.internalName, { include: !f.system && f.type !== 'attachments' }])) };
const inc = includedFields(source);
const rows = normalizeItems(fixtureItems(60).slice(0, 25), schema, inc, 25).records;
const sample: PreviewSample = { rows, partial: true, at: '2026-11-27T00:00:00.000Z' };
const ctx = (over: Partial<DataContext> = {}): DataContext => ({ target: 'editor', previews: { src1: sample }, connected: ['src1'], ...over });

function projectWith(c: DataComponent, ds = [source]): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, dataSources: ds, components: [...p.page.components, c] } };
}
const table = (over: Partial<DataTableComponent> = {}, b: Partial<DataTableComponent['binding']> = {}): DataTableComponent => ({ ...draftTable(source, ['Title', 'Status', 'Author', 'DueDate']), ...over, binding: { ...draftTable(source, ['Title', 'Status', 'Author', 'DueDate']).binding, ...b } });
const kpi = (calc: DataKpiComponent['calc'], b: Partial<DataKpiComponent['binding']> = {}): DataKpiComponent => ({ ...draftKpi(source, []), label: 'K', calc, binding: { ...draftKpi(source, []).binding, ...b } });

describe('binding model and persistence', () => {
  it('round-trips through the project schema and contains no sample rows or person names', () => {
    const p = projectWith(table());
    const text = JSON.stringify(p);
    const r = parseProject(JSON.parse(text));
    expect(r.ok).toBe(true);
    expect(text).not.toMatch(/Issue 1\b|Alex Example|alex@example|Sam Sample/);
    expect(text).toContain('"dataSourceId":"src1"');
    expect(text).not.toContain('"snapshot"');
    expect(r.ok && r.project.page.components.at(-1)).toMatchObject({ type: 'dataTable', binding: { mode: 'design-preview', filters: [], sorts: [] } });
  });

  it('rejects prototype keys, too many rows/cards, unknown operators and unknown modes', () => {
    const base = table();
    const bad = (o: unknown) => parseProject({ ...projectWith(base), page: { ...projectWith(base).page, components: [o] } }).ok;
    expect(bad(base)).toBe(true);
    expect(bad({ ...base, binding: { ...base.binding, fields: ['__proto__'] } })).toBe(false);
    expect(bad({ ...base, maxRows: 26 })).toBe(false);
    expect(bad({ ...base, binding: { ...base.binding, mode: 'sql' } })).toBe(false);
    expect(bad({ ...base, binding: { ...base.binding, filters: [{ field: 'Title', op: 'regex', value: '.*' }] } })).toBe(false);
    expect(bad({ ...draftCards(source, ['Title']), maxCards: 13 })).toBe(false);
    expect(DataBindingSchema.safeParse({ dataSourceId: 'x', fields: [], snapshot: { takenAt: 't', confirmedAt: 't', fields: [], rows: Array.from({ length: 26 }, () => ({ id: '1', values: {} })), partial: false } }).success).toBe(false);
  });

  it('offers only valid aggregations and operators for each column type', () => {
    expect(validAggregations({ type: 'text' })).toEqual(['count', 'count-non-empty', 'distinct-count']);
    expect(validAggregations({ type: 'choice' })).toEqual(['count', 'count-non-empty', 'distinct-count']);
    expect(validAggregations({ type: 'number' })).toEqual(['count', 'count-non-empty', 'sum', 'average', 'min', 'max']);
    expect(validAggregations({ type: 'currency' })).toContain('sum');
    expect(validAggregations({ type: 'date' })).toEqual(['count', 'count-non-empty', 'min', 'max']);
    expect(validAggregations({ type: 'person' })).toEqual(['count', 'count-non-empty', 'distinct-count']);
    expect(validAggregations({ type: 'boolean' })).toEqual(['count', 'count-non-empty']);
    expect(validAggregations({ type: 'attachments' })).toEqual(['count']);
    expect(isCalcValid('sum', { type: 'text' })).toBe(false);
    expect(isCalcValid('count', undefined)).toBe(true);
    expect(isCalcValid('sum', undefined)).toBe(false);
    expect(validFilterOps('number')).toEqual(['equals', 'not-equals', 'gt', 'lt', 'is-blank', 'is-not-blank']);
    expect(validFilterOps('date')).toContain('before');
    expect(validFilterOps('text')).not.toContain('gt');
    expect(validFilterOps('attachments')).toEqual(['is-blank', 'is-not-blank']);
    for (const t of ['text', 'number', 'date', 'boolean', 'choice', 'person', 'multi-choice'] as const) for (const o of validFilterOps(t)) expect(FILTER_OPS).toContain(o);
    expect(filterValueFor('number', 'abc')).toBeUndefined();
    expect(filterValueFor('number', '12')).toBe(12);
    expect(filterValueFor('boolean', 'true')).toBe(true);
  });
});

describe('table, KPI and cards through the shared transforms', () => {
  it('filters, sorts and limits table rows and formats by type', () => {
    const c = table({ maxRows: 3 }, { filters: [{ field: 'Status', op: 'equals', value: 'Active' }], sorts: [{ field: 'Title', direction: 'desc' }] });
    const vm = tableViewModel(c, resolveData(c, [source], ctx()));
    expect(vm.state).toBe('ready');
    expect(vm.total).toBe(6); // 25 rows, every 4th is Active
    expect(vm.rows).toHaveLength(3);
    expect(vm.rows[0]![0]).toBe('Issue 6'); // string sort, descending: Issue 6 > Issue 22 ...
    expect(vm.columns.map((x) => x.header)).toEqual(['Title', 'Status', 'Due date', 'Created By']); // schema order
    expect(vm.columns[0]!.sort).toBe('descending');
    expect(vm.rows[0]![3]).toBe('Alex Example');
    expect(vm.rows[0]![2]).toMatch(/^\d{4}-\d{2}-\d{2}$/);
    expect(vm.note).toContain('showing 3 of 6');
    expect(vm.note).toContain('a sample of a larger list');
  });

  it('calculates KPIs: count, count non-empty, sum, average, min, max, distinct, with filters', () => {
    const r = (calc: DataKpiComponent['calc'], b: Partial<DataKpiComponent['binding']> = {}) => {
      const c = kpi(calc, b);
      return kpiViewModel(c, resolveData(c, [source], ctx()));
    };
    expect(r({ fn: 'count' }).value).toBe('25');
    expect(r({ fn: 'count' }, { filters: [{ field: 'Status', op: 'equals', value: 'Active' }] }).value).toBe('6');
    expect(r({ fn: 'count' }, { filters: [{ field: 'Status', op: 'not-equals', value: 'Active' }] }).value).toBe('19');
    expect(r({ fn: 'count' }, { filters: [{ field: 'Title', op: 'contains', value: 'issue 1' }] }).value).toBe('11'); // 1, 10..19
    expect(r({ fn: 'count' }, { filters: [{ field: 'Notes', op: 'is-not-blank' }] }).value).toBe('25');
    expect(r({ fn: 'count' }, { filters: [{ field: 'Priority', op: 'gt', value: 3 }] }).value).toBe('10');
    expect(r({ fn: 'count' }, { filters: [{ field: 'DueDate', op: 'after', value: '2026-06-30' }] }).value).toMatch(/^\d+$/);
    expect(r({ fn: 'count-non-empty', field: 'Title' }).value).toBe('25');
    expect(r({ fn: 'sum', field: 'Budget' }).value).toBe('25,300.00'); // 25 * 1000 + (0..24)
    expect(r({ fn: 'average', field: 'Budget' }).value).toBe('1,012.00');
    expect(r({ fn: 'min', field: 'Budget' }).value).toBe('1,000.00');
    expect(r({ fn: 'max', field: 'Budget' }).value).toBe('1,024.00');
    expect(r({ fn: 'distinct-count', field: 'Status' }).value).toBe('4');
    expect(r({ fn: 'distinct-count', field: 'Author' }).value).toBe('1');
    expect(r({ fn: 'min', field: 'DueDate' }).value).toBe('2026-01-15');
    expect(r({ fn: 'max', field: 'DueDate' }).value).toBe('2026-12-15');
    expect(r({ fn: 'count' }).description).toContain('Based on a preview of 25 rows (a sample, not the whole list)');
    expect(r({ fn: 'count' }, { filters: [{ field: 'Status', op: 'equals', value: 'Active' }] }).description).toContain('where Status equals Active');
    // no matching rows: a count is 0, a sum is the empty text
    const none = [{ field: 'Status', op: 'equals' as const, value: 'Nope' }];
    expect(r({ fn: 'count' }, { filters: none }).value).toBe('0');
    expect(r({ fn: 'sum', field: 'Budget' }, { filters: none }).value).toBe('No value');
  });

  it('never shows NaN or Infinity and survives numeric edge cases', () => {
    const num = schema.fields.find((f) => f.internalName === 'Budget')!;
    expect(formatValue(num, Infinity)).toBe('');
    expect(formatValue(num, NaN)).toBe('');
    expect(formatValue(num, 'abc')).toBe('abc');
    expect(formatValue(num, 1e21)).not.toMatch(/NaN|Infinity/);
    const huge: PreviewSample = { rows: [{ id: '1', values: { Budget: 1.7e308 } }, { id: '2', values: { Budget: 1.7e308 } }, { id: '3', values: { Budget: 'x' } }], partial: false, at: 'x' };
    const c = kpi({ fn: 'sum', field: 'Budget' });
    const v = kpiViewModel(c, resolveData(c, [source], ctx({ previews: { src1: huge } })));
    expect(v.value).not.toMatch(/NaN|Infinity/);
    expect(v.value).toBe('No value');
    const avg = kpi({ fn: 'average', field: 'Budget' });
    expect(kpiViewModel(avg, resolveData(avg, [source], ctx({ previews: { src1: { ...huge, rows: [] } } }))).value).toBe('No value');
  });

  it('maps card fields, caps the card count and shows the status text', () => {
    const c: DataCardsComponent = { ...draftCards(source, ['Title', 'Status', 'Author']), maxCards: 4 };
    expect(c).toMatchObject({ titleField: 'Title', statusField: 'Status', metaField: 'Author' });
    const vm = cardsViewModel(c, resolveData(c, [source], ctx()));
    expect(vm.cards).toHaveLength(4);
    expect(vm.cards[0]).toMatchObject({ title: 'Issue 1', status: 'New', meta: 'Alex Example' });
    expect(vm.cards[1]!.accent).toBe(1);
    expect(vm.total).toBe(25);
    const html = renderPage(projectWith(c), undefined, ctx());
    expect(html).toContain('<li class="sphs-card sphs-accent-0">');
    expect(html).toContain('<span class="sphs-card__status">');
    expect(html).toContain('role="list"');
    expect(html.match(/class="sphs-card /g)).toHaveLength(4);
    expect(DataBindingSchema.safeParse(c.binding).success).toBe(true);
  });

  it('draws columns, filters and sorts only from schema fields', () => {
    const c = table({}, { filters: [{ field: 'Nope', op: 'equals', value: 'x' }] });
    expect(resolveData(c, [source], ctx()).state).toBe('missing-field');
  });
});

describe('rendering is plain text for hostile values', () => {
  const HOSTILE = ['<script>alert(1)</script>', '<img src=x onerror=alert(1)>', 'javascript:alert(1)', "$& $' $` $1", 'a b c\u0085d', 'x'.repeat(5000), '"><svg onload=1>', '&lt;b&gt;'];
  const hostileSample: PreviewSample = {
    rows: HOSTILE.map((v, i) => ({ id: String(i), values: { Title: v, Status: v.slice(0, 40), Author: v, Notes: v } })),
    partial: false,
    at: 'x',
  };

  it('escapes every value in table, KPI and cards (no markup, no link, no script)', () => {
    const t = table({ caption: '<b>cap</b>' });
    const k = kpi({ fn: 'count' });
    const c: DataCardsComponent = { ...draftCards(source, ['Title', 'Status', 'Author']), bodyField: 'Notes', caption: '$&<i>' };
    for (const comp of [t, k, c]) {
      const html = renderPage(projectWith(comp), undefined, ctx({ previews: { src1: hostileSample } }));
      const body = html.slice(html.indexOf('<main>'));
      expect(body).not.toMatch(/<script|<img|<svg|<b>|<i>|<a\s/i);
      expect(body).not.toContain('href=');
      expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    }
    const html = renderPage(projectWith(t), undefined, ctx({ previews: { src1: hostileSample } }));
    expect(html).toContain('&lt;script&gt;alert(1)&lt;/script&gt;');
    expect(html).toContain('$&amp; $&#39; $&#96; $1'); // replacement patterns stay literal
    expect(html).toContain('a b c\u0085d');
    expect(html).toContain('&amp;lt;b&amp;gt;'); // already-escaped text is escaped again, not decoded
    expect(html).not.toContain('x'.repeat(501)); // long values are cut visually and in the model
    expect(html).toContain('x'.repeat(500) + '…');
  });

  it('formats by type without inventing symbols or links', () => {
    const f = (n: string) => schema.fields.find((x) => x.internalName === n);
    expect(formatValue(f('Done'), true)).toBe('Yes');
    expect(formatValue(f('Done'), false)).toBe('No');
    expect(formatValue(f('Budget'), 1234.5)).toBe('1,234.50'); // currency: no symbol (locale unknown)
    expect(formatValue(f('Budget'), 1234.5, 'pl')).toMatch(/1\s?234,50/);
    expect(formatValue(f('DueDate'), '2026-03-02T00:00:00Z')).toBe('2026-03-02');
    expect(formatValue(f('Reviewed'), '2026-03-02T09:30:00Z')).toBe('2026-03-02 09:30 UTC');
    expect(formatValue(f('Reviewed'), 'not a date')).toBe('not a date');
    expect(formatValue(f('Tags'), ['A', 'C'])).toBe('A, C');
    expect(formatValue(f('Link'), 'https://example.com')).toBe('https://example.com');
    expect(formatValue(undefined, 5)).toBe('5');
    expect(formatValue(f('Title'), null)).toBe('');
  });
});

describe('states: nothing crashes and every state says what to do', () => {
  const t = table();
  const html = (p: Project, c: DataContext | undefined) => renderPage(p, undefined, c);
  it('no sample, expired sample, no connection, missing source', () => {
    expect(html(projectWith(t), ctx({ previews: {} }))).toContain('Load sample data to preview this component.');
    expect(html(projectWith(t), ctx({ previews: {}, connected: [] }))).toContain('Reconnect data source to preview.');
    expect(html(projectWith(t), ctx({ previews: { src1: 'expired' } }))).toContain('Preview data is no longer available.');
    expect(html(projectWith(t, []), ctx())).toContain('The data source for this component is not in the project.');
    expect(resolveData(t, [source], ctx({ previews: {} })).state).toBe('needs-sample');
  });

  it('empty sample, denied sample (no rows), filters that match nothing', () => {
    expect(html(projectWith(t), ctx({ previews: { src1: { rows: [], partial: false, at: 'x' } } }))).toContain('No rows to show.');
    const filtered = table({}, { filters: [{ field: 'Status', op: 'equals', value: 'Nope' }] });
    expect(html(projectWith(filtered), ctx())).toContain('No rows to show.');
    expect(html(projectWith({ ...draftCards(source, ['Title']), binding: { ...draftCards(source, ['Title']).binding, filters: [{ field: 'Status', op: 'equals', value: 'Nope' }] } }), ctx())).toContain('No items to show.');
  });

  it('a column removed from the schema, a changed column type and a column no longer selected', () => {
    const removed = { ...source, schema: { ...source.schema, fields: source.schema.fields.filter((f) => f.internalName !== 'Status') } };
    expect(html(projectWith(t, [removed]), ctx())).toContain('The column &quot;Status&quot; is no longer in the data source schema.');
    const k = kpi({ fn: 'sum', field: 'Budget' });
    const retyped = { ...source, schema: { ...source.schema, fields: source.schema.fields.map((f) => (f.internalName === 'Budget' ? { ...f, type: 'text' as const } : f)) } };
    expect(resolveData(k, [retyped], ctx()).state).toBe('invalid-calculation');
    expect(html(projectWith(k, [retyped]), ctx())).toContain('This calculation is not valid for the selected column type.');
    const unselected = { ...source, fieldSettings: { ...source.fieldSettings, Status: { include: false } } };
    expect(resolveData(t, [unselected], ctx()).state).toBe('missing-field');
  });

  it('a broken component does not break the others', () => {
    const p = projectWith(t);
    const broken = { ...table({}, { filters: [{ field: 'Nope', op: 'equals', value: 'x' }] }), id: 'broken' };
    const q = { ...p, page: { ...p.page, components: [...p.page.components, broken, { id: 'h', type: 'heading' as const, level: 2 as const, text: 'Still here' }] } };
    const out = html(q, ctx());
    expect(out).toContain('Still here');
    expect(out).toContain('Issue 1');
    expect(out).toContain('no longer in the data source schema');
  });

  it('no column is shown twice by name without a warning', () => {
    const dupSchema = { ...source.schema, fields: source.schema.fields.map((f) => (f.internalName === 'Status' ? { ...f, displayName: 'Title' } : f)) };
    const c = table();
    const vm = tableViewModel(c, resolveData(c, [{ ...source, schema: dupSchema }], ctx()));
    expect(vm.warnings.join(' ')).toContain('Two columns are both called "Title"');
  });
});

describe('export behavior: preview rows never leave Studio', () => {
  it('blocks the export of a design-preview component with the exact message, and renders no rows in an export', () => {
    const p = projectWith(table());
    const errors = validateProject(p).filter((i) => i.severity === 'error');
    expect(errors.map((e) => e.message)).toContain(DATA_PREVIEW_EXPORT_ERROR);
    expect(DATA_PREVIEW_EXPORT_ERROR).toBe('This component uses SharePoint List preview data. Choose Snapshot export or configure a supported LiveData source before exporting.');
    // even if someone exports anyway, and even with previews in memory, an export-target render shows no rows
    const exported = renderPage(p, exportContext(), ctx({ target: 'export' }));
    expect(exported).not.toMatch(/Issue \d|Alex Example/);
    expect(renderPage(p, exportContext())).not.toMatch(/Issue \d|Alex Example/);
    expect(renderPage(p, exportContext())).toContain('not part of the exported page');
    // the editor canvas does show them
    expect(renderPage(p, undefined, ctx())).toContain('Issue 1');
  });

  it('blocks live SharePoint List and shows the experimental state', () => {
    const live = table({}, { mode: 'live' });
    const p = projectWith(live);
    expect(validateProject(p).map((i) => i.message)).toContain(DATA_LIVE_DISABLED_ERROR);
    expect(renderPage(p, undefined, ctx())).toContain('experimental and disabled');
    expect(renderPage(p, exportContext())).not.toMatch(/Issue \d/);
  });

  it('snapshot: needs a confirmed snapshot, embeds only needed fields of filtered rows, validates, and exports', () => {
    const c = table({}, { mode: 'snapshot', filters: [{ field: 'Status', op: 'equals', value: 'Active' }] });
    expect(validateProject(projectWith(c)).map((i) => i.code)).toContain('data-snapshot-missing');
    const snap = buildSnapshot(c, source, sample, () => '2026-11-27T00:00:00.000Z');
    expect(snap.rows).toHaveLength(6); // only rows the filter keeps are embedded
    expect(snap.fields.sort()).toEqual(['Author', 'DueDate', 'Status', 'Title']);
    expect(snap.partial).toBe(true);
    const full = { ...c, binding: { ...c.binding, snapshot: snap } };
    const p = projectWith(full);
    const issues = validateProject(p);
    expect(issues.filter((i) => i.severity === 'error')).toEqual([]);
    expect(issues.map((i) => i.code)).toContain('data-snapshot-embedded');
    const html = renderPage(p, exportContext());
    expect(html).toContain('Issue 2');
    expect(html).not.toContain('Issue 1<'); // excluded by the filter, never embedded
    expect(html).toContain('Alex Example');
    expect(html).not.toMatch(/Sam Sample|alex@example/);
    expect(html).toContain('Snapshot: showing 6 of 6 rows (a sample of a larger list)');
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    // the same page in the editor renders from the snapshot too, with no preview needed
    expect(renderPage(p, undefined, ctx({ previews: {}, connected: [] }))).toContain('Issue 2');
    // KPI over a snapshot
    const k = { ...kpi({ fn: 'count' }, { mode: 'snapshot', filters: [{ field: 'Status', op: 'equals', value: 'Active' }] }) };
    const ks = { ...k, binding: { ...k.binding, snapshot: buildSnapshot(k, source, sample) } };
    expect(renderPage(projectWith(ks), exportContext())).toMatch(/>6<\/strong>/);
  });

  it('summarizes what a snapshot embeds: rows, fields, bytes, people and sensitive names; confirmation text is exact', () => {
    const sensitive = { ...source, schema: { ...source.schema, fields: source.schema.fields.map((f) => (f.internalName === 'Budget' ? { ...f, displayName: 'Salary' } : f)) } };
    const c = table({}, { fields: ['Title', 'Author', 'Owners', 'Budget'] });
    const s = snapshotSummary(buildSnapshot(c, sensitive, sample), sensitive);
    expect(s.rows).toBe(25);
    expect(s.fields.map((f) => f.displayName)).toEqual(['Title', 'Created By', 'Owners', 'Salary']);
    expect(s.personFields).toEqual(['Created By', 'Owners']);
    expect(s.sensitiveFields).toEqual(['Salary']);
    expect(s.estimatedBytes).toBeGreaterThan(1000);
    expect(SNAPSHOT_CONSENT(25)).toBe('You are about to embed 25 SharePoint records and the selected fields into the HTML file. Data is embedded in this HTML file and will not automatically update. Anyone who can view the page may receive this snapshot according to page permissions.');
    expect(SNAPSHOT_CONSENT(1)).toContain('1 SharePoint record and');
  });

  it('a project without data components exports exactly as before (no data CSS, no new markup)', () => {
    const html = renderPage(emptyProject(), exportContext());
    expect(html).not.toMatch(/sphs-data|sphs-card|sphs-sr-only/);
  });
});

describe('suggestions become drafts only for components that exist', () => {
  it('maps choice, boolean, number, date, person and text suggestions; others have none', () => {
    const sugg = suggest(schema, inc, rows);
    const byRule = (r: string) => sugg.find((s) => s.ruleId === r)!;
    expect(draftFromSuggestion(byRule('choice-small'), source)).toMatchObject({ type: 'dataKpi', calc: { fn: 'count' }, binding: { filters: [{ op: expect.stringMatching(/equals|includes/) }] } });
    expect(draftFromSuggestion(byRule('boolean'), source)).toMatchObject({ type: 'dataKpi', binding: { filters: [{ field: 'Done', op: 'equals', value: true }] } });
    expect(draftFromSuggestion(byRule('number'), source)).toMatchObject({ type: 'dataKpi' });
    expect(draftFromSuggestion(byRule('date'), source)).toMatchObject({ type: 'dataTable', binding: { sorts: [{ direction: 'desc' }] } });
    expect(draftFromSuggestion(byRule('person'), source)).toMatchObject({ type: 'dataCards' });
    expect(draftFromSuggestion(byRule('text'), source)).toMatchObject({ type: 'dataTable' });
    expect(draftFromSuggestion({ ...byRule('text'), ruleId: 'sum-by-choice', fields: ['Nope'] }, source)).toBeNull();
    for (const s of sugg) {
      const d = draftFromSuggestion(s, source);
      if (d) expect(resolveData(d, [source], ctx()).state === 'ready' || resolveData(d, [source], ctx()).state === 'empty').toBe(true);
    }
  });

  it('drafts preselect the selected columns and keep the binding in memory-only design preview', () => {
    const t = draftTable(source, ['Status', 'Title', 'Attachments']);
    expect(t.binding.fields).toEqual(['Title', 'Status']); // schema order, attachments never
    expect(t.binding).toMatchObject({ mode: 'design-preview', dataSourceId: 'src1' });
    expect(draftKpi(source, ['Budget'])).toMatchObject({ calc: { fn: 'sum', field: 'Budget' } });
    expect(draftKpi(source, ['Title'])).toMatchObject({ calc: { fn: 'count' } });
  });
});

describe('integration: connect, preview, create, save, reload, reconnect', () => {
  it('components stay structurally present after a reload and show data again once a preview exists', () => {
    const k = kpi({ fn: 'count' }, { filters: [{ field: 'Status', op: 'equals', value: 'Active' }] });
    const p = projectWith(table());
    const withAll: Project = { ...p, page: { ...p.page, components: [...p.page.components, k, draftCards(source, ['Title', 'Status'])] } };
    // live session: the canvas shows the rows
    expect(renderPage(withAll, undefined, ctx())).toContain('Issue 1');
    // save: no rows, no names
    const saved = JSON.stringify(withAll);
    expect(saved).not.toMatch(/Issue \d|Alex|Sam Sample|"values"/);
    // reload: no previews, nothing connected
    const reloaded = parseProject(JSON.parse(saved));
    expect(reloaded.ok).toBe(true);
    if (!reloaded.ok) return;
    const cold = renderPage(reloaded.project, undefined, { target: 'editor', previews: {}, connected: [] });
    expect(cold.match(/Reconnect data source to preview\./g)).toHaveLength(3);
    expect(cold).not.toMatch(/Issue \d/);
    // reconnect, preview not read yet
    expect(renderPage(reloaded.project, undefined, { target: 'editor', previews: {}, connected: ['src1'] }).match(/Load sample data to preview this component\./g)).toHaveLength(3);
    // preview read: everything hydrates
    const warm = renderPage(reloaded.project, undefined, ctx());
    expect(warm).toContain('Issue 1');
    expect(warm).toMatch(/>6<\/strong>/);
    expect(warm).toContain('sphs-card__title');
    // disconnect: the previews expire, components stay
    const expired = renderPage(reloaded.project, undefined, { target: 'editor', previews: { src1: 'expired' }, connected: [] });
    expect(expired.match(/Preview data is no longer available\./g)).toHaveLength(3);
    expect(reloaded.project.page.components.length).toBe(withAll.page.components.length);
  });
});

describe('staleness: previews and snapshots never show a different shape than the settings', () => {
  it('a preview read before a column was ticked asks for a new preview instead of showing blanks', () => {
    const c = table();
    const old: PreviewSample = { ...sample, fields: ['Title'] };
    const r = resolveData(c, [source], ctx({ previews: { src1: old } }));
    expect(r.state).toBe('needs-sample');
    expect(r.message).toContain('Read the preview again');
    expect(resolveData(c, [source], ctx({ previews: { src1: { ...sample, fields: inc } } })).state).toBe('ready');
  });

  it('a snapshot is stale when columns or filters changed after it was taken, and export is blocked until a new one is embedded', () => {
    const c = table({}, { mode: 'snapshot', filters: [{ field: 'Status', op: 'equals', value: 'Active' }] });
    const withSnap = { ...c, binding: { ...c.binding, snapshot: buildSnapshot(c, source, sample) } };
    expect(resolveData(withSnap, [source], ctx()).state).toBe('ready');
    const moreColumns = { ...withSnap, binding: { ...withSnap.binding, fields: [...withSnap.binding.fields, 'Notes'] } };
    expect(resolveData(moreColumns, [source], ctx()).state).toBe('snapshot-stale');
    const looser = { ...withSnap, binding: { ...withSnap.binding, filters: [] } };
    expect(resolveData(looser, [source], ctx()).state).toBe('snapshot-stale');
    const issues = validateProject(projectWith(looser));
    expect(issues.map((i) => i.code)).toContain('data-snapshot-stale');
    expect(renderPage(projectWith(looser), exportContext())).not.toMatch(/Issue \d/);
  });

  it('a snapshot never carries the rows its own filters exclude', () => {
    const c = table({}, { filters: [{ field: 'Status', op: 'equals', value: 'Blocked' }] });
    const snap = buildSnapshot(c, source, sample);
    expect(snap.rows.every((r) => r.values.Status === 'Blocked')).toBe(true);
    expect(JSON.stringify(snap)).not.toMatch(/"Active"|"New"/);
  });
});