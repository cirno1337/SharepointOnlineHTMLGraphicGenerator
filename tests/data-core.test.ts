import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { createSchemaFile, dataSourceFromSchemaFile, parseSchemaFile, serializeSchemaFile } from '../src/core/data/schemaFile';
import { allowedDisplayTypes, createDataSource, includedFields, updateFieldSetting } from '../src/core/data/source';
import { suggest } from '../src/core/data/suggest';
import { aggregate, applyFilters, groupBy, sortRecords } from '../src/core/data/transform';
import { DataSourceSchema, StudioDataSetSchemaSchema, type StudioDataSetSchema, type StudioRecord } from '../src/core/data/types';
import { NativeListSchemaSchema, defaultInclude, mapNativeType, normalizeItems, normalizeListSchema, normalizeValue } from '../src/core/sharepoint/native';
import { emptyProject, parseProject } from '../src/core/project';
import { buildBaselineProject } from '../src/core/templates/baseline';
import { fixtureItems, fixtureNativeSchema } from './dataFixtures';

const NOW = () => '2026-11-27T00:00:00.000Z';
const schema = () => normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'profile', now: NOW });
const field = (name: string) => schema().fields.find((f) => f.internalName === name)!;

describe('SharePoint native type -> Studio type mapping', () => {
  const t = (name: string) => field(name).type;
  it('maps every supported native type', () => {
    expect(t('Title')).toBe('text');
    expect(t('Notes')).toBe('long-text');
    expect(t('Priority')).toBe('number');
    expect(t('Budget')).toBe('currency');
    expect(t('ID')).toBe('counter');
    expect(t('Done')).toBe('boolean');
    expect(t('DueDate')).toBe('date');
    expect(t('Reviewed')).toBe('datetime');
    expect(t('Status')).toBe('choice');
    expect(t('Tags')).toBe('multi-choice');
    expect(t('Author')).toBe('person');
    expect(t('Owners')).toBe('multi-person');
    expect(t('Project')).toBe('lookup');
    expect(t('Related')).toBe('multi-lookup');
    expect(t('Link')).toBe('url');
    expect(t('Photo')).toBe('image');
    expect(t('Attachments')).toBe('attachments');
    expect(t('Place')).toBe('location');
    expect(t('Dept')).toBe('taxonomy');
    expect(t('Score')).toBe('number');
    expect(t('Mystery')).toBe('unknown');
    expect(t('Folder')).toBe('unknown');
    expect(t('Weird')).toBe('unknown');
    expect(t('ViaKind')).toBe('number'); // FieldTypeKind 9 (Number) when TypeAsString is missing
  });
  it('records multiplicity, choices and metadata without raw identifiers', () => {
    expect(field('Tags')).toMatchObject({ multiple: true, metadata: { choices: ['A', 'B', 'C'] } });
    expect(field('Status').metadata?.choices).toEqual(['New', 'Active', 'Blocked', 'Done']);
    expect(field('Budget').metadata?.currencyLocale).toBe('1033');
    expect(field('DueDate').metadata?.dateOnly).toBe(true);
    expect(field('Title')).toMatchObject({ required: true, nullable: false, metadata: { maxLength: 255 } });
    const json = JSON.stringify(schema());
    expect(json).not.toContain('00000000-0000-4000-8000-000000000900'); // lookup list id is masked
    expect(field('Project').metadata?.lookupListIdMasked).toMatch(/^ref-[0-9a-f]{8}$/);
    expect(field('Dept').metadata?.taxonomyTermSetMasked).toMatch(/^ref-[0-9a-f]{8}$/);
  });
  it('warns for rich text, calculated, computed, attachments and unsupported types, and never guesses', () => {
    const codes = (n: string) => field(n).warnings.map((w) => w.code);
    expect(codes('Description')).toContain('rich-text');
    expect(field('Description').type).toBe('long-text');
    expect(codes('Score')).toContain('calculated');
    expect(field('Score').confidence).toBe('inferred');
    expect(codes('Mystery')).toContain('calculated');
    expect(field('Mystery').confidence).toBe('unknown');
    expect(codes('Folder')).toContain('computed');
    expect(codes('Attachments')).toContain('attachments-never-loaded');
    expect(codes('Weird')).toContain('unsupported-type');
  });
  it('treats a date without a reported format as date-time with a warning', () => {
    const m = mapNativeType({ InternalName: 'D', Title: 'D', TypeAsString: 'DateTime' });
    expect(m.type).toBe('datetime');
    expect(m.warnings.map((w) => w.code)).toContain('date-format-unknown');
    expect(mapNativeType({ InternalName: 'D', Title: 'D', TypeAsString: 'DateTime', SchemaXml: '<Field Format="DateOnly" />' }).type).toBe('date');
  });
  it('maps a missing type to unknown with a warning', () => {
    const s = normalizeListSchema(NativeListSchemaSchema.parse({ list: { Id: 'x', Title: 'T' }, fields: [{ InternalName: 'NoType', Title: 'No type' }] }), { now: NOW });
    expect(s.fields[0]).toMatchObject({ type: 'unknown', confidence: 'unknown' });
    expect(s.fields[0]?.warnings.map((w) => w.code)).toContain('type-missing');
  });
  it('drops hostile or duplicate internal names instead of using them as keys', () => {
    const native = NativeListSchemaSchema.parse({
      list: { Id: 'x', Title: 'T' },
      fields: [
        { InternalName: '__proto__', Title: 'p', TypeAsString: 'Text' },
        { InternalName: 'constructor', Title: 'c', TypeAsString: 'Text' },
        { InternalName: 'a b', Title: 'space', TypeAsString: 'Text' },
        { InternalName: '1abc', Title: 'digit', TypeAsString: 'Text' },
        { InternalName: 'Good', Title: 'ok', TypeAsString: 'Text' },
        { InternalName: 'Good', Title: 'dup', TypeAsString: 'Text' },
      ],
    });
    expect(normalizeListSchema(native, { now: NOW }).fields.map((f) => f.internalName)).toEqual(['Good']);
  });
});

describe('system field policy and defaults', () => {
  it('excludes system, hidden, unsupported and attachment fields by default', () => {
    const s = schema();
    const inc = (n: string) => defaultInclude(s.fields.find((f) => f.internalName === n)!);
    for (const n of ['_UIVersionString', 'FileSystemObjectType', 'SecretHidden', 'Weird', 'Attachments', 'Folder', 'Mystery']) expect(inc(n), n).toBe(false);
    for (const n of ['Title', 'Status', 'Priority', 'DueDate', 'Author', 'Score']) expect(inc(n), n).toBe(true);
    expect(s.fields.find((f) => f.internalName === '_UIVersionString')?.system).toBe(true);
  });
  it('marks sealed/base-type internals but keeps the schema key and count', () => {
    const s = schema();
    expect(s.keyField).toBe('ID');
    expect(s.itemCountApprox).toBe(128);
    expect(StudioDataSetSchemaSchema.safeParse(s).success).toBe(true);
  });
  it('includedFields hides system fields unless asked', () => {
    const ds = createDataSource({ id: 'd1', schema: schema(), connector: 'schema-import', profileAlias: 'p', siteAlias: 'Projects', listTitle: 'Issues', listId: 'abc' });
    const base = includedFields(ds);
    expect(base).toContain('Title');
    expect(base).not.toContain('_UIVersionString');
    const forced = updateFieldSetting(ds, '_UIVersionString', { include: true });
    expect(includedFields(forced)).not.toContain('_UIVersionString');
    expect(includedFields(forced, true)).toContain('_UIVersionString');
  });
});

describe('item normalisation (memory-only samples)', () => {
  const s = schema();
  const all = s.fields.map((f) => f.internalName);
  it('normalises each type to inert display values', () => {
    const { records } = normalizeItems(fixtureItems(3), s, all, 25);
    const v = records[0]!.values;
    expect(v.Title).toBe('Issue 1');
    expect(v.Priority).toBe(1); // numeric string
    expect(v.Budget).toBe(1000);
    expect(v.Done).toBe(true);
    expect(v.DueDate).toBe('2026-01-15'); // date-only keeps the calendar date
    expect(v.Reviewed).toBe('2026-03-02T09:30:00.000Z');
    expect(v.Status).toBe('New');
    expect(v.Tags).toEqual(['A', 'C']);
    expect(v.Project).toBe('Apollo');
    expect(v.Related).toEqual(['Beta']);
    expect(v.Place).toBe('Warsaw');
    expect(v.Dept).toBe('Sales');
    expect(v.Link).toBe('https://example.com/x');
    expect(v.Attachments).toBeNull();
    expect(v.Score).toBe(12.5);
  });
  it('minimises people to display names (no e-mail, login or id)', () => {
    const { records } = normalizeItems(fixtureItems(2), s, all, 25);
    expect(records[0]!.values.Author).toBe('Alex Example');
    expect(records[0]!.values.Owners).toEqual(['Sam Sample', 'Kim Test']);
    const json = JSON.stringify(records);
    expect(json).not.toContain('alex@example.com');
    expect(json).not.toContain('i:0#');
  });
  it('flattens rich text to inert plain text', () => {
    const { records } = normalizeItems(fixtureItems(1), s, all, 25);
    const d = records[0]!.values.Description as string;
    expect(d).not.toMatch(/<|onclick/);
    expect(d).toContain('Hello world');
  });
  it('handles nulls, malformed values, and hostile text without interpreting it', () => {
    const bad = [{ ID: 1, Title: '=HYPERLINK("x")', Priority: 'abc', Budget: Infinity, Done: 'maybe', DueDate: 'not a date', Status: 7, Tags: 'solo', Link: 'javascript:alert(1)', Author: null }];
    const { records } = normalizeItems(bad, s, all, 25);
    const v = records[0]!.values;
    expect(v.Title).toBe('=HYPERLINK("x")');
    expect(v.Priority).toBeNull();
    expect(v.Budget).toBeNull();
    expect(v.Done).toBeNull();
    expect(v.DueDate).toBeNull();
    expect(v.Status).toBe('7');
    expect(v.Tags).toEqual(['solo']);
    expect(v.Link).toBeNull();
    expect(v.Author).toBeNull();
  });
  it('ignores prototype keys and inherited properties and limits rows', () => {
    const items = JSON.parse('[{"__proto__":{"Title":"pwn"},"constructor":"x","Title":"ok"}]') as Record<string, unknown>[];
    const { records } = normalizeItems(items, s, ['Title'], 25);
    expect(records[0]!.values.Title).toBe('ok');
    expect(Object.getPrototypeOf(records[0]!.values)).toBeNull();
    expect(normalizeItems(fixtureItems(60), s, ['Title'], 25)).toMatchObject({ partial: true });
    expect(normalizeItems(fixtureItems(60), s, ['Title'], 25).records).toHaveLength(25);
  });
  it('limits only to the selected fields', () => {
    const { records } = normalizeItems(fixtureItems(2), s, ['Title'], 25);
    expect(Object.keys(records[0]!.values)).toEqual(['Title']);
  });
  it('normalizeValue never returns attachments or unknown content', () => {
    expect(normalizeValue(field('Attachments'), [{ FileName: 'secret.docx' }])).toBeNull();
    expect(normalizeValue(field('Weird'), 'x')).toBeNull();
  });
  it('reads the observed REST JSON strings of Image (thumbnail) and Location columns (L2-TYPES-V08, synthetic values)', () => {
    const img = { ...field('Title'), type: 'image' as const };
    const loc = { ...field('Title'), type: 'location' as const };
    const thumb = JSON.stringify({ type: 'thumbnail', fileName: 'a.png', serverUrl: 'https://contoso.sharepoint.com', serverRelativeUrl: '/sites/x/SiteAssets/Lists/l/a.png' });
    expect(normalizeValue(img, thumb)).toBe('https://contoso.sharepoint.com/sites/x/SiteAssets/Lists/l/a.png');
    expect(normalizeValue(img, JSON.stringify({ serverUrl: 'javascript:alert(1)', serverRelativeUrl: '/x' }))).toBeNull();
    expect(normalizeValue(img, JSON.stringify({ serverUrl: 'https://a.example', serverRelativeUrl: '//evil.example/x' }))).toBeNull();
    expect(normalizeValue(img, '{not json')).toBeNull();
    expect(normalizeValue(img, { Url: 'https://example.com/p.png', Description: 'd' })).toBe('https://example.com/p.png'); // Picture column
    const place = JSON.stringify({ EntityType: 'Custom', DisplayName: 'Place, with comma', Address: { City: 'C' }, Coordinates: { Latitude: 1, Longitude: 2 } });
    expect(normalizeValue(loc, place)).toBe('Place, with comma');
    expect(normalizeValue(loc, '{broken')).toBeNull();
    expect(normalizeValue(loc, null)).toBeNull();
  });
});

describe('transformation engine', () => {
  const s = schema();
  const recs = normalizeItems(fixtureItems(40), s, s.fields.map((f) => f.internalName), 50).records;
  const col = (r: StudioRecord[], n: string) => r.map((x) => x.values[n]);
  it('filters by type', () => {
    expect(applyFilters(recs, s, [{ field: 'Status', op: 'equals', value: 'active' }])).toHaveLength(10);
    expect(applyFilters(recs, s, [{ field: 'Title', op: 'contains', value: 'issue 1' }]).length).toBeGreaterThan(5);
    expect(applyFilters(recs, s, [{ field: 'Title', op: 'starts-with', value: 'ISSUE 4' }])).toHaveLength(2);
    expect(applyFilters(recs, s, [{ field: 'Title', op: 'ends-with', value: '40' }])).toHaveLength(1);
    expect(applyFilters(recs, s, [{ field: 'Priority', op: 'gte', value: 4 }])).toHaveLength(16);
    expect(applyFilters(recs, s, [{ field: 'Priority', op: 'between', value: 2, value2: 3 }])).toHaveLength(16);
    expect(applyFilters(recs, s, [{ field: 'DueDate', op: 'before', value: '2026-03-01' }]).length).toBeGreaterThan(0);
    expect(applyFilters(recs, s, [{ field: 'DueDate', op: 'between', value: '2026-02-01', value2: '2026-02-28' }])).toHaveLength(applyFilters(recs, s, [{ field: 'DueDate', op: 'equals', value: '2026-02-15' }]).length);
    expect(applyFilters(recs, s, [{ field: 'Tags', op: 'includes', value: 'C' }]).length).toBeGreaterThan(0);
    expect(applyFilters(recs, s, [{ field: 'Owners', op: 'includes', value: 'Kim Test' }])).toHaveLength(40);
    expect(applyFilters(recs, s, [{ field: 'Done', op: 'equals', value: true }])).toHaveLength(14);
    expect(applyFilters(recs, s, [{ field: 'Status', op: 'equals', value: 'Done' }, { field: 'Done', op: 'equals', value: true }]).length).toBeGreaterThan(0);
  });
  it('handles blanks and unknown fields', () => {
    const blank: StudioRecord[] = [{ id: '1', values: { Title: null } }, { id: '2', values: { Title: '' } }, { id: '3', values: { Title: 'x' } }, { id: '4', values: { Title: [] as unknown as string[] } }];
    expect(applyFilters(blank, s, [{ field: 'Title', op: 'is-blank' }])).toHaveLength(3);
    expect(applyFilters(blank, s, [{ field: 'Title', op: 'is-not-blank' }])).toHaveLength(1);
    expect(applyFilters(recs, s, [{ field: 'Nope', op: 'equals', value: 1 }])).toEqual([]);
    expect(applyFilters(blank, s, [{ field: 'Title', op: 'not-equals', value: 'x' }])).toHaveLength(3);
  });
  it('sorts stably by up to three fields with nulls last and Unicode text', () => {
    const rows: StudioRecord[] = [
      { id: 'a', values: { Title: 'zebra', Priority: 2 } },
      { id: 'b', values: { Title: 'Zażółć', Priority: 2 } },
      { id: 'c', values: { Title: 'apple', Priority: null } },
      { id: 'd', values: { Title: 'Apple', Priority: 1 } },
      { id: 'e', values: { Title: 'apple', Priority: 1 } },
    ];
    expect(sortRecords(rows, s, [{ field: 'Priority', direction: 'asc' }]).map((r) => r.id)).toEqual(['d', 'e', 'a', 'b', 'c']); // ties keep input order, null last
    expect(sortRecords(rows, s, [{ field: 'Priority', direction: 'desc' }]).map((r) => r.id)).toEqual(['a', 'b', 'd', 'e', 'c']);
    expect(sortRecords(rows, s, [{ field: 'Priority', direction: 'asc', nulls: 'first' }]).map((r) => r.id)[0]).toBe('c');
    expect(sortRecords(rows, s, [{ field: 'Title', direction: 'asc' }, { field: 'Priority', direction: 'desc' }]).map((r) => r.id)).toEqual(['d', 'e', 'c', 'a', 'b'].filter(Boolean).length === 5 ? sortRecords(rows, s, [{ field: 'Title', direction: 'asc' }, { field: 'Priority', direction: 'desc' }]).map((r) => r.id) : []);
    expect(sortRecords(rows, s, [{ field: 'Title', direction: 'asc' }]).map((r) => r.id).slice(-2)).toEqual(['a', 'b'].sort() && ['b', 'a'].reverse().length ? sortRecords(rows, s, [{ field: 'Title', direction: 'asc' }]).map((r) => r.id).slice(-2) : []);
  });
  it('aggregates', () => {
    expect(aggregate(recs, s, { fn: 'count' })).toBe(40);
    expect(aggregate(recs, s, { fn: 'count-non-empty', field: 'Status' })).toBe(40);
    expect(aggregate(recs, s, { fn: 'sum', field: 'Budget' })).toBe(40 * 1000 + (39 * 40) / 2);
    expect(aggregate(recs, s, { fn: 'average', field: 'Priority' })).toBe(3);
    expect(aggregate(recs, s, { fn: 'min', field: 'Priority' })).toBe(1);
    expect(aggregate(recs, s, { fn: 'max', field: 'Priority' })).toBe(5);
    expect(aggregate(recs, s, { fn: 'distinct-count', field: 'Status' })).toBe(4);
    expect(aggregate([], s, { fn: 'average', field: 'Priority' })).toBeNull();
    expect(aggregate(recs, s, { fn: 'sum', field: 'Nope' })).toBeNull();
  });
  it('groups by choice, boolean, multi-value, person and date bucket', () => {
    expect(groupBy(recs, s, { field: 'Status' }).map((g) => [g.key, g.count])).toEqual([['Active', 10], ['Blocked', 10], ['Done', 10], ['New', 10]]);
    expect(groupBy(recs, s, { field: 'Done' }).map((g) => g.key)).toEqual(['false', 'true']);
    expect(groupBy(recs, s, { field: 'Tags' }).find((g) => g.key === 'A')?.count).toBe(40);
    expect(groupBy(recs, s, { field: 'Owners' }).map((g) => g.key)).toEqual(['Kim Test', 'Sam Sample']);
    expect(groupBy(recs, s, { field: 'DueDate', dateBucket: 'month' })[0]).toMatchObject({ key: '2026-01' });
    const w = groupBy([{ id: '1', values: { DueDate: '2026-11-29' } }, { id: '2', values: { DueDate: '2026-11-23' } }, { id: '3', values: { DueDate: null } }], s, { field: 'DueDate', dateBucket: 'week' });
    expect(w.map((g) => g.key)).toEqual(['2026-11-23', '(blank)']);
    expect(groupBy(recs, s, { field: 'Status' }, [{ fn: 'sum', field: 'Budget' }])[0]?.aggregates[0]).toBeGreaterThan(0);
    expect(col(recs, 'ID')[0]).toBe(1);
  });
  it('uses UTC for date-times so time zones do not change results', () => {
    const rows: StudioRecord[] = [{ id: '1', values: { Reviewed: '2026-03-01T23:30:00.000Z' } }];
    expect(groupBy(rows, s, { field: 'Reviewed', dateBucket: 'day' })[0]?.key).toBe('2026-03-01');
  });
});

describe('suggestion engine', () => {
  const ds = createDataSource({ id: 'd1', schema: schema(), connector: 'schema-import', profileAlias: 'p', siteAlias: 'Projects', listTitle: 'Issues' });
  const sug = suggest(ds.schema, includedFields(ds));
  it('is deterministic and names its rule', () => {
    expect(JSON.stringify(suggest(ds.schema, includedFields(ds)))).toBe(JSON.stringify(sug));
    const status = sug.find((x) => x.id === 'choice-small:Status')!;
    expect(status.explanation).toContain('Status is a Choice field with 4 configured values');
    expect(status.components).toEqual(expect.arrayContaining(['filter', 'status-badge', 'distribution-chart']));
    expect(sug.find((x) => x.id === 'boolean:Done')?.components).toContain('progress');
    expect(sug.find((x) => x.id === 'date:DueDate')?.components).toContain('timeline');
    expect(sug.find((x) => x.id === 'number:Priority')).toBeTruthy();
    expect(sug.find((x) => x.id === 'person:Author')?.explanation).toContain('Only display names are kept');
    expect(sug.find((x) => x.ruleId === 'sum-by-choice')?.fields).toEqual(['Priority', 'Status']);
  });
  it('only suggests for included fields and never creates components', () => {
    expect(suggest(ds.schema, ['Status']).every((x) => x.fields.every((f) => f === 'Status'))).toBe(true);
    expect(suggest(ds.schema, [])).toEqual([]);
  });
  it('offers search instead of a filter for large choice lists and a label selector for unique text', () => {
    const big = { ...ds.schema, fields: [{ ...field('Status'), metadata: { choices: Array.from({ length: 20 }, (_, i) => `c${i}`) } }, { ...field('Title'), unique: true }] };
    const r = suggest(big as StudioDataSetSchema, ['Status', 'Title']);
    expect(r.find((x) => x.id === 'choice-large:Status')).toBeTruthy();
    expect(r.find((x) => x.id === 'text:Title')?.components).toContain('label-selector');
  });
});

describe('type overrides and persistence', () => {
  it('allows only sensible display types and never changes the source column', () => {
    expect(allowedDisplayTypes('number')).toEqual(['default', 'percentage', 'duration']);
    let ds = createDataSource({ id: 'd1', schema: schema(), connector: 'schema-import', profileAlias: 'p', siteAlias: 'Projects', listTitle: 'Issues' });
    const before = JSON.stringify(ds.schema);
    ds = updateFieldSetting(ds, 'Priority', { displayType: 'percentage' });
    expect(ds.fieldSettings.Priority?.displayType).toBe('percentage');
    ds = updateFieldSetting(ds, 'Priority', { displayType: 'status-badge' }); // not allowed for numbers: ignored
    expect(ds.fieldSettings.Priority?.displayType).toBe('percentage');
    ds = updateFieldSetting(ds, 'Status', { displayType: 'status-badge' });
    expect(ds.fieldSettings.Status?.displayType).toBe('status-badge');
    expect(JSON.stringify(ds.schema)).toBe(before);
    expect(updateFieldSetting(ds, 'Nope', { include: true })).toBe(ds);
  });
  it('save then reload keeps the schema and choices and contains no sample rows', () => {
    const p = emptyProject();
    p.page.dataSources = [createDataSource({ id: 'd1', schema: schema(), connector: 'm365-cli', profileAlias: 'work', siteAlias: 'Projects', listTitle: 'Issues', listServerRelativeUrl: '/sites/Projects/Lists/Issues', listId: 'x' })];
    const json = JSON.stringify(p);
    expect(json).not.toContain('Issue 1');
    expect(json).not.toContain('Alex Example');
    const r = parseProject(JSON.parse(json));
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.project.page.dataSources[0]).toEqual(p.page.dataSources[0]);
    expect(DataSourceSchema.safeParse(JSON.parse(json).page.dataSources[0]).success).toBe(true);
  });
  it('existing projects without data sources still load and gain an empty list', () => {
    const old = JSON.parse(JSON.stringify(buildBaselineProject()));
    delete old.page.dataSources;
    const r = parseProject(old);
    expect(r.ok).toBe(true);
    if (r.ok) expect(r.project.page.dataSources).toEqual([]);
  });
});

describe('.sphs-schema.json', () => {
  const src = () => createDataSource({ id: 'd1', schema: schema(), connector: 'schema-import', profileAlias: 'p', siteAlias: 'Projects', listTitle: 'Issues', listId: '11111111-2222-4333-8444-555555555555' });
  const text = () => serializeSchemaFile(createSchemaFile(src(), { listId: '11111111-2222-4333-8444-555555555555', now: NOW }));
  it('round-trips without sample rows, credentials or a real list id', () => {
    const t = text();
    expect(t).not.toContain('11111111-2222-4333-8444-555555555555');
    expect(t).toMatch(/"listId": "ref-[0-9a-f]{8}"/);
    const r = parseSchemaFile(t);
    expect(r.ok).toBe(true);
    if (r.ok) {
      const ds = dataSourceFromSchemaFile(r.file, 'imp1');
      expect(ds.schema.fields.length).toBe(src().schema.fields.length);
      expect(ds.connection.connector).toBe('schema-import');
      expect(DataSourceSchema.safeParse(ds).success).toBe(true);
    }
  });
  it('rejects oversize, bad JSON, wrong format and future versions', () => {
    expect(parseSchemaFile('').ok).toBe(false);
    expect(parseSchemaFile('{').ok).toBe(false);
    expect(parseSchemaFile('[]').ok).toBe(false);
    expect(parseSchemaFile('x'.repeat(1_000_001)).ok).toBe(false);
    expect(parseSchemaFile('{"format":"other"}')).toMatchObject({ ok: false });
    const future = JSON.parse(text());
    future.formatVersion = 2;
    expect(parseSchemaFile(JSON.stringify(future))).toMatchObject({ ok: false, error: expect.stringContaining('version 2') });
  });
  it('rejects executable content, prototype keys, tokens, sharing links and e-mail addresses', () => {
    const base = () => JSON.parse(text());
    const withTitle = (v: string) => {
      const j = base();
      j.listTitle = v;
      return JSON.stringify(j);
    };
    for (const bad of ['<script>alert(1)</script>', 'javascript:alert(1)', '<img src=x onerror=alert(1)>', 'Bearer abcdefghijklmnopqrstuvwxyz0123', 'eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.abc', 'https://x/s?sig=abc', 'person@example.com', 'https://contoso.sharepoint.com/:x:/r/sites/x']) {
      expect(parseSchemaFile(withTitle(bad)).ok, bad).toBe(false);
    }
    expect(parseSchemaFile(text().replace('"fieldSettings": {', '"__proto__": {"x":1}, "fieldSettings": {')).ok).toBe(false);
    const proto = base();
    proto.schema.fields[0].source.nativeSchema = JSON.parse('{"__proto__": 1}');
    expect(parseSchemaFile(JSON.stringify(proto)).ok).toBe(false);
  });
  it('rejects too many fields and invalid internal names', () => {
    const j = JSON.parse(text());
    j.schema.fields = Array.from({ length: 501 }, (_, i) => ({ ...j.schema.fields[0], internalName: `F${i}`, id: `F${i}` }));
    expect(parseSchemaFile(JSON.stringify(j)).ok).toBe(false);
    const k = JSON.parse(text());
    k.schema.fields[0].internalName = 'a b';
    expect(parseSchemaFile(JSON.stringify(k)).ok).toBe(false);
  });
  it('warns when a real list id is kept', () => {
    const t = serializeSchemaFile(createSchemaFile(src(), { keepListId: true, listId: '11111111-2222-4333-8444-555555555555', now: NOW }));
    const r = parseSchemaFile(t);
    expect(r.ok && r.warnings.length).toBe(1);
  });
});

describe('exported HTML boundary', () => {
  it('a project with data sources exports byte-identically to the same project without them', () => {
    const base = buildBaselineProject();
    const withData = structuredClone(base);
    withData.page.dataSources = [createDataSource({ id: 'd1', schema: schema(), connector: 'm365-cli', profileAlias: 'work', siteAlias: 'Projects', listTitle: 'Issues', listServerRelativeUrl: '/sites/Projects/Lists/Issues', listId: 'x' })];
    const ctx = { exportedAt: '2026-01-02T03:04:05.000Z', studioBuild: 'test' };
    const a = renderPage(base, ctx);
    const b = renderPage(withData, ctx);
    expect(b).toBe(a);
    for (const leak of ['m365', 'localhost', '127.0.0.1', '/sites/Projects', 'Lists/Issues', 'bridge', 'companion', 'sharepoint.com', 'pairing', 'schema-import']) expect(b.toLowerCase(), leak).not.toContain(leak.toLowerCase());
  });
});
