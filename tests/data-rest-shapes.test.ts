import { describe, expect, it } from 'vitest';
import { BridgeConnector, assertReadOnlyRelativeGet, restPlan, type BridgeTransport } from '../src/core/connectors/bridge/connector';
import { createDataSource, includedFields } from '../src/core/data/source';
import { NativeFieldSchema, normalizeItems, normalizeListSchema, type NativeSharePointListSchema } from '../src/core/sharepoint/native';

/**
 * Shape-faithful SYNTHETIC fixtures derived from the M6-B read-only REST verification (2026-11-27, one tenant,
 * a three-item test list). Names, ids and values are invented; only property names, types and structure are real.
 * Observed: `value` container with `Accept: application/json;odata=nometadata`, no next link for 103 fields / 3 items,
 * `Choices` as an array, person values as `{ Title }` after `$select=X/Title&$expand=X`, empty lookups ABSENT from the
 * item, both `Id` and `ID` on items, ISO UTC strings with Z, nulls for empty values, `SelectionMode` (not
 * `UserSelectionMode`) on person fields, no `Decimals` property (it lives in the schema XML), calculated result via
 * `OutputType` plus `ResultType` in the schema XML, many extra properties.
 */
const guid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;
const EXTRA = { AutofillInfo: null, AutoIndexed: false, CanBeDeleted: false, CustomFormatter: '{"elmType":"div"}', DefaultFormula: null, EntityPropertyName: 'x', Filterable: true, IndexStatus: 0, IsModern: false, JSLink: 'clienttemplates.js', PinnedToFiltersPane: false, Scope: '/sites/x/Lists/y', ShowInFiltersPane: 0, Sortable: true, TypeDisplayName: 'Single line of text', ValidationFormula: null, ValidationMessage: null, Direction: 'none', DefaultValue: null, Description: '', Group: 'Custom Columns', StaticName: 'x' };
const base = (n: number, name: string, type: string, kind: number, o: Record<string, unknown> = {}) => ({ ...EXTRA, Id: guid(n), InternalName: name, StaticName: name, Title: name, TypeAsString: type, FieldTypeKind: kind, Required: false, Hidden: false, ReadOnlyField: false, Sealed: false, Indexed: false, EnforceUniqueValues: false, FromBaseType: false, ...o });

function observedFields(): Record<string, unknown>[] {
  return [
    base(1, 'ID', 'Counter', 5, { FromBaseType: true, ReadOnlyField: true }),
    base(2, 'ContentType', 'Computed', 12, { FromBaseType: true }),
    base(3, 'Title', 'Text', 2, { FromBaseType: true, Required: true, MaxLength: 255 }),
    base(4, 'Modified', 'DateTime', 4, { FromBaseType: true, ReadOnlyField: true, DisplayFormat: 1, FriendlyDisplayFormat: 0, DateFormat: null, TimeFormat: null }),
    base(5, 'Created', 'DateTime', 4, { FromBaseType: true, ReadOnlyField: true, DisplayFormat: 1, FriendlyDisplayFormat: 0 }),
    base(6, 'Author', 'User', 20, { FromBaseType: true, ReadOnlyField: true, AllowMultipleValues: false, LookupField: '', LookupList: 'UserInfo', Presence: true, SelectionGroup: 0, SelectionMode: 1, UserDisplayOptions: null }),
    base(7, 'Editor', 'User', 20, { FromBaseType: true, ReadOnlyField: true, AllowMultipleValues: false, SelectionMode: 1 }),
    base(8, '_UIVersionString', 'Text', 2, { FromBaseType: true, ReadOnlyField: true, MaxLength: 255 }),
    base(9, 'Attachments', 'Attachments', 19, { FromBaseType: true }),
    base(10, 'Edit', 'Computed', 12, { FromBaseType: true, ReadOnlyField: true }),
    base(11, 'ItemChildCount', 'Lookup', 7, { FromBaseType: true, ReadOnlyField: true, AllowMultipleValues: false, LookupList: guid(900), LookupField: 'ItemChildCount' }),
    base(12, '_ComplianceTag', 'Lookup', 7, { FromBaseType: true, ReadOnlyField: true, LookupList: guid(900), LookupField: 'x' }),
    base(13, 'ComplianceAssetId', 'Text', 2, { FromBaseType: true, ReadOnlyField: true, MaxLength: 255 }),
    base(14, 'SynthText', 'Text', 2, { MaxLength: 255 }),
    base(15, 'SynthNote', 'Note', 3, { RichText: false, RestrictedMode: true, NumberOfLines: 6, AppendOnly: false }),
    base(16, 'SynthLookup', 'Lookup', 7, { AllowMultipleValues: false, LookupList: `{${guid(901)}}`, LookupField: 'Title', LookupWebId: guid(902), IsRelationship: false, IsDependentLookup: false }),
    base(17, 'SynthCalc', 'Calculated', 17, { ReadOnlyField: true, Formula: '=ID', OutputType: 2, DisplayFormat: -1, DateFormat: 0, SchemaXml: '<Field Type="Calculated" ResultType="Text" Format="DateOnly" DisplayName="x"><Formula>=ID</Formula></Field>' }),
    base(18, 'SynthChoice', 'Choice', 6, { Choices: ['One', 'Two', 'Three'], EditFormat: 0, FillInChoice: false, SchemaXml: '<Field Type="Choice" Format="Dropdown" />' }),
    base(19, 'SynthEmptyChoice', 'Choice', 6, { Choices: [], EditFormat: 0, FillInChoice: false }),
    base(20, 'SynthBool', 'Boolean', 8, { DefaultValue: '0' }),
    base(21, '_ColorHex0', 'Text', 2, { MaxLength: 255 }),
    base(22, '_Emoji0', 'Text', 2, {}),
    base(23, 'SynthNumber', 'Number', 9, { CommaSeparator: true, MaximumValue: 1.7976931348623157e308, MinimumValue: -1.7976931348623157e308, ShowAsPercentage: false, Unit: null, CurrencyLocaleId: 1033, SchemaXml: '<Field Type="Number" Decimals="2" Percentage="FALSE" />' }),
    base(24, 'SynthPercent', 'Number', 9, { ShowAsPercentage: true, SchemaXml: '<Field Type="Number" Percentage="TRUE" Decimals="0" />' }),
    base(25, 'SynthDate', 'DateTime', 4, { DisplayFormat: 1 }),
    base(26, 'SynthPerson', 'User', 20, { AllowMultipleValues: false, SelectionMode: 1, Presence: true }),
    base(27, 'owshiddenversion', 'Integer', 1, { Hidden: true, FromBaseType: true, ReadOnlyField: true }),
    base(28, 'GUID', 'Guid', 14, { Hidden: true, FromBaseType: true, ReadOnlyField: true }),
    base(29, 'FileLeafRef', 'File', 18, { Hidden: true }),
    base(30, '_ModerationStatus', 'ModStat', 23, { Hidden: true }),
    base(31, 'ContentTypeId', 'ContentTypeId', 25, { Hidden: true }),
    base(32, 'CalcByKindOnly', 'Calculated', 17, { ReadOnlyField: true, OutputType: 9 }),
  ];
}

function observedNative(): NativeSharePointListSchema {
  return { list: { Id: guid(1000), Title: 'Synthetic', ItemCount: 3, BaseTemplate: 100, Hidden: false, RootFolderServerRelativeUrl: '/sites/x/Lists/Synthetic' }, fields: observedFields().map((f) => NativeFieldSchema.parse(f)) };
}

describe('M6-B real REST shapes (synthetic, shape-faithful)', () => {
  const schema = normalizeListSchema(observedNative(), { now: () => 'x' });
  const f = (n: string) => schema.fields.find((x) => x.internalName === n)!;

  it('parses every observed field and ignores unknown properties such as column-formatting JSON', () => {
    expect(schema.fields.length).toBe(observedFields().length);
    expect(JSON.stringify(schema)).not.toContain('elmType'); // CustomFormatter is never read, kept or interpreted
    expect(JSON.stringify(schema)).not.toContain('clienttemplates');
  });
  it('tolerates an oversized SchemaXml instead of failing the whole schema', () => {
    const r = NativeFieldSchema.safeParse({ InternalName: 'A', Title: 'A', TypeAsString: 'Text', SchemaXml: 'x'.repeat(50_000) });
    expect(r.success).toBe(true);
    if (r.success) expect(r.data.SchemaXml!.length).toBe(20_000);
  });
  it('maps the observed types', () => {
    expect(f('ID').type).toBe('counter');
    expect(f('Title')).toMatchObject({ type: 'text', required: true });
    expect(f('Modified').type).toBe('datetime');
    expect(f('Author').type).toBe('person');
    expect(f('SynthLookup').type).toBe('lookup');
    expect(f('SynthChoice')).toMatchObject({ type: 'choice', metadata: { choices: ['One', 'Two', 'Three'] } });
    expect(f('SynthEmptyChoice').metadata?.choices).toEqual([]);
    expect(f('SynthBool').type).toBe('boolean');
    expect(f('SynthNote')).toMatchObject({ type: 'long-text' });
    expect(f('Attachments').type).toBe('attachments');
    expect(f('ContentType').type).toBe('unknown');
    expect(f('owshiddenversion').type).toBe('number'); // Integer
    for (const n of ['GUID', 'FileLeafRef', '_ModerationStatus', 'ContentTypeId']) expect(f(n).type, n).toBe('text');
  });
  it('reads a calculated column result from the schema XML, and from OutputType when the XML is absent', () => {
    expect(f('SynthCalc')).toMatchObject({ type: 'text', confidence: 'inferred' });
    expect(f('CalcByKindOnly').type).toBe('number'); // OutputType 9 = Number
    expect(f('SynthCalc').warnings.map((w) => w.code)).toContain('calculated');
    expect(JSON.stringify(schema)).not.toContain('=ID'); // the formula is never kept
  });
  it('reads decimals from the schema XML and a percentage flag; ignores the currency locale on a plain number', () => {
    expect(f('SynthNumber').metadata).toMatchObject({ decimals: 2 });
    expect(f('SynthNumber').metadata?.format).toBeUndefined();
    expect(f('SynthNumber').metadata?.currencyLocale).toBeUndefined();
    expect(f('SynthPercent').metadata).toMatchObject({ decimals: 0, format: 'percentage' });
  });
  it('person fields use SelectionMode (UserSelectionMode does not exist); the lookup list id is masked', () => {
    expect(f('SynthPerson').metadata?.personSelectionMode).toBe('1');
    expect(f('SynthLookup').metadata?.lookupListIdMasked).toMatch(/^ref-[0-9a-f]{8}$/);
    expect(JSON.stringify(schema)).not.toContain(guid(901));
  });
  it('classifies SharePoint-maintained base columns as system and keeps the useful ones', () => {
    for (const n of ['_UIVersionString', 'ComplianceAssetId', 'ItemChildCount', '_ComplianceTag', '_ColorHex0', '_Emoji0', 'Edit', 'owshiddenversion', 'GUID']) expect(f(n).system, n).toBe(true);
    for (const n of ['ID', 'Created', 'Modified', 'Author', 'Editor', 'Title', 'SynthText', 'SynthLookup', 'SynthCalc', 'SynthChoice', 'SynthBool', 'SynthNumber', 'SynthDate', 'SynthPerson']) expect(f(n).system, n).toBe(false);
  });
  it('by default includes only visible, supported, non-system columns', () => {
    const ds = createDataSource({ id: 'd', schema, connector: 'browser-bridge', profileAlias: 'p', siteAlias: 's', listTitle: 'Synthetic' });
    const inc = includedFields(ds);
    expect(inc).toEqual(expect.arrayContaining(['ID', 'Title', 'Created', 'Modified', 'Author', 'Editor', 'SynthText', 'SynthNote', 'SynthLookup', 'SynthCalc', 'SynthChoice', 'SynthBool', 'SynthNumber', 'SynthDate', 'SynthPerson']));
    for (const n of ['ContentType', 'Attachments', '_UIVersionString', 'ComplianceAssetId', '_ColorHex0', 'GUID', 'ItemChildCount']) expect(inc, n).not.toContain(n);
  });
});

describe('M6-B real item shapes (synthetic)', () => {
  const schema = normalizeListSchema(observedNative(), { now: () => 'x' });
  const names = ['ID', 'Title', 'Modified', 'Created', 'Author', 'SynthText', 'SynthNote', 'SynthLookup', 'SynthCalc', 'SynthChoice', 'SynthBool', 'SynthNumber', 'SynthDate', 'SynthPerson'];
  // exactly the observed structure: Id and ID, person as { Title }, an empty lookup ABSENT, nulls, ISO UTC with Z
  const items = [
    { Author: { Title: 'Person One' }, Id: 1, ID: 1, Title: 'Row one', Modified: '2026-11-27T10:04:12Z', Created: '2026-11-20T08:00:00Z', SynthText: 'a', SynthNote: 'n', SynthCalc: '1', SynthChoice: 'Two', SynthBool: true, SynthNumber: null, SynthDate: null, SynthPerson: { Title: 'Person Two' } },
    { Author: { Title: 'Person One' }, Id: 2, ID: 2, Title: 'Row two', Modified: '2026-11-27T10:04:12Z', Created: '2026-11-20T08:00:00Z', SynthText: null, SynthNote: null, SynthCalc: '2', SynthChoice: 'One', SynthBool: false, SynthNumber: 12.5, SynthDate: '2026-12-01T00:00:00Z', SynthLookup: { Title: 'Parent' } },
  ];
  it('normalises them without errors and treats an absent lookup as empty', () => {
    const { records } = normalizeItems(items, schema, names, 25);
    const [a, b] = records;
    expect(a!.id).toBe('1');
    expect(a!.values).toMatchObject({ Title: 'Row one', Author: 'Person One', SynthPerson: 'Person Two', SynthLookup: null, SynthNumber: null, SynthDate: null, SynthBool: true, SynthChoice: 'Two', SynthCalc: '1' });
    expect(a!.values.Modified).toBe('2026-11-27T10:04:12.000Z');
    expect(b!.values).toMatchObject({ SynthNumber: 12.5, SynthLookup: 'Parent', SynthText: null, SynthBool: false });
    expect(b!.values.SynthDate).toBe('2026-12-01T00:00:00.000Z'); // a date-time column
  });
  it('keeps people to display names and never carries e-mail, login or ids', () => {
    const json = JSON.stringify(normalizeItems(items, schema, names, 25).records);
    expect(json).not.toMatch(/@|i:0#|claims/);
  });
});

describe('M6-B request plan (the shapes that were executed)', () => {
  const P = guid(1000);
  it('uses the exact four GET shapes and nothing else', () => {
    const urls = [
      restPlan.lists(),
      restPlan.list(P),
      restPlan.fields(P),
      restPlan.items(P, 25, [{ internalName: 'ID', type: 'counter' }, { internalName: 'Author', type: 'person' }, { internalName: 'SynthLookup', type: 'lookup' }, { internalName: 'SynthText', type: 'text' }]),
    ];
    for (const u of urls) expect(() => assertReadOnlyRelativeGet(u)).not.toThrow();
    expect(urls[0]).toBe('/_api/web/lists?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=500');
    expect(urls[1]).toBe(`/_api/web/lists(guid'${P}')?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder`);
    expect(urls[2]).toBe(`/_api/web/lists(guid'${P}')/fields?$top=1000`);
    expect(urls[3]).toBe(`/_api/web/lists(guid'${P}')/items?$top=25&$select=ID,Author/Title,SynthLookup/Title,SynthText&$expand=Author,SynthLookup`);
  });
  it('there is no web-identity GET in the allow-list and none is needed', () => {
    for (const u of ['/_api/web', '/_api/web?$select=Title', '/_api/web/currentuser', '/_api/site']) expect(() => assertReadOnlyRelativeGet(u), u).toThrow();
  });
  it('a bridge connector fed the observed shapes loads the schema and a bounded preview', async () => {
    const fields = observedFields();
    const transport: BridgeTransport = {
      status: () => Promise.resolve({ installed: true, connected: true, tabHost: 'contoso.sharepoint.com', identityMasked: 'a***@example.com' }),
      get: (url) => {
        if (url.includes('/fields?')) return Promise.resolve({ status: 200, json: { value: fields } });
        if (url.includes('/items?')) return Promise.resolve({ status: 200, json: { value: [{ Id: 1, ID: 1, Title: 'x' }] } });
        return Promise.resolve({ status: 200, json: { Id: P, Title: 'Synthetic', ItemCount: 3, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/x/Lists/Synthetic' } } });
      },
    };
    const c = new BridgeConnector(transport);
    await c.connect({});
    const site = { tenantHost: 'contoso.sharepoint.com', siteServerRelativeUrl: '/sites/x' };
    const s = await c.getListSchema({ site, listId: P });
    expect(s.fields.length).toBe(fields.length);
    expect(s.list.RootFolderServerRelativeUrl).toBe('/sites/x/Lists/Synthetic');
    expect((await c.previewItems({ site, listId: P }, { top: 25, fields: ['Title'] })).items).toHaveLength(1);
  });
});

describe('same-origin path construction (audit)', () => {
  const plan = restPlan.fields(guid(1000));
  it('prefixes a validated site path and never produces a host', async () => {
    const { toSameOriginPath } = await import('../src/core/connectors/bridge/connector');
    expect(toSameOriginPath('/sites/Projects', plan)).toBe(`/sites/Projects${plan}`);
    expect(toSameOriginPath('/', plan)).toBe(plan);
    expect(toSameOriginPath('/sites/Project%20X/', plan)).toBe(`/sites/Project%20X${plan}`);
    expect(toSameOriginPath('/sites/a/b', plan)).toBe(`/sites/a/b${plan}`);
  });
  it('rejects absolute URLs, protocol-relative hosts, traversal, encoded dots/slashes, backslashes and unlisted plans', async () => {
    const { toSameOriginPath } = await import('../src/core/connectors/bridge/connector');
    for (const site of ['https://evil.example.com/sites/x', '//evil.example.com/sites/x', '/sites/../x', '/sites/%2e%2e/x', '/sites/a%2Fb', '/sites/a%5Cb', '/sites\\x', 'sites/x', '/sites//x', '/sites/x y', '/sites/x?y=1', '/sites/x#f']) {
      expect(() => toSameOriginPath(site, plan), site).toThrow();
    }
    expect(() => toSameOriginPath('/sites/x', '/_api/web/currentuser')).toThrow();
    expect(() => toSameOriginPath('/sites/x', 'https://evil.example.com/_api/web/lists?$select=Id&$expand=RootFolder&$top=5')).toThrow();
  });
});
