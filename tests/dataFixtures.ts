import { NativeListSchemaSchema, type NativeItem, type NativeSharePointListSchema } from '../src/core/sharepoint/native';

/** Synthetic tenant values only: reserved host name, fake GUIDs. Never a real tenant. */
export const FIXTURE_HOST = 'contoso.sharepoint.com';
export const FIXTURE_SITE_URL = 'https://contoso.sharepoint.com/sites/Projects';
export const FIXTURE_LIST_ID = '11111111-2222-4333-8444-555555555555';
export const FIXTURE_LIST_URL = `${FIXTURE_SITE_URL}/Lists/Issues/AllItems.aspx`;

const g = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;

export function fixtureNativeSchema(): NativeSharePointListSchema {
  return NativeListSchemaSchema.parse({
    list: { Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolderServerRelativeUrl: '/sites/Projects/Lists/Issues' },
    fields: [
      { Id: g(1), InternalName: 'ID', Title: 'ID', TypeAsString: 'Counter', ReadOnlyField: true, Required: false, EnforceUniqueValues: false, Indexed: true },
      { Id: g(2), InternalName: 'Title', Title: 'Title', TypeAsString: 'Text', Required: true, MaxLength: 255 },
      { Id: g(3), InternalName: 'Status', Title: 'Status', TypeAsString: 'Choice', Choices: { results: ['New', 'Active', 'Blocked', 'Done'] } },
      { Id: g(4), InternalName: 'Tags', Title: 'Tags', TypeAsString: 'MultiChoice', Choices: ['A', 'B', 'C'] },
      { Id: g(5), InternalName: 'Priority', Title: 'Priority', TypeAsString: 'Number' },
      { Id: g(6), InternalName: 'Budget', Title: 'Budget', TypeAsString: 'Currency', CurrencyLocaleId: 1033 },
      { Id: g(7), InternalName: 'DueDate', Title: 'Due date', TypeAsString: 'DateTime', DisplayFormat: 0 },
      { Id: g(8), InternalName: 'Reviewed', Title: 'Reviewed', TypeAsString: 'DateTime', DisplayFormat: 1 },
      { Id: g(9), InternalName: 'Author', Title: 'Created By', TypeAsString: 'User', FromBaseType: true, ReadOnlyField: true },
      { Id: g(10), InternalName: 'Owners', Title: 'Owners', TypeAsString: 'UserMulti', AllowMultipleValues: true },
      { Id: g(11), InternalName: 'Project', Title: 'Project', TypeAsString: 'Lookup', LookupList: g(900), LookupField: 'Title' },
      { Id: g(12), InternalName: 'Related', Title: 'Related', TypeAsString: 'LookupMulti', AllowMultipleValues: true, LookupList: g(900), LookupField: 'Title' },
      { Id: g(13), InternalName: 'Done', Title: 'Done', TypeAsString: 'Boolean' },
      { Id: g(14), InternalName: 'Link', Title: 'Link', TypeAsString: 'URL' },
      { Id: g(15), InternalName: 'Photo', Title: 'Photo', TypeAsString: 'Thumbnail' },
      { Id: g(16), InternalName: 'Notes', Title: 'Notes', TypeAsString: 'Note', RichText: false },
      { Id: g(17), InternalName: 'Description', Title: 'Description', TypeAsString: 'Note', RichText: true },
      { Id: g(18), InternalName: 'Attachments', Title: 'Attachments', TypeAsString: 'Attachments' },
      { Id: g(19), InternalName: 'Place', Title: 'Place', TypeAsString: 'Location' },
      { Id: g(20), InternalName: 'Dept', Title: 'Department', TypeAsString: 'TaxonomyFieldType', TermSetId: g(901) },
      { Id: g(21), InternalName: 'Score', Title: 'Score', TypeAsString: 'Calculated', ResultType: 'Number' },
      { Id: g(22), InternalName: 'Mystery', Title: 'Mystery', TypeAsString: 'Calculated' },
      { Id: g(23), InternalName: 'Folder', Title: 'Folder', TypeAsString: 'Computed' },
      { Id: g(24), InternalName: 'Weird', Title: 'Weird', TypeAsString: 'SomethingNew' },
      { Id: g(25), InternalName: 'SecretHidden', Title: 'Hidden', TypeAsString: 'Text', Hidden: true },
      { Id: g(26), InternalName: '_UIVersionString', Title: 'Version', TypeAsString: 'Text', FromBaseType: true },
      { Id: g(27), InternalName: 'FileSystemObjectType', Title: 'Item Type', TypeAsString: 'FileSystemObjectType', FromBaseType: true },
      { Id: g(28), InternalName: 'ViaKind', Title: 'Via kind', FieldTypeKind: 9 },
    ],
  });
}

const STATUSES = ['New', 'Active', 'Blocked', 'Done'];
export function fixtureItems(n = 60): NativeItem[] {
  return Array.from({ length: n }, (_, i) => ({
    ID: i + 1,
    Title: `Issue ${i + 1}`,
    Status: STATUSES[i % 4],
    Tags: { results: i % 2 ? ['A'] : ['A', 'C'] },
    Priority: String((i % 5) + 1),
    Budget: 1000 + i,
    DueDate: `2026-${String((i % 12) + 1).padStart(2, '0')}-15T08:00:00Z`,
    Reviewed: '2026-03-02T09:30:00Z',
    Author: { Title: 'Alex Example', EMail: 'alex@example.com', Name: 'i:0#.f|membership|alex@example.com' },
    Owners: { results: [{ Title: 'Sam Sample' }, { Title: 'Kim Test' }] },
    Project: { Title: 'Apollo', Id: 7 },
    Related: [{ Title: 'Beta' }],
    Done: i % 3 === 0,
    Link: { Url: 'https://example.com/x', Description: 'x' },
    Notes: 'plain',
    Description: '<div onclick="x()">Hello <b>world</b><script>alert(1)</script></div>',
    Place: { DisplayName: 'Warsaw' },
    Dept: { Label: 'Sales', TermGuid: g(5000) },
    Score: 12.5,
  }));
}
