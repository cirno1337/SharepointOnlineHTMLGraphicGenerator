# SharePoint list discovery: verified references (M0)

Read 2026-11-27 from Microsoft Learn and the CLI for Microsoft 365 documentation. Everything marked **UNVERIFIED** was not confirmed by a page read in this session and is treated as a hypothesis until the controlled tenant discovery (M6). Design-time only: nothing here is used by exported HTML.

## Status of the platform
- "SharePoint Add-ins reached end of life in SharePoint Online on April 2, 2026." and "This retirement does not retire SharePoint REST APIs, CSOM, JSOM, or SharePoint Framework (SPFx)." (retirement-announcement-for-add-ins, ms.date 2026-10-25). Read-only REST discovery remains supported; it must not depend on Add-in authentication.
- Microsoft documents LiveData for SharePoint Lists and Excel in HTML Pages, but arbitrary fetch and outbound calls from HTML Pages stay unsupported (see `microsoft-documentation-2026-11-26.md`). This milestone therefore never makes exported HTML call any API.

## Documented REST endpoints used (GET only)
Sources: `working-with-lists-and-list-items-with-rest`, `get-to-know-the-sharepoint-rest-service`, `use-odata-query-operations-in-sharepoint-rest-requests`, `determine-sharepoint-rest-service-endpoint-uris` (all under learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins/).
| Purpose | Endpoint (relative to the site URL) | Status |
|---|---|---|
| Web identity | `/_api/web` | documented |
| All lists | `/_api/web/lists` | documented |
| List by GUID | `/_api/web/lists(guid'{list_guid}')` | documented |
| List by title | `/_api/web/lists/GetByTitle('List Title')` | documented |
| List fields | `.../lists/getByTitle('Announcements')/fields` (path form appears in the endpoint-URI page only) | path form documented, a full GET example was not read: **UNVERIFIED as a complete example** |
| List items | `.../items`, `.../items?$top=10`, `.../items?$select=...&$expand=...` | documented |
| List by server-relative URL | `GetList(@listUrl)` appears only as a POST `RenderListDataAsStream` example | **UNVERIFIED as a GET**; Studio instead lists lists with `RootFolder/ServerRelativeUrl` selected and matches the path locally |
Headers: the pages use `Accept: application/json;odata=verbose`; `application/json;odata=nometadata` appears in several examples but its semantics are not explained: Studio sends `application/json;odata=nometadata` and its parsers also accept the verbose `{results: []}` and `d` wrappers. Query options verified: `$select`, `$expand` (one level; "Bulk expansion and selection of related items isn't supported"), `$top`, `$orderby`, `$skiptoken`. "The `$skip` query option does not work with queries for SharePoint list items." Default list-item page: "the first 100 items". `__next` and the 5,000-item threshold were not on the pages read (**UNVERIFIED**; Studio sets `$top` explicitly and never follows paging beyond its cap).

## Field types
`FieldType` enumeration (Microsoft.SharePoint.Client.FieldType, learn.microsoft.com/dotnet/api/microsoft.sharepoint.client.fieldtype), verified: Invalid 0, Integer 1, Text 2, Note 3, DateTime 4, Counter 5, Choice 6, Lookup 7, Boolean 8, Number 9, Currency 10, URL 11, Computed 12, Threading 13, Guid 14, MultiChoice 15, GridChoice 16, Calculated 17, File 18, Attachments 19, User 20, Recurrence 21, CrossProjectLink 22, ModStat 23, Error 24, ContentTypeId 25, PageSeparator 26, ThreadIndex 27, WorkflowStatus 28, AllDayEvent 29, WorkflowEventType 30, Geolocation 31, OutcomeChoice 32, MaxItems 33. The page gives no per-member descriptions.
The REST `Field` resource page and its property names (`InternalName`, `Title`, `TypeAsString`, `FieldTypeKind`, `Required`, `ReadOnlyField`, `Hidden`, `Sealed`, `Indexed`, `EnforceUniqueValues`, `MaxLength`, `Choices`, `LookupList`, `LookupField`, `AllowMultipleValues`, `CurrencyLocaleId`, `DisplayFormat`, `RichText`, `TermSetId`, `SchemaXml`) could **not** be reached in this session: they are **UNVERIFIED**. Studio's reader is deliberately tolerant (unknown or missing properties are ignored and produce a warning, never a guess) and the mapping prefers the string `TypeAsString` with `FieldTypeKind` as a fallback. The names are checked against a real list in M6.

## CLI for Microsoft 365 (documented, v12.0.0 docs, repository main 12.1.0)
- npm package `@pnp/cli-microsoft365`, MIT license, binaries `m365` and `microsoft365`. README: "tested with Node.js versions 22 and 26"; no `engines` field, so no minimum Node version is documented (**UNVERIFIED**). Not bundled by Studio.
- `m365 version` is documented (the example output looks stale); `m365 --version` is **not** documented, so Studio probes with `m365 version`.
- `m365 status` options `--query`, `-o, --output [json|text|csv|md|none]` (default json). Example output has `connectionName`, `connectedAs`, `authType`, `appId`, `appTenant`, `cloudType`. "If you are not connected, the command will return `false`."
- `m365 login` supports `--authType` (certificate, deviceCode, password, identity, federatedIdentity, browser, secret; default deviceCode), `--appId`, `--tenant`, `--cloud`, `--connectionName`. Studio never runs login itself; it only shows guidance (`m365 login --authType deviceCode` or `browser`).
- Token storage: connection info in unencrypted JSON files in the home directory (`.cli-m365-connection.json`, `.cli-m365-all-connections.json`); the MSAL token cache lives in the OS credential store (macOS Keychain, Windows DPAPI, Linux libsecret, plaintext fallback if libsecret is missing). **Studio never reads either.** No documented option avoids the CLI reading its own cache, which is fine: only the CLI process does.
- Commands and flags used (verbatim from the docs):
  - `m365 spo web get --url <url> [--output json]` (required `-u, --url`)
  - `m365 spo list list --webUrl <webUrl> [--properties "Id,Title,RootFolder/ServerRelativeUrl"] [--filter ...]`
  - `m365 spo list get --webUrl <webUrl> (--id | --title | --url | --default) [--properties ...]` (note `--url`, not `--listUrl`)
  - `m365 spo field list --webUrl <webUrl> (--listTitle | --listId | --listUrl)`
  - `m365 spo listitem list --webUrl <webUrl> (--listId | --listTitle | --listUrl) [--fields a,b] [--pageSize n] [--pageNumber n]` (pageSize default 5000; pageNumber is 0-based; without paging it returns all items; there is no `--id`/`--title` flag)
- Exit codes on error are **not documented**: Studio treats a non-zero exit, a non-JSON body or a timeout as failure and classifies the error from sanitized stderr.
- `m365 request` accepts any URL with a bearer token for it and no host allow-list was found (**UNVERIFIED that none exists**). Studio does **not** use it.
