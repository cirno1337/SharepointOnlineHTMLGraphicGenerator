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


## M6-B verification: read-only REST from an authenticated browser session (2026-11-27)

Environment: SharePoint Online, one tenant, the AUTHOR browser session (a site collection administrator, so this verifies **shapes and connector behavior only**, never ordinary-user permissions). Target: an ordinary custom list (`BaseTemplate` 100, three items, 103 fields of which 43 visible) that the user chose as test data; its name, ids and values are not recorded. Five GET requests, all same-origin relative paths, `Accept: application/json;odata=nometadata`, each checked against the code allow-list (`assertReadOnlyRelativeGet`) before it ran. No POST, no `$batch`, no `contextinfo`, no digest, no permission or sharing endpoint, no cookies, tokens, headers or HAR read; nothing written to disk or Git.

### Requests executed (sanitized shapes)
1. `GET /_api/web/lists?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=500` (site inventory).
2. `GET /_api/web/lists(guid'<id>')?$select=...&$expand=RootFolder` (list metadata).
3. `GET /_api/web/lists(guid'<id>')/fields?$top=1000` (fields collection).
4. `GET /_api/web/lists(guid'<id>')/items?$top=25&$select=<15 fields, people and lookups as X/Title>&$expand=<those>` (twice, once to read the person shape).
A web-identity GET (`/_api/web`) is **not** in the four-shape allow-list and was not executed; it is not needed because list identity comes from the lists collection.

### Verified
- All requests returned HTTP 200 JSON with the results in a `value` array (no `d`/`results` wrapper in nometadata mode) and **no next link**: 107 lists, 103 fields, 3 items.
- Lists: `Id`, `Title`, `ItemCount`, `Hidden`, `BaseTemplate` and `RootFolder.ServerRelativeUrl` (a string path) present on every list.
- **The fields-collection GET shape works** (previously UNVERIFIED). Property names confirmed: `Id` (GUID string), `InternalName`, `Title`, `TypeAsString`, `FieldTypeKind` (number), `Required`, `Hidden`, `ReadOnlyField`, `Sealed`, `Indexed`, `EnforceUniqueValues`, `FromBaseType` (booleans) and `SchemaXml` (string, at most 5.7 KB) on all 103 fields; `AllowMultipleValues`, `LookupList`, `LookupField` on Lookup and User fields; `Choices` as an **array of strings** on Choice fields; `RichText` (boolean) on Note fields; `MaxLength` on Text; `DisplayFormat` (number); `SelectionMode` (number) on User fields; `CurrencyLocaleId` (number) even on a plain Number column.
- Property differences from the assumptions: **`UserSelectionMode` does not exist** (`SelectionMode` does); `Decimals` and `Format` are **not properties** (decimals and date/choice format live in `SchemaXml` attributes such as `Decimals="2"`, `Format="DateOnly"`); `ResultType` is not a property (a Calculated column reports `OutputType`, a FieldType number, observed `2` = Text, and `ResultType="Text"` in its schema XML); `TermSetId` absent in this list. Many extra properties exist (for example `CustomFormatter`, which is column-formatting JSON and is never read or interpreted).
- Items: both `Id` and `ID` are present; dates are ISO strings in UTC with a `Z` suffix; empty values are `null`; **an empty lookup is absent from the item** (not null); a person selected as `Author/Title` with `$expand` arrives as `{ "Title": "<display name>" }` only (no e-mail, login or claims); booleans are JSON booleans; Choice values are strings; Number values were all null in this list.
- Field types actually observed: Text, Note, Number, Integer (hidden), Boolean, DateTime (date and time only), Choice, User, Lookup, Calculated (Text result), Attachments, Computed, Counter, Guid, File, ModStat, ContentTypeId. All 103 fields parse under the Studio native schema.
- **UNVERIFIED_IN_TENANT** (not on this list): Currency, MultiChoice, UserMulti, LookupMulti, URL, Image/Thumbnail, Location, Taxonomy, date-only columns (so `DisplayFormat` 0, the `DateOnly` format of a plain DateTime column and the behavior of non-null lookup, number and multi-value item values are still unobserved), items beyond one page, and error responses (none occurred naturally; none were provoked).

### Date and time
Date-time columns return ISO UTC with `Z`; null for empty. Date-only values were not observed, so the `date-timezone` warning stays.

### Corrections made from the observations
Calculated result types now also read `OutputType`; number decimals and percentage are read from the schema XML and `ShowAsPercentage`; `SchemaXml` is truncated instead of failing a field; SharePoint-maintained base columns (read-only base columns other than ID, Created, Modified, Author, Editor) and the `_ColorHex0`/`_ColorTag0`/`_Emoji0` formatting helpers are classified as system fields; a same-origin path builder (`toSameOriginPath`) was added so the in-tab executor can only receive a site path plus an allow-listed plan path. Regression tests use synthetic shape-faithful fixtures (`tests/data-rest-shapes.test.ts`).

### CLI comparison
The real CLI could not be run (see `docs/connectors/m365-cli.md`: `BLOCKED_BY_CLI_AUTH_SETUP`), so every "CLI shape" entry is **UNKNOWN**; the CLI parsers remain compatible with the REST shapes because the CLI calls the same service, which is a hypothesis.
