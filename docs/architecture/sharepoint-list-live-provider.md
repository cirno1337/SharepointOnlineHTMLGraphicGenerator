# SharePoint List LiveData provider (EXPERIMENTAL)

Status: `LOCALLY_IMPLEMENTED`, `LOCALLY_TESTED`, `TENANT_VALIDATED_ONCE` (L2-RB-01 and L2-PERM, 2026-11-30, one tenant). Not production-ready. Projection is for component isolation and correctness; it does not stop SharePoint from delivering other readable fields to the page runtime. Off by default; `VITE_EXPERIMENTAL_LIST_LIVE=true` enables configuration and export after the explicit acknowledgement and normal validation (D-034). Evidence: contract and permission isolation `TENANT_OBSERVED_ONCE`, tenant provider `TENANT_VALIDATED_ONCE`, product `EXPERIMENTAL_WORKING_FEATURE`. Contract revision `observed-2026-11-list-r1`, evidence `TENANT_OBSERVED_ONCE` (`docs/research/sharepoint-list-livedata-observed.md`). Microsoft documents list live data as a capability of HTML Pages (`MICROSOFT_DOCUMENTED`); the contract itself is undocumented.

## Pipeline
```
window.__LD_RESULTS__            (host-injected, untrusted)
  -> lookupListResult(spItemUrl)          list/parse.ts
  -> parseListResult (format "rows")      list/parse.ts   bounded, inert strings, sanitized host code
  -> projectListLiveData(approved, schema) list/project.ts default deny: approved ∩ schema ∩ delivered
  -> coerceLiveValue                      list/coerce.ts  strict invariant number / ISO date / true-false-1-0
  -> StudioRecord[] (approved fields only)
  -> resolveData (mode 'live')            data/viewModel.ts  shared filters, sorts, aggregations
  -> table / KPI / cards view models      data/viewModel.ts  (interactive table: data/interactiveTable.ts)
  -> DOM with textContent only            list/runtime/entry.ts
```
The page runtime is the same TypeScript, bundled into one IIFE by `npm run runtime:list` (Vite library build, not minified) and committed as `list/runtime.generated.ts`; a unit test rebuilds it and fails on drift. The exporter emits it only when the page has a live list component; Excel-only exports are byte-identical to before. The validator accepts an Interactive Safe page only when every executable script equals the Excel runtime or the List runtime (each at most once) and every manifest entry has exactly one of the two observed shapes.

## Source model
`DataSource.live = { kind: 'sharepoint-list-livedata', webUrl, listId, acknowledgedExperimental, lastValidatedAt? }`. `webUrl` must be `https://<tenant>.sharepoint.com/sites|teams/<path>`, `listId` a GUID; `spItemUrl` is derived (`list:<webUrl>/<listId>`), never typed. `toListLiveSource()` returns the `SharePointListLiveSource` view (`capability: experimental`, `contractRevision`, approved fields). Identifiers are tenant-sensitive: they appear in the project file and in the exported manifest only (validation warns), and diagnostics use `maskListLive()` (`con***.sharepoint.com/…/1111…`).

## Manifest (minimum observed entry)
`{"kind":"list","spItemUrl":"list:<webUrl>/<listId>","webUrl":"<webUrl>","listId":"<listId>"}`. Never emitted: `label`, `ms-sp-authoring-source`, `cslViewLink`, a sharing link, credentials, any other field. List entries follow the Excel entries in the same `ka-livedata-manifest` array; each component's placeholder carries its entry index.

## Data at rest (release-blocking invariant)
Live mode: `List records are loaded by SharePoint when the page opens. Studio does not embed list rows in the HTML file.` The export contains only the manifest, the component configuration (incl. filter values, which are CONFIGURATION_VALUE), the minimal schema facts of the needed fields and the runtime. No ROW_DATA_VALUE: no rows, sample rows, person or lookup values from samples, previous or cached results, hidden or system values. Projects never keep rows for live components (`projectAtRest` on save and load; switching to Live drops a snapshot). Snapshot mode is different on purpose: rows are embedded only after the informed confirmation and labelled "Data is embedded in this HTML file and will not automatically update." Enforced by `tests/zero-data-at-rest.test.ts`.

## Placeholder and configuration
Each live component exports `<section data-sphs-list-live="table|kpi|cards" data-sphs-cfg="…">` where the HTML-escaped JSON holds the component configuration (never a snapshot) and minimal schema facts of **only the fields it needs**. No other column name, no row, no identifier.

## States
`LIVE`, `LOADING` (initial markup), `NO_PREFETCH` (shown with the editor message; SharePoint edit mode delivers no LiveData and URL detection is not relied on), `NOT_DELIVERED` (a "rows" result without readable content: observed for a viewer without list access), `NO_ROWS_DELIVERED` (headers but zero rows: ambiguous, never shown as an empty list), `HOST_ACCESS_DENIED` (host error code matching denied/forbidden/401/403/access), `HOST_ERROR`, `UNSUPPORTED_FORMAT`, `MALFORMED_DATA`, `FIELD_MISSING`, `TYPE_WARNING`, `PAYLOAD_TOO_LARGE`, `ERROR_WITHOUT_FALLBACK`. There is no data fallback in Live mode (data at rest); `SNAPSHOT_FALLBACK` is retired. Each component fails on its own. Viewers never see the host message, payload or identifiers.

## Limits (Studio safety limits, not SharePoint limits)
Content 5 MB, 500 headers, 5,000 rows, 20,000 characters per value, 250,000 projected cells; warnings at 500 and 2,000 rows, 150 delivered fields and 80 % of the content limit. Tables render at most 25 rows (static) or one page of 10/25/50 (interactive); cards at most 12; charts at most 12 categories.

## Refresh
The observed fixed message `window.parent.postMessage({ type: 'ka-html-viewer-refresh' }, '*')`, an 8 s shared cooldown, no polling. Labels: "Loaded from SharePoint at …" and "Recent list changes may take time to appear."

## Editor
Flagged builds offer the Live SharePoint List export mode, a source configuration form (site address, list id, acknowledgement and the projection, volume, permission and identifier notices) and a **mock** LiveData preview built from memory-only sample rows (labelled "Mock LiveData preview"). Default builds keep the option disabled.

## Not implemented
Lookup, multi-value, URL, image, location and taxonomy parsing (string-only with a warning until observed); localized number/date parsing; interactive tables outside live mode; any automatic tenant upload.

## Chart page component (dataChart, 2026-11-30)
`dataChart` groups the rows by one column and draws a bar, line or doughnut chart of a count, or of a sum, average, minimum or maximum of a number column (at most 12 groups). The chart is built once as a neutral element tree (`chartTree`, `src/core/export/renderChart.ts`): an export serializes it to escaped HTML (snapshot or design preview in Studio), and the List runtime turns the same tree into DOM with `createElement`/`createElementNS`, `setAttribute` and text nodes only. Every chart has a figure caption, an SVG title and description, a text summary with provenance ("Drawn from the LiveData rows SharePoint currently delivered to you …") and, by default, a data table. In live mode the placeholder carries configuration only (ZERO_DATA_AT_REST covers the chart); the runtime states are the same as for the other components (NOT_DELIVERED, NO_ROWS_DELIVERED and so on, never an empty chart). No Chart.js, no CDN, no network.

## Regional interpretation profile (experimental, D-036)
LiveData strings were observed once in site-formatted form (L2-TYPES). A List LiveData source can carry a `RegionalProfile` (`src/core/data/types.ts`): locale id, date order, date and time separators, 12/24-hour time, decimal and thousands separators, digit grouping, negative sign, observed boolean labels, and time zone metadata, each fact with its evidence. It is built from the SharePoint REST responses of `/_api/web/RegionalSettings` and `/_api/web/RegionalSettings/TimeZone` (property names as SharePoint Online returns them and as listed on Microsoft's `Microsoft.SharePoint.Client.RegionalSettings`, `TimeZone` and `TimeZoneInformation` reference pages). Microsoft does not document what the numeric `DateFormat` values mean: only the observed value 1 (with LocaleId 2057 and DD/MM/YYYY LiveData) is mapped, to day-month-year; any other value leaves the date order unknown.

Parsing (`src/core/livedata/list/regional.ts`) returns `{ rawValue, parsedValue?, confidence: exact | regional-profile | ambiguous | unsupported, warning? }` and never destroys the raw string:
- DateTime: ISO is exact; with a day-month-year, 24-hour profile, `DD/MM/YYYY HH:mm` (two-digit parts, as observed) becomes a **civil** value `YYYY-MM-DDTHH:mm` (no Z, no offset, never labelled UTC). Real calendar dates only (leap years, no roll-over), hours 00 to 23, minutes 00 to 59. No `Date.parse` on regional strings. Civil values compare, filter, bucket and aggregate as wall-clock values; every component that shows one says the time zone is not verified.
- Date-only: ISO only (regional date-only values are unobserved).
- Number: the whole string must match the profile's format (optional "-", groups of three or no grouping, optional decimal part); malformed grouping, spaces, other signs, exponents, more than 15 significant digits, NaN and Infinity are refused. Without a profile, a grouped number is ambiguous text.
- Boolean: invariant true/false and 1/0; the profile's observed labels ("Yes"/"No" for locale 2057 only); other words stay text.
- Lookup: experimental single `id;#display` keeps the display text only (the id is dropped); every other lookup shape stays text. No multi-lookup.
- Person stays display text; multi-person stays unverified text.

The page runtime receives only the parsing facts (no evidence text, no time zone description, no retrieval time) inside the component configuration. Studio does not retrieve the settings itself: the Browser Bridge allow-list has no shape for them (see the proposal below), so the author pastes the responses (JSON or the XML a browser shows) into the List LiveData source settings.

Proposed Browser Bridge read operation (NOT added; needs approval and a new allow-list audit):
- `SITE_REGIONAL_SETTINGS`: `GET /_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign`
- `SITE_TIME_ZONE`: `GET /_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information`
Both are site-scoped, read-only and return no user identity.

## Automatic regional settings (D-038)
When a list schema is loaded through the Edge session, Studio also reads the site's regional settings and time zone through the two approved Browser Bridge operations and stores a `RegionalProfile` on the data source (`source.regional`; a profile from the morning builds inside `live` is still read and moves on the next save). Pasting the responses remains an Advanced/Offline fallback; a discovered profile replaces a pasted one. The profile keeps the **site time zone** as `siteTimeZoneMetadata` and, separately, `liveDataTimeZoneSemantics: "unknown"`: the site's time zone does not establish in which zone LiveData writes its date-time strings, so no time is converted and no Z is appended. DateFormat 1 maps to DMY (TENANT_OBSERVED_ONCE); every other code leaves the date order unknown.
