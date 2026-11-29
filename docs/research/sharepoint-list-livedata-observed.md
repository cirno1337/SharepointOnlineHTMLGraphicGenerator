# SharePoint List LiveData: observed contract (L1, in progress)

Status: **research only, paused at a STOP condition** (broad data delivery, see section 6). Nothing is implemented: the Live SharePoint List mode stays "Experimental, contract not yet verified" (D-030). Evidence classes as in `docs/research/live-excel-contract-observed.md`. Ledger: `docs/testing/sharepoint-list-livedata-experiments.md`.

Aliases: tenant `tenant-A`, site `site-A`, list `SYNTHETIC_LIST_A` (the synthetic list approved for Browser Bridge tests, 23 items, 89 fields of which 12 visible). No host, site path, list id, field name of custom columns, item value or account is recorded here.

## 1. Microsoft-documented (unchanged)
HTML Pages support live data from SharePoint lists and Excel; arbitrary fetch and outbound API calls are blocked (`MICROSOFT_DOCUMENTED`, see `microsoft-documentation-2026-11-26.md`). The live-data authoring contract itself is **not** documented.

## 2. Control page (L1-01)
Created with the SharePoint Copilot pane in Site Pages ("Create an HTML page ... using the SharePoint list <url> as live data ..."). Copilot used its built-in `page-creation` skill and, before saving, showed a "Share linked content" card offering to create view-only links for the list. The user approved Continue (the first card expired unanswered, as in the Excel lab). Copilot then reported that SharePoint **could not create a live-data view link for the source** and that viewers need direct access to the list. No sharing link was created by this step as far as Copilot reported (`TENANT_OBSERVED_ONCE`; not independently verified on the list's sharing settings).

View mode: total-records KPI 23 (equals the list's item count), per-status KPIs that sum to 23, a table of three columns, a "Loaded <time>" line and a **Refresh** button. No SharePoint warning. `TENANT_OBSERVED_ONCE`.

## 3. Stored page (read-only, in the browser)
- `<meta name="ms-sp-authoring-source" content="agent">` present.
- Two scripts: one `application/json` with class `ka-livedata-manifest` (the Excel pages used the same class), one inline classic script. No CSP meta.
- Manifest (sanitized), one entry:

| Property | Observed type | Apparent purpose | Required | Sensitive |
|---|---|---|---|---|
| `kind` | string, value `"list"` | source type (Excel pages had no `kind`) | UNKNOWN | no |
| `spItemUrl` | string, shape `list:https://<host>/sites/<site>/<listId>` | source key; also the `__LD_RESULTS__` lookup key | UNKNOWN | yes (host, site, list id) |
| `webUrl` | string, `https://<host>/sites/<site>` | web of the list | UNKNOWN | yes |
| `listId` | string, GUID | list id (same GUID as in `spItemUrl`) | UNKNOWN | yes |
| `label` | string | display label (the list's name) | UNKNOWN | low |

  No field list, view, filter, row limit or `$select` in the manifest. Excel's observed manifest carried `spItemUrl`, `fileName`, `filePath`, `label`, `cslViewLink`; the list manifest has none of `fileName`, `filePath`, `cslViewLink`. Similar names are not assumed to mean the same.
- The runtime keeps the same entries in a `CONFIG.items` object, reads `window.__LD_RESULTS__[spItemUrl]` and builds `{label, content, format, metadata, error, errorCode}`. For `format === 'rows'` it parses `content` as JSON `{headers: [], rows: [[...]]}` with **positional** row arrays and re-keys rows by header. A missing entry yields `errorCode: 'no-results'`.
- Refresh: `window.parent.postMessage({ type: 'ka-html-viewer-refresh' }, '*')` (code comment: asks the host to reload the frame, which re-runs the prefetch). `TENANT_OBSERVED_ONCE` for lists (same message as the Excel pages, not assumed from them).
- Network: no `fetch`, `XMLHttpRequest`, `WebSocket`, `EventSource`, Graph or `_api` use, no `localStorage` in the page code. The data reached the page anyway, so the host delivered it (`TENANT_OBSERVED_ONCE`).

## 4. Uploaded copy (L1-02): PASS
The stored bytes uploaded unchanged as a new page through Site Pages > Create or upload > Upload HTML page (stored 34 bytes smaller, as with Excel pages) rendered the same KPIs and table in view mode. **An externally uploaded page with a list manifest receives host-prefetched list data.** `TENANT_OBSERVED_ONCE`. Strategically important for Studio.

## 5. Observed result shape (L1-03 probe page)
A new page with only `render()` replaced by a probe that prints counts and types (no values) showed:
- `__LD_RESULTS__` has 1 key, the manifest's `spItemUrl` (prefix `list:`).
- Result object properties: `spItemUrl`, `format`, `content` only; **no `metadata`, `error` or `errorCode`** on success.
- `format`: `"rows"`. `content`: a string of about 19.7 thousand characters, JSON with exactly `headers` and `rows`.
- `headers`: **78** names, all distinct, **internal names** (no spaces; 4 contain `_x00`; 25 start with `_` or `OData_`), including base and system fields such as `ID`, `ContentType`, `Created`, `Modified`, `Author`, `Editor`, `_UIVersionString`, `Attachments`, `_ModerationStatus`, `GUID`, `LinkTitle`, `LinkTitleNoMenu`, `DocIcon`, `ComplianceAssetId`, `_ComplianceTag`, `AppAuthor`, `AppEditor`.
- `rows`: **23** (all items), each a positional array of 78 cells. Every cell is a **string** (1,794 cells, empty strings for no value); no numbers, booleans, nulls or objects. Person columns (`Author`, `Editor`) arrive as strings (whether display names or e-mail addresses was not checked).
- Shape-faithful synthetic examples: `tests/fixtures/livedata-list/` (to be added; no real values).

## 6. Security significance (STOP condition)
The host delivered **every item and 78 of the list's fields**, including hidden, system and person fields, to a page whose manifest names no fields and whose code uses three columns. This is broader than any Studio design-time read (Studio reads at most 25 rows of selected fields). Under the L1 rules ("LiveData delivers unexpectedly broad sensitive data") the experiments were **stopped** here pending the user's decision. Open questions before any Studio use: whether person cells carry e-mail addresses; whether large lists are capped (no limit was visible at 23 items); whether the viewer's own permissions are enforced (L1 permission protocol, not run); whether item-level permissions are honoured.

## 7. Not yet done
Marker, manifest-removal and minimum-manifest variants; Studio Interactive Safe CSP; edit-mode check; synthetic parser fixtures; permission and freshness protocols (prepared only); StudioDataSet mapping. See the ledger.
