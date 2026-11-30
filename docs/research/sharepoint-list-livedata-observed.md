# SharePoint List LiveData: observed contract (L1, in progress)

Status: **`LIST_LIVEDATA_CONTRACT_OBSERVED`** (research only; observed once in one tenant). The experiments paused once at the broad-data STOP condition (section 6) and continued after the user decided that whole-list delivery is acceptable for the intended use. Nothing is implemented: the Live SharePoint List mode stays "Experimental, contract not yet verified" (D-030). Evidence classes as in `docs/research/live-excel-contract-observed.md`. Ledger: `docs/testing/sharepoint-list-livedata-experiments.md`.

Aliases: tenant `tenant-A`, site `site-A`, list `SYNTHETIC_LIST_A` (the synthetic list approved for Browser Bridge tests, 23 items, 89 fields of which 12 visible). No host, site path, list id, field name of custom columns, item value or account is recorded here.

## 1. Microsoft-documented (unchanged)
HTML Pages support live data from SharePoint lists and Excel; arbitrary fetch and outbound API calls are blocked (`MICROSOFT_DOCUMENTED`, see `microsoft-documentation-2026-11-26.md`). The live-data authoring contract itself is **not** documented.

## 2. Control page (L1-01)
Created with the SharePoint Copilot pane in Site Pages ("Create an HTML page ... using the SharePoint list <url> as live data ..."). Copilot used its built-in `page-creation` skill and, before saving, showed a "Share linked content" card offering to create view-only links for the list. The user approved Continue (the first card expired unanswered, as in the Excel lab). Copilot then reported that SharePoint **could not create a live-data view link for the source** and that viewers need direct access to the list. A read-only check afterwards showed the list still inherits its permissions (`HasUniqueRoleAssignments: false`, which a sharing link would have broken) and its item count and last item change were unchanged. `TENANT_OBSERVED_ONCE`.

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
- Person columns: a second probe counted, without showing values, `Author`, `Editor`, `AppEditor` non-empty in 23 of 23 rows and `AppAuthor` in 22; **no cell contained `@` or `;#`**, none numeric, average length 19 to 24: display names, not e-mail addresses or lookup pairs (`TENANT_OBSERVED_ONCE`).
- Shape-faithful synthetic examples: `tests/fixtures/livedata-list/` (invented names and values).

## 5b. Variants (one change each, new pages, view mode)
| Variant | Result | Page/host message |
|---|---|---|
| marker `ms-sp-authoring-source` removed | PASS (same KPIs) | none |
| manifest script removed | FAIL | page: "No prefetched result for list:..." |
| manifest without `kind` | FAIL, host error | SharePoint banner "Something went wrong. We couldn't display this content."; page: "Could not derive driveId from spItemUrl" (the host then treats the entry as a file) |
| manifest without `label` | PASS | none |
| manifest without `listId` | FAIL | "No prefetched result" |
| manifest without `webUrl` | FAIL | "No prefetched result" |
| manifest without `spItemUrl` | FAIL | "No prefetched result" (the page looks the result up by `spItemUrl`; whether the host fetched anything is UNKNOWN) |
| manifest with only `spItemUrl` | FAIL, host error | same as without `kind` |
| Studio Interactive Safe CSP meta added (`default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data:`) | PASS | none |

So, observed once: the manifest is causal; the minimum working entry is `kind: "list"`, `spItemUrl`, `webUrl` and `listId` (`label` optional); the authoring marker is not required; Studio's Interactive Safe CSP does not block list LiveData.

## 5c. Edit mode
Edit mode on an uploaded copy: SharePoint banner "Live data isn't available while editing, so some content may not appear." and the page's "No prefetched result". Left with Discard edits; the stored file kept its size and modification time and was not checked out. `TENANT_OBSERVED_ONCE` (same behavior as the Excel pages).

## 6. Security significance (STOP condition)
The host delivered **every item and 78 of the list's fields**, including hidden, system and person fields, to a page whose manifest names no fields and whose code uses three columns. This is broader than any Studio design-time read (Studio reads at most 25 rows of selected fields). Under the L1 rules ("LiveData delivers unexpectedly broad sensitive data") the experiments were **stopped** here pending the user's decision. The user decided to continue: SharePoint is expected to deliver only what the viewing user may read (`HYPOTHESIS` until L1-PERM runs). Open questions before any Studio use: whether person cells carry e-mail addresses; whether large lists are capped (no limit was visible at 23 items); whether the viewer's own permissions are enforced (L1 permission protocol, not run); whether item-level permissions are honoured.

Threat model notes for any future Studio use (none implemented):
- **Over-delivery:** every field, including hidden, system and person fields, reaches the page frame. Studio must project to the user's selected fields at read time and never render, log or store the rest (the research reader does this).
- **Page author vs viewer:** a page author who knows a list's site and id can write a manifest for it (uploaded pages work). Safety depends on the host using the viewer's identity (L1-PERM) and on item-level permissions.
- **Copilot sharing prompt:** Copilot proposes view-only sharing links by default; Studio must never ask users to create links.
- **Volume:** no cap was visible at 23 items; large lists may be truncated, slow or rejected (L1-VOLUME).
- **Schema drift:** results are keyed by internal name; renamed display names do not matter, removed or renamed internal names do (`missingFields`).
- **Staleness and refresh:** refresh is a host frame reload; freshness delay unknown (L1-FRESHNESS).
- **Contract change:** undocumented; every behavior here can change without notice.
- **Inert text:** every cell is a string and must be rendered as escaped text.

## 7. StudioDataSet compatibility
Headers are internal names, so a row maps onto the existing `NativeItem` shape and the existing schema-driven `normalizeItems` / `StudioRecord` path with a projection to included fields; no second data model is needed (SharePointListLiveData -> adapter -> StudioDataSet -> shared transforms -> Table/KPI/Cards). Caveat: every value is a string, so numbers, dates, booleans and choices need string parsing in the adapter, and their string formats (locale, date format, yes/no text) are UNKNOWN until observed with typed synthetic columns. Research reader: `src/core/livedata/research/listRows.ts` (not imported by any runtime), tests `tests/livedata-list-research.test.ts`.

## 8. Not yet done
Permission isolation (L1-PERM), freshness (L1-FRESHNESS), volume (L1-VOLUME) and typed-column string formats: prepared or listed in the ledger, not run (each needs separate approval). A reproduction run to upgrade the classes to `TENANT_OBSERVED_REPRODUCED`. No provider, export or UI change.

## 9. L1-TYPES local preparation (2026-11-29)
Read-only schema check of SYNTHETIC_LIST_A (field type counts only, no names or values): 89 fields; user-visible custom columns are 2 Choice, 1 Text, 1 UserMulti and 2 hidden Lookups; base fields include User (Author, Editor), DateTime (Created, Modified), Counter (ID), Computed, Attachments and hidden Boolean/Number/Integer/Guid fields. No probe page was created (not authorized in this session), so the string formats below are not yet observed.

| Runtime shape | Status | Present in SYNTHETIC_LIST_A | Studio behavior now |
|---|---|---|---|
| Text, Choice | OBSERVED (strings) | yes | text |
| Person (single) | OBSERVED (display names, no `@`) | yes (Author, Editor) | text |
| Counter (ID) | OBSERVED as a string, format UNOBSERVED | yes | strict integer coercion |
| DateTime | UNOBSERVED format | yes (Created, Modified) | strict ISO only; anything else text + warning |
| Multi-person | UNOBSERVED | yes (UserMulti) | DISABLED_PENDING_EVIDENCE (text + warning) |
| Lookup (non-null), multi-lookup | UNOBSERVED | hidden lookups only | DISABLED_PENDING_EVIDENCE |
| Boolean | UNOBSERVED | hidden only | true/false/1/0 only |
| Number, currency, localized number | UNOBSERVED | hidden Number only; no currency | invariant form only |
| Date-only, localized date | UNOBSERVED | no | strict ISO only |
| Multi-choice, URL, image, location, taxonomy | UNOBSERVED | no | DISABLED_PENDING_EVIDENCE |

Next (needs approval): one new probe page that prints, per type, the shape class of each cell (counts of patterns such as ISO date, digits, separators), never values.

## 10. Viewer authorization and denial shape (L2-PERM, 2026-11-30)
`TENANT_OBSERVED_ONCE`: with page access but no list access, the host still placed a result under the page's `spItemUrl` key with `format: "rows"`, without `error` or `errorCode`, and without parseable content (headers and rows absent or empty); no list value reached the page. After a direct Read on the list, the same user on the same page received all 23 rows. A Studio-generated page (L2-RB-01) received data exactly like the Copilot page. LiveData DateTime strings are not strict ISO with a zone (format unobserved).

## 11. Value formats (L2-TYPES, 2026-11-30, TENANT_OBSERVED_ONCE)
In the one observed tenant and site (regional settings: LocaleId 2057, DateFormat 1, separators "/" and ":", 24-hour, decimal ".", thousands ",", time zone UTC London), LiveData delivered DateTime as `DD/MM/YYYY HH:mm` (no seconds, no zone), Number with a "," thousands separator, Boolean as "Yes", User as display names, some lookups as `id;#display`, and Integer/Counter as plain digits. UserMulti carried no values. **Unknown:** whether the formatting follows the site's regional settings, the viewer's preferences or another SharePoint rendering context, and whether the times are site-local or UTC (the observation was made in UTC winter time by an author whose settings match the site).
