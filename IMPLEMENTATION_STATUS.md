# Implementation status

Last audit: milestone M2 (real-tenant validation preparation). Gates: `npm run typecheck`, `npm run lint`, `npm test` (65 unit tests), `npm run build`, `npm run test:e2e` (7 tests; run with `PW_CHROMIUM_PATH` when Playwright's own browser is not installed) all pass.

> **No SharePoint compatibility is claimed.** Every statement about how SharePoint renders, sanitises or sandboxes a Studio export is unverified until `docs/testing/real-tenant-baseline.md` has been run in a real tenant and the results reviewed.

## Complete (verified by automated tests in this repo)
- Typed project model with Zod validation; components: heading, text, callout, KPI, table, link, export info.
- Local `.xlsx` import (never uploaded), snapshot bindings (cell, single-cell named range, table), refresh-with-preview.
- Static export: single self-contained HTML, zero scripts, zero resource references, escaped values, no Studio CSP meta (D-051; SharePoint's platform CSP applies), UTF-8 without BOM.
- Export validator and `scanExport` counters (scripts, resource references, `<link>`, inline handlers, same-site/external links).
- **SharePoint Compatibility Baseline** template with every diagnostic element (tests/tenant.test.ts).
- **Tenant Test Export**: exact UTF-8 size, % of 10 MB, SHA-256 (Web Crypto), validation report JSON (Zod-validated), stale-result detection. Downloaded bytes verified equal to the displayed hash and size in e2e; downloaded file verified in a real browser to make zero requests, show no CSP violations and keep its styles.
- Tenant result schema, generated JSON Schemas + example, secret-pattern guard, `npm run validate-result`; drift tests.
- CSP review (`docs/security/csp.md`, D-051) and tests pinning that no export carries a CSP meta.

## Partially complete
- Accessibility: semantic structure, labelled controls, focus styles, live regions. No axe or screen-reader audit yet; the baseline's TC-18 covers keyboard/zoom in the tenant only.
- Excel: no arbitrary ranges/filters/aggregates (deliberately out of scope); named ranges must be single-cell.
- Project open/save has schema tests but no e2e test.
- Build id is `<version>+<sha>[.dirty]`, baked at Vite start/build; testers must use a clean checkout.

## Missing
- Charts, images/asset folder export, multi-page projects, undo/redo (out of scope this milestone).
- Folder export. The validation report is therefore a separate download, not an adjacent file.

## Experimental
- Live Excel: disabled stub (`excel-live`, `available: false`). Unchanged.

## Blocked by undocumented SharePoint behavior / awaiting tenant evidence
- ~~Whether the meta CSP is kept, stripped, or conflicts with platform-injected content (TC-12/13/14/19).~~ Resolved: it conflicted (images F-V06-1, link handling V07-T03); removed from all exports (D-051).
- Iframe `sandbox` tokens and `src`/`srcdoc` form; link behavior inside the frame (TC-08/09, D-008).
- Sanitisation/transformation of markup and attributes; retrieved-file equality (TC-12/17).
- Versioning, Copilot edit side effects, direct canvas edit, responsive behavior in the real frame (TC-06/07/16/19).
- Live Excel/list binding contract; `<form>`/iframe support; exact platform CSP.

## Review items
See DECISIONS.md D-008 (links without `target`), D-012 (CSP; unused `img-src data:`; keep meta at all?), D-009 (build id requires a clean checkout).

## Baseline for the LiveData milestone (recorded 2026-11-26, before any code change)
Branch `claude/quirky-mayer-makdmo` (local, created from `main` at be7326c; the remote branch of that name is an ancestor of `main`). Working tree: only an unrelated `package-lock.json` version sync (0.1.0 -> 0.2.0) produced by `npm install`.
Gates on Windows, Node 26.13.1, npm 11.20.0:
- `npm run typecheck`: pass
- `npm run lint`: pass
- `npm test`: pass, 65 tests in 3 files
- `npm run build`: pass (one chunk-size warning, pre-existing)
- `npm run test:e2e`: pass, 7 tests, using `PW_CHROMIUM_PATH` set to the installed Microsoft Edge (`/opt/pw-browsers/chromium` does not exist on this machine)

## LiveData milestone (2026-11-26): experimental SharePoint Live Excel, local implementation
Readiness: **READY_FOR_CONTROLLED_TENANT_TEST** (maximum allowed). Not production ready. Studio's own runtime has not been run in a tenant. **Permission isolation has not yet been validated with a viewer who can access the page but not the workbook. LiveData is not approved for limited pilot until LD-07 passes.**

Implemented (all behind `VITE_EXPERIMENTAL_EXCEL_LIVE=true`; Snapshot remains the default): manifest compiler (`spItemUrl`, `fileName` only), `SharePointExcelLive` provider, xlsx-sheets envelope parser, RFC 4180 CSV parser, strict single-cell A1 selection, Live Excel KPI with labelled snapshot fallback, Interactive Safe export profile, Mock LiveData preview, edit-mode/no-prefetch state, fixed refresh message with cooldown, validation and report fields, LD-09 probe page, sanitized diagnostics.
Final gates (label-adjacent): typecheck, lint, build and `npm test` (206 unit tests) pass; Playwright 17 tests pass (7 existing + 10 LiveData).
LD-10 (2026-11-27): Studio label-adjacent export ran in the tenant (23, 46, labelled isolated fallbacks, SharePoint preserved manifest, runtime, CSP and selector attributes; `TENANT_OBSERVED_ONCE`). Next experiments: LD-07 (required gate, needs approved test users) and LD-05 follow-up / LD-11 (need approval to change the workbook).
LD-07 (2026-11-27): PASS (`TENANT_OBSERVED_ONCE`): TEST_VIEWER with page access but no workbook access got an `access-denied` host result and only labelled fallbacks; with Read on the workbook the same page showed 23 and 46 live; restoration PARTIALLY_RESTORED (workbook exact; page inherited plus a SharePoint-managed Limited Access entry and a site user list entry for TEST_VIEWER). Readiness: READY_FOR_LIMITED_PILOT (a controlled, labelled pilot in this tenant only; still experimental, undocumented, not production ready)
LD-09 (2026-11-27): positional A1 addressing of live data DISPROVEN (the host drops leading blank rows, metadata has no coordinates; D-020). Live Excel now uses the experimental `label-adjacent` semantic selector over the trimmed grid (D-021; a design derived from one TENANT_OBSERVED_ONCE observation, not documented by Microsoft). Interactive Safe export is available for valid selectors; old cell-address KPIs load as deprecated and stay blocked. Snapshot Excel A1 binding is unchanged. Readiness: READY_FOR_CONTROLLED_TENANT_TEST. Next: LD-10 (below). Known open items:

## SharePoint data foundation (2026-11-27, branch feature/data-foundation, local only)
M0 (research, ADRs D-022 to D-026, threat model), M1 (data core), M2 (schema import, Data Explorer, overrides, suggestions, persistence without samples) complete. M3 vertical slice implemented and tested with a fake runner and a real local HTTP companion; **not run against a real CLI** (not installed here). M4: protocol, allow-list, mock and security tests only; no extension. M5 partly (explorer). M6 and M7 not started. Audit: `docs/audits/sharepoint-data-foundation-audit.md`. Readiness: M0 to M2 `READY_FOR_REVIEW`; M3 `BLOCKED_BY_CLI_AUTH_SETUP` (the real-CLI run did not happen); M4 extension `NOT_STARTED`. Existing Excel snapshot, Live Excel and exports are unchanged.


## M6 status (2026-11-27)
M6-A (real CLI): **BLOCKED_BY_CLI_AUTH_SETUP** (details in `docs/connectors/m365-cli.md`). M6-B (read-only REST from the authenticated browser session): done against one three-item test list; fields-collection GET shape, real property names, item shapes and the person/lookup/date behaviors listed in `docs/research/sharepoint-list-discovery.md` are verified; Currency, MultiChoice, UserMulti, LookupMulti, URL, Image, Location, Taxonomy, date-only columns, non-null lookups and numbers, paging and error bodies remain UNVERIFIED_IN_TENANT. Tests: `tests/data-rest-shapes.test.ts` (synthetic shape-faithful fixtures). M3 stays `BLOCKED_BY_CLI_AUTH_SETUP`; the four bridge request shapes are verified for reads (M4 request plan: feasible; extension not started).


M4 (2026-11-27): Browser Bridge prototype implemented and tested without a tenant: unpacked MV3 extension (`activeTab`, `scripting`, loopback), signed companion relay, session lifetime (F11 resolved), Studio Edge session workflow. Readiness: `READY_FOR_CONTROLLED_EXTENSION_INSTALL` (needs the user's approval of the exact manifest; UNVERIFIED_IN_BROWSER: loopback port coverage, service worker suspension, `activeTab` lifetime). The extension is **not installed**. M6-A stays `BLOCKED_BY_CLI_AUTH_SETUP`. Audit: `docs/audits/browser-bridge-security-audit.md`.


## M5: data-bound page components (2026-11-27)
**Diagnosis (why selecting data showed nothing in the editor):** by design. Before M5 the component model had no data-bound type, "selected fields" only set which columns a preview reads, sample rows lived in the Data Sources panel's local state (never application state) and no action created a component from a source. There was no broken Add-to-page path.
**Done:** `dataTable`, `dataKpi`, `dataCards` with a provider-neutral `DataBinding` (data source, fields, filters, sorts, mode); view models over the shared transform engine; memory-only preview store in `App`; add-to-page wizard (preview, then explicit Add to page; selection is preselected); suggestions with Preview/Add; canvas states (no sample, reconnect, expired, empty, missing source/column, invalid calculation, stale snapshot); export blocked for design-preview and live with the exact messages; snapshot export only after an informed confirmation (rows, fields, estimated bytes, person fields, sensitive-name warnings); SharePoint List live shown as experimental and disabled. Persistence: schema, field choices, bindings and display settings; never sample rows; a confirmed snapshot only in snapshot mode. Audit: `docs/audits/data-bound-components-audit.md`.
**Not done:** SharePoint List LiveData (contract unobserved); interactive search, live sorting and pagination (no script in Static Safe); charts.


## M4/M5 controlled real-browser validation (2026-11-29)
**Closed.** M5-RB-10 (GET-only SharePoint boundary) **PASS**: the user observed only GET requests in Edge DevTools Network (lists collection, selected list metadata, fields, items) and no write verb, `contextinfo`, `$batch`, permission, sharing or role-assignment endpoint. Also observed on 2026-11-29: connect, 107 lists, schema 89/12/77, preview confirmation before rows, 23 rows memory only, Disconnect ends the companion. The component results of 2026-11-27 (Table 23, KPI 17 on a sample of 23, Cards 12, save without rows, reconnect, expiry on Disconnect, design-preview export blocked) are user-reported only. Manifest unchanged (`activeTab`, `scripting`, `http://127.0.0.1/*`). Gates: unit 430, Playwright 33 (including the axe test), bridge unit 53. Open findings: B1 MEDIUM (Edge suspends the service worker about 30 s after connecting; the next job times out; workaround: read right after connecting), B2 LOW (status text says 2 hours with `--session-hours 8`), U3 partly verified. Readiness: M4 `CONTROLLED_VALIDATION_COMPLETE_WITH_OPEN_FINDINGS` (B1); M5 `CONTROLLED_VALIDATION_COMPLETE`. SharePoint List LiveData not started. Record: `docs/testing/browser-bridge-test.md`.


## M4.1 Browser Bridge MV3 lifecycle hardening (2026-11-29)
B1 fixed with an explicit fast reconnect: companion liveness (PAUSED within about 3 s or at once when the poll connection closes), `extension-paused` instead of a 30 s timeout, Studio states CONNECTING/CONNECTED/PAUSED/RECONNECTING/DISCONNECTED/EXPIRED/ERROR, and a single-use reconnect code that starts a new worker epoch on the same companion session (no re-pairing). B2 fixed (negotiated timing shown). No new permission; the manifest is byte-identical. Automatic resume would need `storage` and a wake channel (`externally_connectable`), so it is documented for a future approval and not implemented. Independent review: no BLOCKER/HIGH; 2 MEDIUM and 7 LOW fixed. Tests: unit 447, bridge 70, Playwright 35. Readiness: `READY_FOR_M4_1_CONTROLLED_RETEST` (M4.1-RB-01, not executed). Design: `docs/architecture/browser-bridge-lifecycle.md`.

M4.1-RB-01 (2026-11-29, real Edge, approved): **PASS**. Immediate Load lists 1.6 s; PAUSED about 30 s after the last operation in 4 of 4 cycles; fast failure 0.05 to 0.12 s with the paused message; reconnect without a companion restart after about 30 s, 2 min and 5 min; Load schema 0.5 s after each; "8 hours maximum" shown; Disconnect ends the companion. B1 `RESOLVED_IN_CONTROLLED_EDGE_TEST`, B2 `RESOLVED`, UX1 LOW open (manual reconnect). **M4.1: `CONTROLLED_VALIDATION_COMPLETE`.** SharePoint List LiveData research not started.


## L1 SharePoint List LiveData observed contract (2026-11-29, research only)
Status `LIST_LIVEDATA_CONTRACT_OBSERVED` (one tenant, observed once). A Copilot-created page and byte-identical uploaded copies receive host-prefetched list data; the page makes no network call. Manifest `ka-livedata-manifest` entry `{kind:"list", spItemUrl:"list:<webUrl>/<listId>", webUrl, listId, label}` (minimum: all but `label`); marker not required; Studio Interactive Safe CSP works. Result `{spItemUrl, format:"rows", content}` with content JSON `{headers (internal names), rows (positional string arrays)}`; the host delivered **all 23 rows and 78 fields incl. system and person fields** (person = display names). Refresh: `ka-html-viewer-refresh`. Not run: permission isolation, freshness, volume, typed formats. Research reader only (`src/core/livedata/research/listRows.ts`); Live SharePoint List stays experimental-disabled. Docs: `docs/research/sharepoint-list-livedata-observed.md`, `docs/testing/sharepoint-list-livedata-experiments.md`.

## List LiveData provider (experimental, local) and L1-PERM (2026-11-29)
- **L1-PERM: `BLOCKED_USER_INTERACTION`.** The TEST_VIEWER account is used in its own browser profile that Claude cannot sign in to; no permission was changed and no page was created for it. Approval request: the user signs in as TEST_VIEWER in a separate profile and the plan in docs/testing/sharepoint-list-live-provider-test.md (L2-PERM) runs.
- **Implemented locally** (`LOCALLY_IMPLEMENTED`, `LOCALLY_TESTED`, not `TENANT_VALIDATED`): parser, default-deny projection, conservative coercion, provider and minimum manifest, page runtime built from the same TypeScript (drift-tested), live Data Table/KPI/Cards with per-component states and labelled snapshot fallback, refresh with cooldown, editor live mode with source configuration and a labelled mock preview, interactive live table (search, sort, pages), chart foundation (static accessible SVG; not yet a page component).
- Gates: unit tests and Playwright see the final report in the thread; (2026-11-30: the temporary permission gate was removed after L2-PERM, D-034).
- Readiness: LIST_CONTRACT `LIST_LIVEDATA_CONTRACT_OBSERVED`; LIST_PROVIDER_LOCAL `LOCALLY_TESTED`; LIST_PROVIDER_TENANT `BLOCKED (L2-PERM, L2-RB-01 not run)`; INTERACTIVE_TABLE `LOCALLY_TESTED`; CHARTS `FOUNDATION_ONLY`; OVERALL_TECHNICAL_PREVIEW `EXPERIMENTAL_LOCAL_PREVIEW`.
- Docs: docs/architecture/sharepoint-list-live-provider.md, docs/security/sharepoint-list-livedata-threat-model.md, docs/audits/sharepoint-list-live-provider-audit.md, docs/testing/sharepoint-list-live-provider-test.md.

## 2026-11-30 data-at-rest invariant
Live mode embeds and saves zero list rows (no snapshot or fallback rows for live components, `projectAtRest` on save and load); Snapshot keeps its informed confirmation with "Data is embedded in this HTML file and will not automatically update."; configuration values are identified as such; audit H1 reclassified (data minimization, audience warning); release-blocking `tests/zero-data-at-rest.test.ts`. L2-PERM stays release-blocking.

## 2026-11-30 L2-RB-01 and L2-PERM
L2-RB-01 PASS (Studio-generated page, all components live, zero list values in the stored file). L2-PERM PASS (Case C: page yes / list no gave no LiveData rows; Case B: list Read gave rows; RESTORED). Audit M6 closed with `NOT_DELIVERED` and `NO_ROWS_DELIVERED` states. Readiness: LIST_PROVIDER_TENANT `TENANT_VALIDATED_ONCE`; SharePoint List LiveData `EXPERIMENTAL_WORKING_FEATURE` (still off by default; not production-ready). The temporary export permission gate was removed after L2-PERM (D-034).

## 2026-11-30 gate removal (D-034)
Temporary tenant-test flag and permission export gate removed. Default build: List LiveData unavailable. `VITE_EXPERIMENTAL_LIST_LIVE=true`: configuration and export after the explicit acknowledgement and validation. Evidence unchanged (TENANT_OBSERVED_ONCE / TENANT_VALIDATED_ONCE); product EXPERIMENTAL_WORKING_FEATURE.

## 2026-11-30 Chart page component (D-035)
`dataChart` (bar, line, doughnut; count, sum, average, minimum, maximum; at most 12 groups) is a page component: wizard kind "Chart", Inspector settings, snapshot export (static SVG plus data table), mock preview and Live SharePoint List rendering through the runtime. Line charts follow the column order (dates and numbers ascending). The sum-by-choice suggestion now creates a chart draft. Readiness: CHARTS `LOCALLY_TESTED` (not tenant-tested).

## 2026-11-30 Regional LiveData coercion (D-036)
Regional profile model, parser with confidence (DateTime civil, Number, Boolean labels, single lookup), projection, transforms and KPIs ("2 of 3 values were read as numbers; 1 value … was excluded"; time zone not verified notes), page runtime (same TypeScript), Data Explorer "LiveData interpretation" column and a regional profile editor (paste RegionalSettings JSON or XML). Readiness: REGIONAL_COERCION `LOCALLY_TESTED`, evidence TENANT_OBSERVED_ONCE; Bridge retrieval of regional settings proposed, not implemented.

## 2026-11-30 Dashboard productivity (D-037)
Chart date buckets and order; type-aware chart recommendations (choice, date, person, number, Yes/No); "Create SharePoint List Dashboard" template; Data source status panel; interactive table Clear search, First/Last page, announced sort. Tests: unit 542, Playwright 45 (axe on the live interactive table, the live chart and the Data sources panel).

## 2026-11-30 Automatic regional settings (D-038)
Browser Bridge REGIONAL_SETTINGS and TIME_ZONE (fixed GETs, minimized, strict schemas, 8 security tests; manifest byte-identical). Regional profile discovered on schema load and shown in plain language (locale, date format, time, number sample, site time zone, "LiveData timezone semantics: Not verified"). Local validation with the observed shapes: Latest/Earliest, Sum/Average/Min/Max, date and Yes/No filters, monthly chart grouping. Tenant validation: see the L2-TYPES section of the provider test plan.

## 2026-11-30 v0.5 Technical Preview: review, integration and tenant validation
Agent branch `agent/technical-preview-v0.5` reviewed independently and merged into `feature/data-foundation` (`95fcda6`). Review fixes: flaky e2e assertion, Timeline double numbering, export profile in List-only builds, regional facts display. Gates: Vitest 616, Bridge 78, Playwright 57 with axe. Tenant validation T05-01 to T05-07 PASS once (see docs/testing/v05-technical-preview-tenant-validation.md). Readiness: **v0.5 = TECHNICAL_PREVIEW_VALIDATED_ONCE**; List LiveData and regional parsing stay EXPERIMENTAL (flagged, TENANT_OBSERVED_ONCE).

## 2026-11-30 v0.5 milestone closed
v0.5 = `TECHNICAL_PREVIEW_VALIDATED_ONCE` (one tenant, one test site, one synthetic list, one Bridge installation, one AUTHOR environment). Release notes and known limitations: `docs/releases/v0.5-technical-preview.md`. Package version stays 0.2.0; no tag; `main` not merged. v0.6 not started.

## 2026-12-07 v0.6 Visual & UX Studio (`feature/v06-visual-studio` — `TENANT_VALIDATED_ONCE`)
Phases 1-4 implemented and locally tested (`docs/architecture/v06-visual-studio.md`).
- **Tenant run 1 (`2026-12-04`, `docs/testing/v0.6-visual-studio-checklist.md` §6):** `V06-T01`, `V06-T02`, `V06-T03`, `V06-T04` (view mode; edit mode `PARTIAL`), and `V06-T05` **PASS** (`TENANT_OBSERVED_ONCE`); `V06-T06`..`V06-T08` hit finding `F-V06-1` (SharePoint extracts base64 images to `Site Assets` and rewrites URLs; Studio's `img-src data:` meta CSP blocked them and WebP was unsupported).
- **`F-V06-1` fixed & verified (`TENANT_OBSERVED_ONCE`, ADR D-046):** editor compressor outputs JPEG (opaque) or PNG (transparency) only; draft `image/webp` assets load safely and are blocked by `validateProject` (`asset-unsupported-format`); `validateHtml` allows `data:image/(png|jpeg);base64,` only; image-bearing exports omit Studio's `<meta>` CSP while zero-image exports stay byte-identical; `Images` and `Export Readiness` explain `Site Assets` extraction and CSP omission.
- **Tenant run 2 (`2026-12-07`, `docs/testing/v0.6-visual-studio-checklist.md` §7):** manual SharePoint Online upload of the 75 KB Studio-exported retest artifact (`tmp-v06-f-v06-1-retest.html`) verified `V06-T06` (**PASS**, `TENANT_OBSERVED_ONCE`) and `V06-T07` (**PASS**, `TENANT_OBSERVED_ONCE`)—all 5 embedded JPEG/PNG `<img>` and Hero/Section background images rendered cleanly without placeholders. `V06-T08` stays **`PARTIAL`** (near-10 MB upload acceptance observed in Run 1; JPEG/PNG render re-verified at ~75 KB in Run 2).
- **v0.6 overall readiness:** **`TENANT_VALIDATED_ONCE`** (one tenant, one synthetic test site; not production-ready).

## 2026-12-07 v0.7 WYSIWYG Authoring & Read-Only Site Context (`feature/v07-authoring-site-context`)
Spec `docs/architecture/v07-authoring-site-context.md` approved 2026-12-07 (OD-1..OD-3). Baseline `9a76540` (v0.6 closure; `feature/data-foundation` fast-forwarded).
- **Phase 1: `LOCALLY_TESTED`.** Click-to-select (D-047), Inspector split into `src/editor/editors/`, undo coalescing, `beforeunload` dirty guard. Gates: typecheck, lint, unit 846, bridge 78, build, Playwright 89 (new project `select`).
- **Phase 2: `LOCALLY_TESTED`** (SharePoint rendering `TENANT_TEST_REQUIRED`). Replace image + 1-click WebP conversion, Split Hero, Section overlay/focal point, template markers removed on rebind (D-048). Gates: typecheck, lint, unit 859, bridge 78, build, Playwright 92 (new project `authoring`; axe 0 and no overflow at 320/768/1024/1440).
- **Phase 3: `LOCALLY_TESTED`, tenant `TENANT_OBSERVED_ONCE`.** Bridge `SITE_PAGES` (D-049) + same-site link suggestions; `SITE_THEME` dropped (no clean GET); V07-T01/T02/T05 PASS once, V07-T04 closed (not added), V07-T03 **PASS** in run 2 after D-049 §3 (`.html` pages allowed, library links via `/Forms/AllItems.aspx`) and D-051 (Studio's meta CSP blocked SharePoint's injected link-click scripts; removed from all exports); see `docs/testing/v0.7-tenant-validation.md`.
- **v0.7 overall readiness:** **`TENANT_VALIDATED_ONCE`** (one tenant, one synthetic test site; not production-ready).

## 2026-12-07 v0.8 SharePoint Data & Dashboard Integration (`feature/v08-sharepoint-data-integration` — `TENANT_VALIDATED_ONCE`)
Spec `docs/architecture/v08-sharepoint-data-integration.md` approved 2026-12-07 (OD-1 A, OD-2 A, OD-3 A). Baseline `797cd93`.
- **Phase 1: `LOCALLY_TESTED`** (real Edge V08-T04 PASS once, `TENANT_OBSERVED_ONCE`). Reconnect ergonomics (D-052): bulk "Reconnect saved sources (n)" by saved path or LiveData list GUID, title/ambiguous/missing handled per source, one confirmation for all previews, automatic reconnect code on an Edge pause, the interrupted read resumes once, source status `paused`/`needs-relink`/next step, one reconnect summary line, snapshot row counts before/after. Manifest and allow-list unchanged.
- **Phase 2: `LOCALLY_TESTED`, tenant forms `TENANT_OBSERVED_ONCE`** (D-053, `docs/testing/v0.8-tenant-validation.md`). Synthetic `SYNTHETIC_LIST_V08` (150 rows) + `_REF` kept for regression. LiveData parsers for date-only, currency symbol, percent, plain lookup, URL/picture, unambiguous multi values (`ambiguous-multi` otherwise); REST thumbnail/location JSON strings. Thumbnail and Location delivered empty by LiveData; Taxonomy `NOT_TESTED` (field creation failed, no term-store write). Volume: 150/150 rows, 106 columns. V08-T11 Studio live page PASS once.
- **Phase 3: `LOCALLY_TESTED`, tenant `TENANT_OBSERVED_ONCE`** (D-054, D-055). Dashboard Generation Wizard (deterministic plan from the schema and selected columns, approved fields only, all design-preview, three layouts, one-step `insert-many`); `dataKpi` icon, badge and target progress in Snapshot and Live (list runtime regenerated); theme-token card accents on non-classic themes (classic byte-identical). V08-T12..T15 pass locally; V08-T16 PASS once (wizard dashboards, Snapshot and Live, view and Edit mode); V08-T17 cleanup recorded.
- **v0.8 overall readiness:** **`TENANT_VALIDATED_ONCE`** (one tenant, one synthetic test site, locale 2057; not production-ready). Taxonomy `NOT_TESTED`; Thumbnail and Location not delivered by LiveData. V08-T01..T17 statuses in `docs/testing/v0.8-tenant-validation.md`.
