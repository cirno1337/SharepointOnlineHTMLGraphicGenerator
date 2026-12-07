# Decisions

## D-001 Own component model instead of GrapesJS
The editor uses a small typed component model (Zod-validated) rendered by React. GrapesJS would add a large runtime, an editor-state format, and a risk of leaking `gjs-*` artifacts into exports. Revisit if free-form layout is needed.

## D-002 ExcelJS for workbook parsing, lazy loaded
npm `xlsx` (SheetJS) is stale on the registry (0.18.5) with known advisories. ExcelJS reads cached formula results without evaluating them. It is imported dynamically so the editor's first load stays ~105 KB gzip.

## D-003 Snapshot-only binding; live Excel is a disabled stub
Microsoft documents live Excel data but not its authoring contract. Binding stores provenance plus the selected values only (never the whole workbook). `excel-live` is `EXPERIMENTAL`, `available: false`, and must not be replaced by Graph/REST calls.

## D-004 Exports contain zero scripts
Inline JS is documented as supported, but nothing in v0.1 needs it, and no script means no sandbox/CSP risk. Any future interactivity will be inline-only, validated, and tested for no network or `localStorage` use.

## D-005 Validate the HTML, not just the model
`validateHtml` runs on the final string, so the guarantees hold even if the renderer changes. Text nodes are stripped before attribute heuristics so user text such as "fetch(" is not a false positive.

## D-006 Preview is the real export in a `sandbox=""` iframe
No separate preview renderer; what you see is the exported HTML.

## D-007 No workbook names in the export
Binding provenance (workbook name, sheet, address) lives in the project JSON only. The exported page contains values, not metadata.

## D-008 Links are navigation-only: root-relative or https, no `target`
`link` components accept only `/path` or `https://…` (schema + renderer + validator). `javascript:`, `data:`, protocol-relative, `http:` and `mailto:` are rejected. External https links are a **warning** (the destination domain needs the site's HTML Field Security allow list per Microsoft), not an error, because links are navigation, not resource loads. No `target` attribute is emitted because how the sandboxed frame handles `_blank`/top navigation is undocumented; the tenant protocol (TC-08/09) records the observed behavior. **Needs review** once results exist.

## D-009 Export timestamp and build id are injected at export time, not stored
`renderPage(project, ctx)` takes a `RenderContext`; the preview passes none and shows "(set at export time)". This keeps projects deterministic and avoids a fake timestamp in the preview. The build id is `<version>+<git sha>[.dirty]`, baked in by Vite `define`. Testers must run from a clean, recorded commit.

## D-010 Baseline template carries a synthetic workbook, placeholders only
The template compiles in a synthetic `WorkbookData` (mirrors `fixtures/project-status.xlsx`, adds markup-like values) so bindings are real snapshot bindings and refresh still works. Link targets are placeholders (`REPLACE-WITH-…`, `example.com`). Studio never writes a tenant URL, credential or identifier into an export; the tester edits the same-site link locally and must not commit the project file (`*.studio.json` is git-ignored).

## D-011 Tenant evidence is validated by schema, with a secret-pattern guard
`TenantTestResultSchema` (Zod) is the source of truth; JSON Schemas and the example are generated (`npm run schemas`) and a test fails on drift. Free-text fields reject JWT-like strings, Bearer/cookie/Authorization text, token names, signed-URL parameters and `*.sharepoint.com` hosts. This is a safety net, not a guarantee; the protocol forbids HAR files and header dumps.

## D-012 CSP unchanged; reviewed on paper only
`default-src 'none'; style-src 'unsafe-inline'; img-src data:` is pinned by a test and justified in `docs/security/csp.md`. It was **not** loosened. Risks (platform-injected scripts/styles, edit mode, sanitizer behavior) are documented with failure signatures and a diagnostic "variant B" (meta line removed) that can only remove restrictions Studio added. Open review items: keep unused `img-src data:`? Keep the meta at all if SharePoint strips it or already covers it?

## D-013 Hash and size are computed in the editor from the exact string written
SHA-256 uses Web Crypto over the UTF-8 bytes; size uses `TextEncoder`. The download Blob is the same string with `charset=utf-8` and no BOM; an e2e test proves downloaded bytes match the displayed hash and size. Web Crypto needs a secure context (https or localhost); otherwise the panel shows an explicit error instead of a fake hash.

## D-014 Observed SharePoint LiveData contract is experimental and feature-flagged
Status: **proposed, 2026-11-26.** In one test tenant, a Copilot-generated live-Excel page carried a `<script type="application/json" class="ka-livedata-manifest">` manifest; the SharePoint viewer prefetched the listed workbook and injected `window.__LD_RESULTS__` (keyed by the manifest's item URL) into the sandboxed frame; the page itself made no network calls. An uploaded copy behaved the same; removing the manifest stopped it; removing the `ms-sp-authoring-source` meta did not. Microsoft documents that live Excel/list/CSV data exists but publishes none of this (see `docs/research/microsoft-documentation-2026-11-26.md`).
Decision: Studio may implement a **SharePoint Live Excel** provider only as an *experimental*, opt-in feature (`VITE_EXPERIMENTAL_EXCEL_LIVE=true`), clearly labelled, with Snapshot remaining the default and recommended path. Every claim about the mechanism is classified (`docs/research/livedata-experiments.md`) and the contract is called "Observed Contract Revision 1", never an API. The exported page performs no fetch/XHR/WebSocket/beacon/storage access; Studio never calls Graph or SharePoint REST (the item URL appears only as data inside the manifest). No permission or sharing change is ever made by Studio. LiveData stays experimental until the restricted-viewer permission test passes or its failure is explicitly accepted. Supersedes D-003's "disabled stub" only when the flag is on.
Consequences: the export validator's `_api/` rule needs a narrowly scoped exception for the manifest value (it must still reject `_api/` inside executable script); tracked in the audit.

## D-015 Two export profiles: Static Safe (default, unchanged) and Interactive Safe (experimental)
Static Safe keeps the original policy and output (a test pins the baseline template export to the SHA-256 of the a0525ce export). Interactive Safe differs only by `script-src 'unsafe-inline'` (evidence: LD-04, one tenant) and may contain only Studio's own inline runtime plus the JSON manifest; the validator compares the executable script to the runtime source byte for byte and checks the CSP matches the profile. Nonce/hash was not adopted: a nonce in a static file is not secret and SharePoint rewrites the stored file (hash fragility is a hypothesis). No `connect-src`, `frame-src`, external script/style or `unsafe-eval`. The CSP is not claimed to work in other tenants.

## D-016 LiveData is transport; the exported runtime is plain JS and generated into a TS module
`src/core/livedata/runtime.src.js` is the single source of truth (linted, runs in a VM in unit tests, runs in a browser in e2e). `scripts/make-runtime.ts` generates `runtime.generated.ts` so Vite, Vitest and tsx all import it without bundler-specific `?raw`; a test fails on drift. Excel selection (worksheet + single A1 cell) is separate from the data source (`spItemUrl` + `fileName`).

## D-017 Manifest emits only evidenced fields; item URL entered manually
Only `spItemUrl` and `fileName` are emitted (LD-01). `filePath`, `label` and `cslViewLink` are kept in the project only; the sharing link is never exported. Studio cannot discover `spItemUrl` offline and never calls Graph or SharePoint REST; the user pastes it. The export validator allows the `/_api/` substring only inside the JSON manifest, never in executable script. The exported page therefore contains tenant identifiers and is tenant-specific; the validation report records that.

## D-018 Freshness and fallback wording
The runtime says "Loaded from SharePoint at {time}", never "last updated" or "real-time", adds "Recent workbook changes may take time to appear.", disables Refresh briefly, announces via aria-live, promises nothing, and never polls or retries. A snapshot fallback is optional, always labelled "Snapshot fallback" with its own timestamp, and never shown as live.

## D-019 Cell addressing assumed CSV starts at A1 (SUPERSEDED by D-020)
The first implementation treated the first CSV row/column as row 1/column A, unverified. LD-09 disproved it (see D-020).

## D-020 Arbitrary A1 addressing of live data is disabled (LD-09, 2026-11-27)
LD-09 (one tenant, `TENANT_OBSERVED_ONCE`): the host's `xlsx-sheets` CSV drops leading blank worksheet rows. Excel `Summary!A7:B8` arrived as the first two CSV rows, and `metadata` carries only `fileName` and `extension`, so worksheet coordinates cannot be restored. Reading "CSV row 7, column 2" for `B7` would show nothing or, with other layouts, the wrong cell. Decision: do not guess. Validation reports error `live-addressing-disabled` for every Live KPI (export blocked), the runtime returns state `addressing-unsupported` and never a value, and the provider reports `addressing-disabled`. Snapshot Excel A1 binding (local import) is unchanged. Constant: `LIVE_CELL_ADDRESSING_ENABLED = false`. Re-enable only with a selector that is proven against host data (for example row-label or table-header lookup, which needs a separate design and tenant evidence, see `docs/research/livedata-experiments.md`). Unobserved: leading blank columns, interior blank rows.

## D-021 Live Excel uses semantic selectors over the observed trimmed CSV grid (2026-11-27)
Live Excel uses semantic selectors over the observed trimmed CSV grid. Workbook A1 coordinates are unsupported (D-020 stays in force; positional selection is not re-enabled and has no code path in the runtime).
The first selector is `label-adjacent`: find exactly one row whose cell in `matchColumn` equals the configured label (exact match, NFC-normalised, optional trim, optional `toLowerCase`) and return the cell `valueOffset` columns away in that row. No match, several matches, a missing or empty adjacent value are distinct errors; the first of several matches is never returned. Classification: a design DERIVED from one TENANT_OBSERVED_ONCE observation (LD-09). It is not Microsoft-documented, not guaranteed SharePoint behavior and not equivalent to Excel coordinates. Experimental, feature-flagged, labelled in the UI, validation and report.
Old projects with a cell address load as `deprecated-cell`, are reported, stay blocked from export and are never converted; the author chooses and configures `label-adjacent` manually. No schema version bump (the migration happens in `parseProject`).
Reports carry the label length only, never the label text. Not done on purpose: ranges, fuzzy/regex matching, named ranges, tables, a fallback to "first value", coordinate reconstruction.

## D-022 Design-time data foundation, separate from export (2026-11-27)
Studio gets a provider-neutral data model (`StudioField`, `StudioDataSetSchema`, `DataSource`) fed by read-only discovery connectors. Design time and export are separate: exported HTML never calls SharePoint, Graph or any API, contains no connector code or data, and is byte-identical with or without data sources (tested). Microsoft blocks arbitrary outbound calls from HTML Pages; design-time connectivity is never a reason for runtime calls.

## D-023 Delegated, read-only discovery; no credential handling (2026-11-27)
Every connector uses only the signed-in user's own access. Studio never reads cookies, storage, headers or token caches, never signs in, never asks for a secret, never uses application-only access and never changes SharePoint. Identity is shown masked and never stored. A connector switch with a different or unknown identity needs confirmation.

## D-024 CLI for Microsoft 365 through a local companion with a typed allow-list (2026-11-27)
The CLI is reached only through a loopback companion with HMAC-signed requests (pairing id, nonce, monotonic ids, expiry, origin, host binding) and a closed operation union; no free-form command, no login/logout/request/write. The CLI is not bundled (MIT, user-installed). Windows shim handling is guarded by a metacharacter-free argument pattern. Real-CLI verification is outstanding (M6).

## D-025 Browser Bridge: architecture first, extension later (2026-11-27)
Protocol, four-shape GET allow-list, mock transport and a tested permission draft (activeTab, scripting, loopback, optional SharePoint host; no cookies/webRequest/history/downloads/storage/tabs) exist; no extension is shipped until a permission audit and an approved read-only run. The repository stays a single package (no workspace migration yet).

## D-026 Data minimisation defaults (2026-11-27)
Schema persists; samples never do (memory only, at most 50 rows, selected fields, display names for people, attachments never read). System, hidden, unsupported and attachment fields are excluded by default. Type overrides are display-only. `.sphs-schema.json` carries no rows, identities, tokens or sharing links and rejects executable or sensitive content. SharePoint List LiveData is research only; its provider is a disabled placeholder (D-021 does not generalize to lists).


## D-027 The browser session, not the CLI, is the preferred discovery path (2026-11-27)
M6-A (real CLI) is blocked by CLI auth setup (organization-approved app id, a native optional dependency missing under Node 26), and Studio must not create app registrations or consent. M6-B showed that the four allow-listed same-origin GET shapes work in an authenticated SharePoint tab with no cookie or token extraction. Therefore the Browser Bridge (still unbuilt) is the planned primary connector and the CLI connector stays an optional fallback until a real M6-A succeeds. The connector priority in code (Browser Bridge, then CLI, then schema import) already matches this. Recommended extension permissions: `activeTab` + `scripting` on explicit click, a loopback host permission, optional SharePoint host permission only if a prototype needs it.

## D-028 Browser Bridge: minimal MV3 extension, signed relay through the companion (2026-11-27)
The extension asks only for `activeTab`, `scripting` and `http://127.0.0.1/*`; no SharePoint host permission, no content script, no storage. It injects one self-contained function that performs a single same-origin GET of a path validated by the one shared allow-list and minimizes the response inside the tab. Studio and the extension never talk directly: both use signed requests to the loopback companion, which also signs its answers to the extension. The optional `*.sharepoint.com` permission of the earlier draft was removed. If a manual test shows `activeTab` is not enough, work stops and the narrowest alternative (an optional host permission for the one tenant host) is proposed; it is never widened silently.

## D-029 Session lifetime and signed status (2026-11-27)
Resolves audit finding F11: pairing 2 minutes, idle 30 minutes, absolute 2 hours, explicit Disconnect from Studio or the popup; an ended session answers 410 and never restarts; the companion exits. Studio's status request is signed (it is the first request that establishes the pairing) and Studio requests are serialized so request ids arrive in order. Result minimization is repeated in the tab, the companion and Studio with the same caps (25 rows, 1 MB, 500 lists, 500 fields, 16 KB control messages).

## D-030 Data-bound components: design preview is not export data (2026-11-27)
Page components bind to a data source (`DataBinding`: source, fields, filters, sorts, mode) and render through one pipeline (shared transforms, then a view model, then escaped HTML) in the editor and in exports. Modes: `design-preview` (memory-only rows, shown only in Studio, always blocks export), `snapshot` (the only exportable mode: a normalized copy of the rows the component's own filters keep, selected fields only, at most 25 rows, embedded after an informed confirmation, stale when columns or filters change) and `live` (reserved and disabled: SharePoint List live data is not assumed to share the Excel LiveData contract). Projects never contain sample rows except a confirmed snapshot. KPIs describe the rows read and say when they are a sample. Interactive table behavior (search, live sort, pagination) is deferred because Static Safe has no script.

## D-031 SharePoint List LiveData: experimental provider from the observed contract (2026-11-29)
Implemented only against the contract observed once (L1, revision `observed-2026-11-list-r1`): minimum manifest entry `{kind, spItemUrl, webUrl, listId}`, result `format: "rows"` with internal-name headers and positional string rows. Because the host delivers every field and row, projection is default deny and happens at read time; the export configuration carries only the fields each component needs. Values are coerced only in strict invariant/ISO forms; everything else stays text with a warning. The page runtime is the editor's TypeScript bundled into one IIFE (no hand-copied JavaScript), drift-tested, and the only additional executable script the validator accepts. Off by default (`VITE_EXPERIMENTAL_LIST_LIVE`), and export of live list components is blocked until permission isolation passes (L2-PERM) except in an explicit tenant-test build. Not a supported API; never called production-ready.

## D-032 Interactive tables and charts (2026-11-29)
Interactive tables (search, sortable columns, pages of 10/25/50) run only on projected live list rows in the Interactive Safe runtime; Static Safe and snapshot tables stay script-free. Charts start as a bounded, provider-neutral view model rendered as static accessible SVG with a data table (no CDN, no Chart.js); the Microsoft-managed Chart.js route stays unverified and unused.

## D-033 List LiveData security boundary is data at rest (2026-11-30)
Product assumption: a viewer allowed to use a LiveData page may read the whole source list, so full-list delivery into the viewer's page runtime is not a confidentiality failure (audit H1 reclassified as a data-minimization concern with an audience warning). Boundaries: Live mode HTML and projects contain zero list rows (ROW_DATA_VALUE); configuration values (CONFIGURATION_VALUE) such as filter values are intentionally saved and exported and are identified as such; viewer authorization (page yes / list no gives no LiveData) is verified by the release-blocking L2-PERM. Live components have no data fallback. Release-blocking test: `tests/zero-data-at-rest.test.ts`.

## D-034 Remove the temporary L2-PERM export gate (2026-11-30)
After L2-PERM passed once (page yes / list no gave no LiveData; restored), the temporary tenant-test flag and the permission export gate were removed from gating, exporter, validator, UI, tests and docs. Default builds still cannot configure or export List LiveData; builds with `VITE_EXPERIMENTAL_LIST_LIVE=true` can, after the explicit acknowledgement ("SharePoint List LiveData uses an undocumented HTML Pages runtime contract observed and validated in this tenant … Everyone who can view this page should also be permitted to read the source SharePoint list.") and normal validation. The acknowledgement is configuration, not proof of permission; Studio does not control SharePoint authorization. Evidence stays TENANT_OBSERVED_ONCE (contract and permission isolation), TENANT_VALIDATED_ONCE (tenant provider); product EXPERIMENTAL_WORKING_FEATURE, not production-ready. ZERO_DATA_AT_REST stays release-blocking.

## D-035 Chart page component (2026-11-30)
The chart foundation (D-032) became a page component (`dataChart`): snapshot and design preview in every profile, live in Interactive Safe experimental builds. One element tree feeds both the escaped export HTML and the runtime DOM, so a live chart cannot differ from a snapshot chart and no list value is parsed as markup. Accessible by construction: caption, SVG title and description, value labels on every mark, text summary and an optional (default on) data table. Charts stay script-free in exports without live data.

## D-036 Experimental SharePoint-regional LiveData coercion (2026-11-30)
LiveData strings are site-formatted in the one observed tenant (L2-TYPES, TENANT_OBSERVED_ONCE). A List LiveData source may carry a regional interpretation profile built from the site's RegionalSettings (pasted by the author; the Bridge allow-list is not widened). Parsing keeps the raw string and returns a confidence. Only the observed forms are read: DD/MM/YYYY HH:mm as a civil (wall-clock) date-time, never converted to UTC; profile-validated grouped numbers; "Yes"/"No" for locale 2057; single `id;#display` lookups as display text. Date-only, multi-lookup, multi-person, other locales and 12-hour time stay text. Whether formatting follows the site or the viewer stays unknown. ZERO_DATA_AT_REST is unchanged: the profile is configuration; no example value or row is stored.

## D-037 Dashboard productivity features (2026-11-30)
Charts can group dates by day, month or year (ISO instants by UTC date, civil and date-only values by their written date) and order bars by value or by group. Chart recommendations and the "SharePoint List Dashboard" template are derived from the schema and the column selection only, and every component they create starts in design preview, so nothing exports until the author chooses Snapshot (with confirmation) or Live SharePoint List. The data source status panel shows counts and states only, with text labels. Interactive live tables gain Clear search, First and Last page buttons in a labelled group, and the sort is announced in the status line.

## D-038 Browser Bridge REGIONAL_SETTINGS and TIME_ZONE (2026-11-30)
Approved by the user: two fixed, read-only GETs added to the single allow-list, minimized in the tab and re-validated strictly; no generic REST operation, no manifest change. Regional settings are discovered with the schema. The site time zone is stored as metadata only, separate from the LiveData time zone semantics, which stay unknown until tested. The manual/pasted profile is an Advanced/Offline fallback and is replaced by a discovered one.

## D-039 v0.6 visual track keeps every v0.5 invariant (2026-12-04)
Accepted by the project owner with `docs/architecture/v06-visual-studio.md`. Schema changes are additive with safe fallbacks and `schemaVersion` stays 1. A project without `page.theme` (every project saved before v0.6) renders with the `classic` theme, which is byte-identical to v0.5: ten project fixtures (v0.1 minimal, v0.3 legacy Live KPI, v0.4 sections, every v0.5 template) and their export and editor-preview HTML were frozen at `1aaaf7e` in `tests/fixtures/{projects,golden-v05}` and must never be regenerated (`tests/theme-golden.test.ts`). New projects and v0.6 templates start with `fluent-light`; the SharePoint Compatibility Baseline template stays classic. Older Studio builds drop unknown keys when opening a v0.6 project (not supported). No new construct is called SharePoint compatible: everything is LOCALLY_TESTED until a tenant test (TENANT_TEST_REQUIRED, V06-T01..T08).

## D-040 Theme tokens are computed in core and emitted as plain CSS (2026-12-04)
Six presets (`classic`, `fluent-light`, `slate`, `teal`, `warm`, `contrast`), five system font stacks (no downloads, no `font-src`), radius, surface style, density and a default chart palette. `page.accent` stays the single brand colour. Derived colours (links, focus outline, soft accent background, text on accent) are computed in `src/core/theme` and written as hex values: the export never uses `color-mix()`, `oklch()`, `@font-face`, `@import` or `url()` for themes. A contrast guard in the renderer keeps body, secondary and link text at 4.5:1 on every page surface and focus outlines and status/control colours at 3:1; when it changes a derived colour the project gets a `theme-contrast-adjusted` warning. Unknown or hostile theme values fall back to the preset default instead of failing the load and never reach the CSS. Charts without their own palette follow the theme palette by naming an existing palette, so the List LiveData runtime bundle is unchanged.

## D-041 Curated Lucide icon subset, names only (2026-12-04)
Owner decision: about 60-80 Lucide icons (ISC licence) stored as static, allow-listed path definitions in `src/core`, rendered through one fixed inline SVG template (`aria-hidden` unless labelled, no `<use>`, no IDs, no `<style>`). Projects store only icon names; a name that is not in the catalog is a validation error, never markup. No runtime icon library in exports and never user-supplied SVG. The ISC attribution goes into `THIRD_PARTY_NOTICES.md` with the icons (Phase 2).

## D-042 Accordion uses native details/summary; Tabs stay deferred (2026-12-04)
The accordion (TP-008) is script-free `<details>/<summary>` and works in Static Safe. Tabs (TP-009) need script or an inaccessible CSS-only pattern and remain deferred. `<details>` behaviour inside SharePoint (sanitizer, edit mode) is TENANT_TEST_REQUIRED.

## D-043 Embedded raster images through the existing img-src data: (2026-12-04)
Resolves the D-012 review item by use: the CSP string is unchanged in both profiles. Only re-encoded `data:image/(png|jpeg|webp);base64,` URIs are allowed in `<img>` and CSS backgrounds; `image/svg+xml` and every other `data:` type are rejected by the validator. `scanExport` will report embedded images separately so `resourceReferenceCount` keeps meaning "external references" and stays 0.

## D-044 Image budget and privacy (2026-12-04)
Owner decision: caps are measured in encoded (base64, UTF-8) bytes because they count against the 10 MB HTML limit. Per asset 1 MB hard (warning over 300 KB); all embedded assets 5 MB hard (warning over 2.5 MB); the final HTML keeps the 10 MB hard limit (warning over 8 MB). The budget counts each usage in `<img>`; repeated backgrounds are emitted once as a CSS class. Uploads are decoded and re-encoded in the editor, which strips EXIF/GPS and hidden payloads; SVG uploads are refused. Images are page content visible to every viewer; they are not list rows and do not change ZERO_DATA_AT_REST.

## D-045 New components reuse the URL allow-list and escaping (2026-12-04)
Hero calls to action and Link Cards use `HrefSchema`/`isSafeHref` (root-relative or https; external https stays a warning). All new text is escaped by the exporter; nothing a user types is emitted as markup, CSS or SVG.

## D-046 Embedded images use JPEG/PNG only and omit Studio's CSP meta (F-V06-1, 2026-12-04)
Real-tenant run 1 (`V06-T06`..`V06-T08`, `TENANT_OBSERVED_ONCE`) showed that SharePoint Online extracts base64 images on upload into the site's `Site Assets` library and rewrites image references to SharePoint cache/origin URLs, while not supporting WebP in that pipeline. Studio's `<meta http-equiv="Content-Security-Policy" content="... img-src data:">` intersected with the platform CSP and blocked those rewritten URLs.
Decision (`F-V06-1`):
1. **JPEG and PNG only in exports:** The editor compressor still accepts PNG, JPEG, and WebP on upload, checks the resized canvas for transparency (`alpha < 255`), and outputs PNG when transparency is present or JPEG otherwise (never WebP). Existing draft project JSONs containing `image/webp` still load safely without crashing, and `validateProject` blocks export with `asset-unsupported-format`; `validateHtml` (`data-uri-type` and `image-source`) and `scanExport` accept only `data:image/(png|jpeg);base64,`.
2. **Conditional `<meta>` CSP omission:** Pages with zero embedded images (`embeddedImageCount === 0`) keep `STATIC_CSP` / `INTERACTIVE_CSP` byte-identical. Pages with embedded images (`embeddedImageCount > 0`) omit Studio's `<meta http-equiv="Content-Security-Policy">` tag per D-012 ("prefer dropping the meta over granting new capabilities"); SharePoint's own platform CSP stays in force, and `validateHtml` / `ValidationReportSchema` explicitly expect no `<meta>` CSP when images are embedded (`html.csp: null`, `html.cspOmittedReason`).
3. **Author transparency:** The `Images` and `Export Readiness` panels explain that SharePoint extracts embedded images to `Site Assets` (where deleting the page later does not automatically delete the extracted folder) and that Studio omits its `<meta>` CSP for image-bearing pages.

## D-047 Click-to-select in the editor preview (v0.7 Phase 1, 2026-12-07)
Authors select a block by clicking it in the preview. Decision (owner-approved OD-2):
1. `renderPage(..., { editorSelect: true })` adds `data-sphs-editor-id` to the first start tag of every component and a hover style, **only** for the editor target. Off by default, so frozen editor goldens stay byte-identical; ignored for exports, which never carry the attribute (unit + e2e tests).
2. The preview iframe gets `sandbox="allow-scripts"`, never `allow-same-origin`. An editor-only script is injected before Studio's meta CSP (the MOCK LiveData mechanism). It posts `{ kind: 'sphs-select', nonce, id }` to the parent; the parent accepts it only from that iframe's window, with the per-mount random nonce, for an id in the project. The parent outlines the selection with a `sphs-highlight` message (no reload).
3. Pointer clicks on links do not navigate and on `<summary>` do not toggle; keyboard activation and form controls (`input`, `select`, `textarea`, `button`, `label`) keep native behaviour. Scrolling moves only the frame's document.
4. Undo coalescing (rapid edits of one text field within 1 s are one step) and a `beforeunload` warning for unsaved edits; nothing is persisted (ZERO_DATA_AT_REST).

## D-048 Template sample markers are removed on rebind; image layout options stay Static Safe (v0.7 Phase 2, 2026-12-07)
1. **Stale labels (v0.5 P0).** Template captions and labels that describe synthetic sample data end with a marker such as `(synthetic snapshot)`. When a component is rebound away from a synthetic placeholder source, `applySourceRebind` strips the markers listed in `TEMPLATE_MARKERS` (`src/core/data/rebind.ts`). Text without a marker, and rebinds between two real sources, are never changed. A test fails if a template adds a `(synthetic …)` text the markers do not match.
2. **Replace image.** `replaceAsset` rewrites every reference (`image.assetId`, `hero.assetId`, `hero.mediaAssetId`, `section.backgroundAssetId`) and removes the old asset in one undoable step; legacy WebP assets convert to JPEG/PNG in one click (clears `asset-unsupported-format`, D-046).
3. **Split Hero and Section overlay/focal point.** Both are additive, optional fields. Absent fields render byte-identically to v0.6 (stacked hero; section under the light scrim, centred). The new CSS is emitted only when a page uses it; no script, no inline `style`, a single-column stack under 40rem, and a required `alt` unless the image is marked decorative. Rendering in SharePoint is `TENANT_TEST_REQUIRED`.

## D-049 Browser Bridge SITE_PAGES for same-site link suggestions; SITE_THEME not added (v0.7 Phase 3, 2026-12-07)
1. **SITE_PAGES.** A seventh read-only Bridge operation: `GET /_api/web/lists(guid'<GUID>')/items?$select=Title,FileRef,FSObjType&$top=200`, anchored in `src/core/bridge/allowlist.ts`, planned only for a visible Site Pages library (`BaseTemplate === 119`) from the `LISTS` result. The tab keeps files (`FSObjType === 0`) with a safe server-relative `.aspx` or `.html` `FileRef` (case-insensitive) and their `Title`; nothing about people leaves the tab, and strict schemas re-validate in the companion and Studio. Libraries for links come from `LISTS`: only visible Document Libraries (`BaseTemplate === 101`), linked as `<RootFolder.ServerRelativeUrl>/Forms/AllItems.aspx`; the Site Pages library root (119) is not suggested because its pages are listed individually. Suggestions are a `<datalist>` in memory only; chosen values pass `isSafeHref` like typed ones. No manifest change (M5-RB-10). Evidence: `TENANT_OBSERVED_ONCE` (`docs/testing/v0.7-tenant-validation.md`).
2. **SITE_THEME (proposed D-050) is dropped.** No documented GET returns a modern site's `themePrimary` (ThemeInfo has no colours; GetThemeShadeByName answers 405 to GET; `_api/thememanager` is POST and stays out of policy). The undocumented `web.ThemeData` string is not used. The accent stays a manual hex entry.
3. **Owner decisions on the V07-T01/T03 findings (2026-12-07).** (a) `.html` pages are allowed next to `.aspx` (Studio's own exports live in Site Pages as `.html`); every other minimization check is unchanged (`FSObjType === 0`, leading `/`, no `..`, no `//`, at most 400 characters, at most 200 items). (b) Library root URLs are never suggested: a root link clicked inside the HTML page viewer opened the site home (`?web=1`) once, so Document Library links point at the default view `/Forms/AllItems.aspx`. V07-T03 is re-checked manually with one `.html` page link and one `/Forms/AllItems.aspx` link.

## D-051 No Content-Security-Policy meta in any export (supersedes D-012, simplifies D-046; 2026-12-07)
Real-tenant evidence, each `TENANT_OBSERVED_ONCE`:
- **`F-V06-1`.** Studio's meta `img-src data:` blocked the Site Assets URLs SharePoint rewrites extracted images to (D-046).
- **`V07-T03`.** SharePoint renders an HTML page in a `blob:` iframe with `sandbox="allow-scripts"` and injects nonce'd scripts. A trusted, user-activated link click becomes a `ka-html-viewer-link-click` message, and the host page opens same-tenant URLs in the same tab.
  - Studio's meta `default-src 'none'` blocked those scripts, so no link in a zero-image export did anything.
  - The same file with only the meta line removed (D-012 "variant B") navigated a `.html` Site Page link and a `/Forms/AllItems.aspx` library link correctly.

Decision (owner, 2026-12-07):
1. `renderPage` emits no `<meta http-equiv="Content-Security-Policy">` in either profile, with or without images or links. The LiveData probe page has none either. The constants `EXPORT_CSP`, `STATIC_CSP` and `INTERACTIVE_CSP` are removed.
2. `validateHtml` refuses any CSP meta (`csp-meta-present`). `scanExport().cspMetaPresent` must be false. `ValidationReport.html.csp` is pinned to `null` (schema `z.null()`), and `cspOmittedReason` always carries `CSP_OMITTED_REASON`. Export Readiness shows the same reason.
3. Safety rests on SharePoint's platform CSP and sandbox (no `connect-src`, `frame-src`, `form-action`, workers or objects) and on Studio's export validator, which is unchanged:
   - no script in Static Safe, and only Studio's byte-exact runtime in Interactive Safe;
   - no inline handlers, `javascript:` URLs, external resources, `<link>` or `<base>`;
   - only `data:image/(png|jpeg);base64,` data URIs;
   - root-relative or `https://` links;
   - escaped text;
   - zero data at rest.
4. No legacy flag. The frozen v0.1–v0.5 goldens (`tests/fixtures/golden-v05`) and the pinned baseline hash were edited once, intentionally: only the CSP meta line was removed, because those templates contain links that the old meta broke in SharePoint.

`docs/security/csp.md` is rewritten accordingly. D-012's open review items are closed. D-046 point 2 (conditional omission) is replaced by this rule. Its JPEG/PNG-only rule and its author notices stay.

## D-052 Reconnect ergonomics inside the approved Bridge manifest (v0.8 Phase 1, 2026-12-07)
Context: after reopening a project, every saved source needed its own Reconnect click and its own preview read, and every Edge worker pause (UX1) cost a manual "Create reconnect code" plus a repeat of the operation that hit the pause. Auto-resume without a click needs `storage` plus `externally_connectable` (`docs/architecture/browser-bridge-lifecycle.md`, design B); the owner kept the manifest unchanged for v0.8 (spec OD-2 A).

Decision (owner approved the spec 2026-12-07, OD-1..OD-3 A):
1. **Matching** (`src/core/data/reconnect.ts`, pure): a saved source links to a loaded list by its saved server-relative path (case, trailing slash and URL encoding ignored), else by the full GUID of a configured List LiveData source. Only these two kinds are linked in the bulk step "Reconnect saved sources (n)". A unique title is offered with one click per source; two or more lists with the title are `ambiguous` and the author picks one; no match is `missing` (Replace / Rebind stays the recovery). The masked list id is never used.
2. **Several linked sources at once.** The Data panel keeps one link per source for the session (memory only); disconnect, session end or a failed status poll clear them all.
3. **Previews after a reconnect** need one confirmation listing every source and its columns ("Read all previews"); nothing is read before it. The spec's "Also read previews" checkbox became this dialog so the consent text is shown before any read. Rows stay memory-only (D-033).
4. **Pause recovery.** When the companion reports the worker paused, Studio creates the single-use reconnect code by itself (once per pause; "Create a new reconnect code" stays for an expired code). The read that failed with `extension-paused` is remembered as an operation kind plus ids (`PendingOp`, never rows or values) and runs again exactly once on the transition back to CONNECTED, if it is at most 10 minutes old. Nothing else retries.
5. **Status.** `sourceStatus` adds `paused` and `needs-relink` and a `nextStep` per source (TP-004); the editor shows one "N data sources need reconnecting" line with one action instead of a prompt per component. Refreshing a snapshot shows the rows embedded before and after confirming.
6. **Unchanged:** `src/core/bridge/allowlist.ts` (7 operations), `companion/`, `browser-bridge-extension/` source and manifest (`tests/bridge-manifest.test.ts`), exported HTML. Evidence: `LOCALLY_TESTED`; real Edge pass V08-T04 PASS once (`TENANT_OBSERVED_ONCE`).

## D-053 Evidence-gated LiveData and REST value forms for additional List column types (v0.8 Phase 2, 2026-12-07)
Context: `UNVERIFIED_LIVE_TYPES` kept multi-choice, multi-person, multi-lookup, url, image, location and taxonomy as text because no LiveData value of those types had been observed (L2-TYPES, D-036). The owner approved one synthetic list pair, 150 synthetic rows, one test image and one lab probe page on the test site (spec OD-1 A), written from the AUTHOR browser session only (never through the Bridge), with Taxonomy only if no term-store write is needed.

Decision (each form below was observed once, `TENANT_OBSERVED_ONCE`, site locale 2057; masked patterns in `docs/testing/v0.8-tenant-validation.md`):
1. **LiveData** (`src/core/livedata/list/regional.ts`, all parsers keep the raw string and need the source's regional profile where a regional form is involved):
   - Date-only `DD/MM/YYYY` → `YYYY-MM-DD` (calendar date, no time, no zone; DMY profile with "/" only).
   - Currency with one leading currency symbol and the minus before it (`£9,999.99`, `-£999.99`) → number through the profile number check; the symbol is never converted.
   - Percentage Number `99%` (whole percent) → 0.99, the same value REST returns.
   - Single lookup as the display text alone (besides the earlier `id;#display`).
   - MultiChoice, UserMulti, LookupMulti: display values joined by "; ". Split into `string[]` only when unambiguous: a cell without "; " is one value; a multi-choice cell is split when it covers the column's known choices in exactly one way. Otherwise the cell stays text with the new warning `ambiguous-multi` (several people or lookups always stay text, because a value may contain "; ").
   - Hyperlink and Picture columns: the https URL only (no description), kept as text.
   - **Not delivered:** Image (thumbnail) and Location cells were empty strings in every row although 30 rows hold values (REST shows them). `location`, `taxonomy`, `attachments`, `json`, `unknown` stay in `UNVERIFIED_LIVE_TYPES`; the Data Explorer says thumbnails and locations were delivered empty.
2. **REST preview** (`src/core/sharepoint/native.ts`): Image (thumbnail) values arrive as a JSON string `{type, fileName, serverUrl, serverRelativeUrl}` and become `serverUrl + serverRelativeUrl` only for an https origin and a root-relative path; Location values arrive as a JSON string and only `DisplayName` is kept (before, the raw JSON was shown). Request shapes (`restPlan`) are unchanged.
3. **Taxonomy: `NOT_TESTED`.** The only site column bound to a term set has no terms (using it needs a term-store write, not allowed). Creating a list column bound to an existing closed term set with `createfieldasxml` failed twice (HTTP 500), and the half-created fields broke the list's field collection; that list (empty, created in this run) was moved to the site recycle bin and recreated without taxonomy. Taxonomy stays text with a warning; the `$select` exclusion in `restPlan.items` is unchanged.
4. **Volume:** LiveData delivered all 150 rows and 106 columns (161 KB content) of the synthetic list; the Bridge preview stays at 25 rows plus `partial`.
5. **Unchanged:** Bridge manifest and `allowlist.ts` (7 operations), `ZERO_DATA_AT_REST`, frozen goldens, the site time zone (metadata only, never a conversion). Evidence for the new forms: `TENANT_OBSERVED_ONCE` on one tenant and one locale; other locales, 12-hour sites, other currency positions and other separators stay unsupported text.

## D-054 Dashboard Generation Wizard: a deterministic plan from the column list (v0.8 Phase 3, 2026-12-07)
Context: `listDashboardTemplate` adds a fixed set of components in one click; authors asked to choose what goes on a dashboard and how it is laid out, without Studio reading rows or guessing from data.

Decision:
1. `src/core/data/dashboardPlan.ts` (pure core) plans a dashboard from the data source's schema and the author's column choice only, never rows: a Rows KPI; a total per number/currency column, or an average for a percentage column (at most 4 KPIs); a Yes/No KPI as the **count** of rows marked Yes (spec §5.1 said "share of Yes"; a share needs a ratio calculation `dataKpi` does not have, so the author sets a target to show it as progress); at most 2 charts from `chartRecommendations`; one table of the selected columns; cards only when a text **and** a choice column are selected (otherwise the item is off). Only approved fields (`include === true`, not system, not hidden) are used. Every planned item explains why it is there, and KPIs and charts can be pointed at another fitting approved column.
2. `buildDashboard(plan, layout)` returns one heading (level 2 when the page already has an H1) and Sections in existing layouts only: `stacked`, `kpi-row-2-1` (KPI row, then `columns-2-1` with the main chart and a side panel, then the rest) and `kpi-row-grid`. Cards placed in the narrow side column get one column and at most 6 cards (V08-T16 showed three columns breaking words). Every data component starts in `design-preview` with fresh ids; the active theme is inherited.
3. The editor (`DashboardWizard.tsx`, opened from the Data tab and the Start experience) shows source and columns, the planned items with their reasons, three layout cards and a sandboxed preview; nothing is added before "Insert dashboard", which dispatches one new reducer action `insert-many` (one undo step, after the selected top-level block or at the end).
4. `listDashboardTemplate` is unchanged. No new export construct: the wizard only arranges existing components.

## D-055 `dataKpi` icon, badge and target progress; theme-token card accents (v0.8 Phase 3, 2026-12-07)
Context: visual KPIs (`kpi`) had an icon, a badge and progress; data-bound KPIs (`dataKpi`) did not, and data cards used fixed accent colours under every theme. OD-3 A asked for the extras in Snapshot **and** Live.

Decision:
1. `DataKpiSchema` gains optional `icon` (catalog name), `badge` (text ≤ 40) and `target` (`{ value > 0, label? ≤ 40 }`); bad values are dropped, never fatal. No trend (no comparison period exists).
2. `kpiProgress` (view model): value / target × 100, the bar clamped to 0–100 and always paired with visible text "N% of goal|target" (never colour only); date results get no progress. A `dataKpi` with any extra uses the existing rich-KPI markup (`sphs-kpi--rich`, `__top`, `__icon`, `__badge`, `__progress`, `sphs-p-N`); without extras the markup is unchanged.
3. Live: icon and badge are rendered statically in the placeholder head (configuration, not data); the list runtime computes the progress from the delivered rows with `textContent` only (`npm run runtime:list`). The live KPI description is now a block, so a short value no longer runs into it (V08-T16 observation).
4. Data cards: on non-`classic` themes the status accents use the theme tokens (accent, success, warning, danger) and the status pill uses the muted token. The `classic` `DATA_CSS` and the frozen goldens are byte-identical.
5. Inspector: KPI icon picker, badge, target and target name fields.
