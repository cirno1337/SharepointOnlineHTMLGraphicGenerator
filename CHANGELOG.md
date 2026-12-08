# Changelog

## v0.8 — SharePoint Data & Dashboard Integration closed (2026-12-08, `TENANT_VALIDATED_ONCE`)
- Phases 1–3 (D-052..D-055) validated once on one tenant and one synthetic test site; Taxonomy `NOT_TESTED`. V08-T01..T17 in `docs/testing/v0.8-tenant-validation.md`.
- The editor header now says "v0.8 preview".

## Unreleased: v0.8 Phase 3 — Dashboard wizard & data KPI extras (2026-12-07, `LOCALLY_TESTED`, tenant `TENANT_OBSERVED_ONCE`)
### Added (D-054)
- "Create dashboard from data…" (Data tab and Start): pick a source and columns, review the planned KPIs, charts, table and cards (each with the reason it was suggested and a column picker), choose one of three layouts, see a preview, then insert everything as one undo step. Only columns ticked for reading are used; every component starts in design preview.
### Added (D-055)
- Data KPIs can show an icon, a badge and progress towards a target ("75% of goal"), in Snapshot and Live SharePoint List exports.
- Data cards follow the theme's accent, success, warning and danger colours on non-classic themes.
### Fixed
- A live KPI's description no longer runs into a short value on the same line.

## Unreleased: v0.8 Phase 2 — More SharePoint column types (2026-12-07, `LOCALLY_TESTED`, tenant `TENANT_OBSERVED_ONCE`)
### Changed (D-053)
- List LiveData now reads date-only columns (`DD/MM/YYYY`), currency with its symbol (`£9,999.99`, `-£9.99`), percentages (`99%` = 0.99), lookups shown as display text, and Hyperlink/Picture URLs (as text).
- Multi-choice, multi-person and multi-lookup LiveData cells become lists only when that is unambiguous (one value, or multi-choice values that match the column choices in exactly one way); otherwise they stay text with a warning.
- Data preview: Image (thumbnail) columns show the image URL and Location columns show the place name instead of raw JSON.
- Data Explorer: interpretation text for the new types; Location and thumbnail columns say they were delivered empty by LiveData; Taxonomy stays text (not tested).

## Unreleased: v0.8 Phase 1 — Reconnect ergonomics (2026-12-07, `LOCALLY_TESTED`)
### Changed (D-052)
- Data tab: after Load lists, "Reconnect saved sources (n)" links every saved source whose list address (or Live list id) is found, in one click; a source matched only by title, or by a title shared by several lists, gets its own choice; a missing list says so.
- After reconnecting, one confirmation reads the previews of all reconnected sources (columns listed per source; rows stay in memory).
- Edge pause: the reconnect code is created automatically, and the read that hit the pause runs again by itself once the extension reconnects.
- Data source status shows Paused and List not found states and the next step for each source; a reopened project shows one "N data sources need reconnecting" line with one action.
- Preparing a snapshot again shows the rows embedded before and after confirming.

## Unreleased: v0.7 Phase 3 — Read-only site context (2026-12-07, `LOCALLY_TESTED`, tenant `TENANT_OBSERVED_ONCE`)
### Added (D-049)
- Data tab, Edge session: "Find page links on this site" reads the pages of the site's Site Pages library (new read-only Bridge operation `SITE_PAGES`) and its document libraries (existing `LISTS`). Link, Hero button and Link card fields then suggest those paths. Suggestions are memory only and cleared on disconnect.
- Site Pages suggestions include `.aspx` and `.html` pages (case-insensitive). Document libraries (101) are suggested as their default view `/Forms/AllItems.aspx`; library root URLs and the Site Pages library root are no longer suggested (a root link opened the site home from the HTML page viewer, V07-T03).
### Decided
- No "use site colour" button: SharePoint offers no documented read-only GET for a modern site's theme colour (D-050 dropped). Accent stays a manual hex value.
### Fixed
- Short tables inside dark-overlay section panels no longer clip at 320 px.
- Links in exported pages now work in SharePoint Online (V07-T03, `TENANT_OBSERVED_ONCE`). Exports no longer carry Studio's `<meta>` Content-Security-Policy in any profile (D-051): it blocked SharePoint's injected link-click scripts (and, before D-046, its extracted images). The validator refuses a CSP meta (`csp-meta-present`); `ValidationReport.html.csp` is always `null`. The frozen v0.1–v0.5 goldens changed by exactly that line.

## Unreleased: v0.7 Phase 2 — Images, layouts & template labels (2026-12-07, `LOCALLY_TESTED`)
### Added (D-048)
- Images panel: "Replace…" swaps an image everywhere it is used (image, hero background, hero split image, section background) in one undo step; "Convert … to JPEG/PNG" fixes legacy WebP images in one click.
- Hero "Split" layout: text and an image side by side, stacking under the text on phones. Static Safe (no script, no inline style); alternative text is required unless the image is marked decorative.
- Section image backgrounds: readability overlay (light, dark, automatic) and focal point (top, centre, bottom). Defaults keep the v0.6 output.
### Fixed (v0.5 P0)
- Rebinding a template table, KPI or chart from its synthetic sample source to a real source removes "(synthetic snapshot)" and similar markers from its caption or label.

## Unreleased: v0.7 Phase 1 — WYSIWYG ergonomics (2026-12-07, `LOCALLY_TESTED`)
### Added (D-047)
- Click-to-select in the preview: click a block to open it in the Inspector; the selected block is outlined and stays in sync with the Outline. Editor-only (`data-sphs-editor-id`, `allow-scripts` without same-origin, nonce'd `postMessage`); exports are unchanged.
- Typing in one text field within a second is one undo step; switching field, a pause, leaving the panel or any other action starts a new step.
- The browser warns before leaving with unsaved edits (after the last load or save). Nothing is stored in the browser.
### Changed
- The Inspector is split into one file per component editor under `src/editor/editors/` (`src/editor/Inspector.tsx` re-exports it). No behaviour change.

## Unreleased: v0.6 F-V06-1 fix & tenant validation closure (2026-12-07)
### Fixed (`F-V06-1`, `TENANT_OBSERVED_ONCE`, D-046)
- Image compressor (`imageCompress.ts`) still accepts PNG, JPEG, and WebP uploads, checks the resized image for transparency (`alpha < 255`), and encodes as PNG when transparent or JPEG otherwise (never WebP, which SharePoint's extraction pipeline does not support).
- Legacy draft projects containing `image/webp` still load safely and surface `asset-unsupported-format` in `validateProject`; `validateHtml` (`data-uri-type`, `image-source`) and `scanExport` allow `data:image/(png|jpeg);base64,` only.
- Pages with embedded images omit Studio's `<meta http-equiv="Content-Security-Policy">` tag so SharePoint Online can serve extracted Site Assets URLs (platform CSP stays in force). Zero-image exports remain byte-identical with `STATIC_CSP` / `INTERACTIVE_CSP`.
- `Images` and `Export Readiness` panels display a clear notice about SharePoint `Site Assets` extraction and conditional `<meta>` CSP omission. `ValidationReport` adds `html.cspOmittedReason` and allows `html.csp: null` when images are embedded (`npm run schemas` regenerated).
### Tenant retest & v0.6 status (`TENANT_VALIDATED_ONCE`)
- Tenant run 2 (`2026-12-07`): manual SharePoint Online retest of the 75 KB Studio-exported artifact (`tmp-v06-f-v06-1-retest.html`) passed `V06-T06` (opaque JPEG & transparent PNG `<img>`) and `V06-T07` (dark/light Hero JPEG + Section JPEG backgrounds with scrims); `F-V06-1` is **FIXED / VERIFIED (`TENANT_OBSERVED_ONCE`)**. `V06-T08` stays `PARTIAL` (near-10 MB upload observed in Run 1; JPEG/PNG render re-verified at ~75 KB in Run 2). Overall v0.6 readiness: **`TENANT_VALIDATED_ONCE`** (not production-ready).

## Unreleased: v0.6 tenant run 1 (2026-12-04)
### Observed (TENANT_OBSERVED_ONCE)
- Themes, system fonts, inline SVG icons, layout CSS and the details/summary accordion render in SharePoint view mode (and edit mode for display); see `docs/testing/v0.6-visual-studio-checklist.md` §6.
### Found (not fixed yet)
- F-V06-1: SharePoint moves embedded base64 images to Site Assets and serves them from a cache URL; Studio's `img-src data:` CSP blocks them, and WebP is not supported by that pipeline. Images and image backgrounds therefore show placeholders or the fallback colour. A fix awaits the owner's decision.

## Unreleased: v0.6 Visual & UX Studio, Phase 4 editor and templates (2026-12-04)
### Added
- Editor layout: grouped top bar, left sidebar tabs (Page, Theme, Images, Data, All) with keyboard support, Canvas Focus mode, 1440 px preview width.
- "Add section" presets: Hero banner + CTA, KPI summary row, Quick links grid, FAQ accordion, 2:1 highlight split, Milestone timeline.
- Team / Department Hub template; every other template (except the Compatibility Baseline) refreshed with v0.6 themes and components.
- `docs/testing/v0.6-visual-studio-checklist.md`: gates, invariants, security pass and tenant protocol V06-T01..T08.
### Changed
- Accent colour moved from the top bar to the Theme tab. Image usage reads "Used in 1 image + background", "Used as background" or "Unused (not exported)".
- Large projects update the preview after a short pause in typing, so typing stays responsive.
### Not done
- Tenant validation of every v0.6 construct (TENANT_TEST_REQUIRED). Tabs component (TP-009) still deferred.

## Unreleased: v0.6 Visual & UX Studio, Phase 3 images (2026-12-04)
### Added
- Images stored once per project (`page.assets`, content hash), compressed in the browser (resize, WebP/JPEG/PNG, metadata removed, brightness measured). Nothing is uploaded anywhere.
- Image component (alt text or decorative, caption, shape, fit, width) and image backgrounds for Hero (automatic dark/light overlay) and Section (light overlay).
- Images panel (sizes, usage, remove unused) and an Export Readiness size breakdown.
- Limits in encoded bytes: 1 MB per image (warning over 300 KB), 5 MB embedded per page (warning over 2.5 MB), warning over 8 MB of HTML.
### Changed
- Export validator: only base64 PNG/JPEG/WebP data URIs are allowed; images must be embedded by Studio; embedded images are counted separately from external references; inline-handler detection inspects attribute names only.
- Non-classic themes: straight accent strips, equal KPI heights in rows, 2:1 / 1:2 columns aligned to the top.
### Not done
- No SharePoint compatibility claimed for embedded WebP/JPEG/PNG or CSS image backgrounds: LOCALLY_TESTED, tenant items V06-T06..T08 pending.

## Unreleased: v0.6 Visual & UX Studio, Phase 2 components (2026-12-04)
### Added
- 80 Lucide icons (ISC; some Feather-derived, MIT) as allow-listed static geometry with a searchable icon picker; projects store only icon names.
- Components: Hero (eyebrow, title as h1 or h2, subtitle, icon, up to two buttons: primary filled, secondary outlined; gradient, solid or soft accent background), Link Cards (up to 12, icons, 2/3/4/auto columns), Accordion (native details/summary, no script).
- KPI extras (icon, badge, trend with text, progress bar with text) and callout extras (title, icon, Error and Neutral tones).
- Section layouts 2:1 and 1:2 (stack on narrow screens).
### Changed
- Non-classic themes: accent strips drawn as inset shadows (no tapered corners on rounded cards), no strip on KPI cards; Fluent Light and Slate use a tinted page canvas and no h1 rule; Warm uses serif headings with a sans-serif body. Classic and every v0.5 export are unchanged.
### Not done
- No SharePoint compatibility claimed for details/summary, inline SVG icons or the new CSS: LOCALLY_TESTED, tenant items V06-T03..T05 pending.

## Unreleased: v0.6 Visual & UX Studio, Phase 1 themes (2026-12-04)
### Added
- Theme engine (`page.theme`, D-040): six presets (Classic, Fluent Light, Slate, Teal, Warm, High contrast), five system font stacks plus a separate heading font, corners, surfaces (flat, outlined, soft shadow), spacing and a default chart palette. No web fonts, no external resources, CSP unchanged.
- WCAG contrast guard in core: derived link, focus and accent colours always reach 4.5:1 (text) and 3:1 (focus, status and control colours); changes are reported in the Theme panel and as a `theme-contrast-adjusted` warning.
- Theme panel in the editor with swatch cards, font and layout choices and a live contrast report.
- Frozen v0.5 golden exports for ten legacy projects (byte-identical classic theme) and a theme e2e suite (axe WCAG 2.1 AA and 320 px for 6 themes x 7 templates).
### Changed
- New projects start with Fluent Light. Projects saved before v0.6 (no theme) keep the exact v0.5 look; the Compatibility Baseline template is unchanged.
### Not done
- No SharePoint compatibility is claimed for the new styles: LOCALLY_TESTED, tenant items V06-T01/T02 pending.

## 0.2.0 — Unreleased (milestone M2: real-tenant validation preparation)
### Added
- **SharePoint Compatibility Baseline** template (H1, paragraph, special characters, callout, manual KPI, Excel-bound KPI `Summary!B7`, Excel-bound `Issues` table, long/unbroken text, same-site and external placeholder links, markup-like workbook values, export timestamp and Studio build id).
- `link` and `stamp` (export info) components; link targets restricted to root-relative paths and https.
- **Tenant Test Export**: normal static export plus a separate machine-readable validation report (exact UTF-8 bytes, % of 10 MB, SHA-256, CSP, script/resource/link counts, validation issues). Report downloads separately because Studio has no folder export.
- `docs/testing/real-tenant-baseline.md` (19-case manual protocol), result Zod schema with secret-pattern guard, generated JSON Schemas and example (`npm run schemas`), `npm run validate-result`.
- `docs/security/csp.md`: directive-by-directive CSP review; CSP value exported as `EXPORT_CSP` and pinned by a test.
- 50 new unit tests and 3 new e2e tests (baseline content, text-only workbook values, no scripts/resource references, UTF-8 size, SHA-256, schema validation, real-browser check of the downloaded file).
### Changed
- `renderPage(project, ctx?)` accepts a render context; export validator treats external `<a href>` as a warning and rejects `<base>`; CSS wraps long unbroken text (`overflow-wrap:anywhere`).
- Top bar is sticky (carried over from M1 fix); Export HTML now stamps the export time/build when an export-info component is present.
### Not done
- No SharePoint compatibility is claimed. The manual tenant protocol has not been run.

## 0.1.0 — Unreleased
### Added
- Editor (React + Vite): outline, inspector, sandboxed live preview, validation panel, platform capability panel.
- Components: heading, text, callout, KPI, table. Project save/open as validated JSON.
- Excel local import (`.xlsx`, browser-only), snapshot bindings for cell, single-cell named range and Excel table.
- Refresh-snapshot workflow with change preview (`17 → 23`) and accept/cancel.
- Static export: single self-contained HTML, no scripts, escaped values, restrictive CSP meta.
- Export validator for documented SharePoint constraints (10 MB, no external scripts/resources, no fetch/XHR/WebSocket/Graph/REST/localStorage, no editor runtime).
- Vitest unit tests and Playwright e2e tests; synthetic fixture `fixtures/project-status.xlsx`.
- Research notes with Microsoft sources.

## 0.3.0 — Unreleased (experimental SharePoint Live Excel)
### Added (feature-flagged: `VITE_EXPERIMENTAL_EXCEL_LIVE=true`; off by default)
- Experimental SharePoint Live Excel based on an undocumented behavior observed in one tenant (contract revision `observed-2026-11-r1`): manifest compiler, inline runtime, xlsx-sheets and CSV parsers, A1 cell selection, Live Excel KPI, snapshot fallback, Mock LiveData preview, LD-09 probe page.
- Export profiles: Static Safe (default, byte-identical to the previous export) and Interactive Safe (adds `script-src 'unsafe-inline'`).
- Validation report: `exportProfile` and `liveData` section; schemas regenerated.
- Docs: observed contract, experiment ledger, threat model, controlled tenant test protocol, audit, Copilot issue write-up.
### Changed
- Export validator is profile-aware (strict manifest, runtime equality, CSP-matches-profile, extra forbidden APIs).
### Not done
- LD-06, LD-07 (security gate), LD-10; no list/range/table/chart live components; no tenant validation of Studio's runtime.

### 0.3.0 addendum: LD-09 (2026-11-27)
- Fixed (by disabling): A1 addressing of live data. The host CSV drops leading blank rows, so a CSV row is not an Excel row. Live KPIs now fail validation with `live-addressing-disabled`; the runtime reports `addressing-unsupported` and never a value; the mock preview emits the observed shape. Snapshot Excel A1 binding is unchanged.

### 0.3.0 addendum: label-adjacent selector (2026-11-27)
- Added: experimental `label-adjacent` Live KPI selector (row label + adjacent value) over the observed trimmed grid; runtime error codes `label-not-found`, `ambiguous-label`, `adjacent-value-missing`, `adjacent-value-empty` and configuration codes; editor fields (worksheet, row label, label column, value offset, case-sensitive, trim, allow empty); mock scenarios for duplicate label, missing label and missing value; report section `liveData.selectors` (label length only).
- Changed: Live KPIs no longer have a `cell`; old projects load as `deprecated-cell` (warning, export blocked, never converted). Interactive Safe export is available again for valid selectors.
- Removed: the positional runtime functions (`readCell`, `parseCell`) and `parseLiveCellAddress`.

### 0.3.0 addendum: LD-10 (2026-11-27)
- Docs only: Studio's label-adjacent export validated in one tenant (view mode, stored-file comparison, Edit mode). No code change.

### 0.3.0 addendum: LD-07 (2026-11-27)
- Docs only: permission isolation validated in one tenant with a non-admin TEST_VIEWER (page yes/workbook no gave `access-denied` and labelled fallbacks; adding workbook Read gave live 23 and 46). Restoration recorded as partially restored (SharePoint-managed residue, no content access).

## 0.4.0 - Unreleased (SharePoint data foundation, design time)
### Added
- Provider-neutral data model, SharePoint list schema normalisation (explicit native to Studio type mapping, system-field policy), defensive SharePoint URL parser, type-aware transforms (filter, sort, aggregate, group), deterministic suggestions, `.sphs-schema.json` import/export, sanitized diagnostics.
- Data Sources panel: parse a pasted URL, schema import (offline), CLI for Microsoft 365 connection through a local companion (`npm run companion`), schema grid with include and display-type overrides, optional memory-only sample rows (25, max 50), suggestions with accept/reject, masked identity, connector-switch confirmation.
- Local companion (`companion/`), typed CLI operation layer, Browser Bridge protocol, request allow-list, mock transport and a tested extension permission draft (no extension shipped).
- `page.dataSources` in projects (default empty; existing projects load unchanged).
- Docs: architecture, connectors, discovery threat model, research references, test plan and audit.
### Not done
- Real-CLI run, Browser Bridge extension, controlled tenant discovery (M6), SharePoint List LiveData (research only; provider disabled).

### 0.4.0 addendum: M6-B (2026-11-27)
- Verified the Browser Bridge read-only REST plan against a real three-item test list (fields collection GET, property names, item shapes). Corrections: calculated OutputType, number decimals/percentage from the schema XML, SharePoint-maintained base columns, tolerant SchemaXml, same-origin path builder. M6-A (real CLI) is BLOCKED_BY_CLI_AUTH_SETUP.

## Unreleased: M4 Browser Bridge prototype (development extension)
### Added
- `browser-bridge-extension/` (MV3, unpacked, build `npm run bridge:build`): popup, service worker, one injected same-origin GET reader with in-tab minimization.
- Companion bridge routes (`/v1/bridge/*`), broker, session lifetime (idle 30 min, 2 h, Disconnect), signed answers to the extension.
- Studio "Edge session" connection method, signed status with countdown, explicit preview confirmation, schema counts after loading.
- `bridge:typecheck|lint|test|build` scripts; 51 new unit tests, 3 new e2e tests.
### Changed
- One shared request policy (`src/core/bridge/allowlist.ts`); limits: 500 fields, 26 requested / 25 transferred rows. The draft manifest was retired in favor of the real one.
### Not done
- The extension was not installed and no tenant request was made.

## Unreleased: M5 data-bound page components
### Added
- Data Table, Data KPI and Data Cards components; binding model, view models, add-to-page wizard, suggestions with Preview/Add, canvas states, memory-only preview store, reconnect flow for saved sources.
- Snapshot export with informed confirmation; export blocked for preview and live modes; SharePoint List live shown as experimental-disabled.
- 27 unit tests, 4 e2e tests (including an axe-core run over every component state).
### Changed
- Studio's preview iframe renders with preview rows (editor target); exports and validation render without them. The exporter now imports pure data modules (`binding`, `viewModel`, `transform`, `types`); the boundary test pins that.


## Unreleased: M4/M5 controlled real-browser validation (2026-11-29)
### Docs only (no code change)
- M5-RB-10 PASS: GET-only SharePoint boundary observed by the user in Edge DevTools (four path categories, no write verb, `contextinfo`, `$batch`, permission, sharing or role-assignment endpoint).
- U1 resolved, U2 observed as finding B1 (service worker suspended about 30 s after connecting; next job times out), U3 partly verified; new LOW finding B2 (status text shows 2 hours with `--session-hours 8`).
- 2026-11-27 component observations recorded as user-reported only.


## Unreleased: M4.1 Browser Bridge MV3 lifecycle hardening (2026-11-29)
### Fixed
- B1: a suspended extension service worker no longer leaves Studio "Connected" until a 30 s timeout. Liveness model in the broker, immediate `extension-paused` failure, PAUSED/RECONNECTING states, one-time reconnect code with worker epochs (companion route `/v1/bridge/reconnect`, Studio operation `reconnect`).
- B2: Studio shows the companion's negotiated idle and maximum session length; fixed lengths removed from labels and messages.
### Security
- Independent review findings M1, M2, L3 to L9 fixed (see the audit). Manifest unchanged.
### Tests
- `tests/bridge-lifecycle.test.ts` (17), 2 e2e tests (PAUSED, fast failure, reconnect, axe, 8 h timing).

### M4.1 addendum: controlled Edge retest (2026-11-29)
- Docs only: M4.1-RB-01 PASS in real Edge (PAUSED detection, fast failure, three reconnects across 30 s, 2 min and 5 min idle, B2 display, Disconnect). B1 resolved in the controlled test, B2 resolved; UX1 (manual reconnect) recorded as LOW.


## Unreleased: L1 SharePoint List LiveData research (2026-11-29)
### Added (research only; nothing enabled)
- Observed contract and experiment ledger for SharePoint List LiveData (manifest, result shape, refresh, variants, CSP, edit mode, threat notes).
- `src/core/livedata/research/listRows.ts`: defensive reader for the observed `rows` result that projects to allow-listed fields; synthetic fixtures `tests/fixtures/livedata-list/`; 6 tests. Not imported by any runtime.
- `INTERNAL_NAME_RE` exported from `src/core/data/types.ts`.

## Unreleased: SharePoint List LiveData provider (experimental) (2026-11-29)
### Added (off by default: VITE_EXPERIMENTAL_LIST_LIVE=true; export gated until L2-PERM)
- `src/core/livedata/list/`: parser for the observed `rows` format, default-deny projection, conservative coercion, provider (minimum manifest entry, masked diagnostics), page runtime built from the same TypeScript (`npm run runtime:list`).
- Live Data Table, KPI and Cards in Interactive Safe exports, per-component states, labelled snapshot fallback, fixed refresh message with cooldown; editor live mode, source configuration form with notices, mock LiveData preview.
- Interactive live table: search, sortable columns, pages (10/25/50), accessible controls.
- Chart foundation: grouped aggregation and static accessible SVG with a data table (not yet a page component).
- Tests: parser, projection, coercion, runtime (jsdom), interactive table, charts, Playwright (Chromium runtime, axe, keyboard).
### Changed
- Zod-free helpers moved to `data/names.ts` and `data/bindingCore.ts` (re-exported); the disabled list placeholder provider was removed.

### 2026-11-30 addendum: data at rest
- Live SharePoint List components embed and save no rows (snapshot and runtime fallback removed for live); `projectAtRest` on save/load.
- Wording: live "List records are loaded by SharePoint when the page opens. Studio does not embed list rows in the HTML file.", snapshot "Data is embedded in this HTML file and will not automatically update.", audience warning, configuration values identified.
- Release-blocking `tests/zero-data-at-rest.test.ts`; audit H1 reclassified.

### 2026-11-30 addendum: L2-RB-01 and L2-PERM
- Controlled tenant tests: Studio-generated List LiveData page PASS; permission isolation PASS once (page yes / list no gives no rows; list Read gives rows; restored).
- New runtime states `NOT_DELIVERED` and `NO_ROWS_DELIVERED` so a denial or zero rows never reads as an empty list (audit M6 closed).

### 2026-11-30 addendum: gate removal
- Removed the temporary `VITE_EXPERIMENTAL_LIST_LIVE_TENANT_TEST` flag and the L2-PERM export gate. Experimental builds export List LiveData after the explicit acknowledgement; default builds cannot. New acknowledgement text and permission notice (observed once; Studio does not control authorization).

### 2026-11-30 addendum: chart page component
- New data component `dataChart` (bar, line, doughnut) with summary, value labels and a data table; works as snapshot, design preview and experimental Live SharePoint List; covered by ZERO_DATA_AT_REST, unit, Playwright and axe tests.

### 2026-11-30 addendum: regional LiveData coercion (experimental)
- List LiveData sources can carry a SharePoint regional profile; DD/MM/YYYY HH:mm date-times (civil, no time zone), grouped numbers and Yes/No are read for KPIs, filters, sorting and charts; uncertain values stay text and are counted as excluded.
- Data Explorer shows how each column's LiveData is interpreted.

### 2026-11-30 addendum: dashboard productivity
- Charts: group dates by day, month or year; order bars by value or group.
- Suggested charts by column type and a "SharePoint List Dashboard" template (all components start in design preview).
- Data source status panel (connection, sample, List LiveData, regional profile, components by mode, what blocks export).
- Interactive live table: Clear search, First and Last page, sort announced.

### 2026-11-30 addendum: automatic regional settings
- Browser Bridge reads the site's regional settings and time zone (two fixed read-only GETs, minimized in the tab) when a list schema is loaded; the Data sources panel shows them in plain language. Pasting responses is now an Advanced/Offline fallback.
- The site time zone is kept as metadata only; LiveData date-times are never converted.

### 2026-11-30 addendum: v0.5 Technical Preview integrated and validated once
- Merged the v0.5 Technical Preview work (Start experience, templates, Sections, Timeline, Export Readiness, rebind, grouped blockers, undo/redo, Chart Inspector).
- Fixed: Timeline steps numbered once; Export profile choice in List LiveData-only builds; regional profile shows separators, grouping and negative sign.
- Controlled tenant validation T05-01 to T05-07 passed once on an isolated synthetic test site.

### 2026-11-30: v0.5 Technical Preview milestone closed
- Release notes: `docs/releases/v0.5-technical-preview.md` (classification TECHNICAL_PREVIEW_VALIDATED_ONCE, known limitations).
- Lint ignores the List-only Playwright build output (`dist-listonly`).
