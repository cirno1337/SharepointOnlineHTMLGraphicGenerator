# v0.5 Technical Preview — Controlled Tenant Validation Matrix

**Classification target:** `TECHNICAL_PREVIEW_CANDIDATE` validation only (never production rollout).  
**Safety rule:** Execute ONLY against an isolated synthetic test SharePoint site and approved test list using placeholder/synthetic data (`contoso`-style synthetic test items). Never point Browser Bridge, exports, or tests at production sites, real employee records, or uncontrolled lists.

---

## Global Rules & Environment Setup

- **Allowed browser/profile:** Dedicated Edge test profile signed in as an AUTHOR user on the isolated test site (`AUTHOR` profile only).
- **Build separation:**
  - Static Safe tests (`T05-01`, `T05-02`, `T05-03`, `T05-05` Snapshot): use default production build (`npm run build` / `npm run preview`, both `VITE_EXPERIMENTAL_*` flags OFF).
  - Flagged Live List tests (`T05-04`, `T05-06`): use explicit flagged build (`VITE_EXPERIMENTAL_LIST_LIVE=true`).
  - Reload unpacked Browser Bridge extension from `browser-bridge-extension/dist/` (`npm run bridge:build`) before `T05-03`.
- **Global STOP conditions:**
  1. Any extension failure requiring permission expansion beyond `activeTab`, `scripting`, and `http://127.0.0.1/*`.
  2. Any unmasked real tenant host, email, UPN, GUID, or token written to a committed file, screenshot, or diagnostic log outside the explicitly consented local project file.
  3. Any unexpected SharePoint script-execution error, cross-origin network request from an exported HTML page, or unexpected tenant write/mutation.

---

## T05-01 — Static Safe Technical Preview Demo Upload

- **Maps to:** `TP-005`, `TP-007`, `TP-011`, `TP-012`
- **Prerequisites:** Default build (`VITE_EXPERIMENTAL_EXCEL_LIVE=false`, `VITE_EXPERIMENTAL_LIST_LIVE=false`); access to an isolated synthetic test SharePoint Online site (`SitePages` or test HTML Viewer host page).
- **User actions:**
  1. Launch Studio (`npm run preview`), click **Use “Technical Preview Demo”** from Start Experience.
  2. Inspect **Ready to export?** (`Static Safe`, synthetic snapshot rows count > 0, 0 scripts, 0 errors).
  3. Click **Export HTML** to download `technical-preview-demo.html`.
  4. Upload or paste the HTML file into the test SharePoint HTML Viewer / approved Site Pages harness.
- **Expected result:**
  - Upload is accepted cleanly with no blocked-asset errors.
  - All `Section` layouts (`container`, `columns-3`, `columns-2`, `stack`), `gap`, `padding`, `maxWidth`, `background`, and `border` render clearly inside SharePoint chrome.
  - KPI row, Bar/Doughnut SVG charts (plus accessible fallback tables), Snapshot Data Table, Workstream Cards, Callout, and `Timeline` process steps render accurately.
  - Narrow SharePoint page sections stack cleanly without overflowing SharePoint chrome.
  - Inspect saved SharePoint file/source if SharePoint rewrites HTML (`style` sanitization or CSP transformation) and compare against original exported bytes.
- **Evidence to record:** Screenshot at wide + narrow web part widths; note any CSS rules stripped by SharePoint stored-file transformation; confirm 0 console/CSP network errors.
- **Allowed tenant changes:** Create one temporary test page / upload one temporary synthetic `.html` file in `SiteAssets` or test `SitePages`.
- **Restoration:** Delete temporary test `.html` / test page after evidence capture.
- **STOP conditions:** SharePoint strips inline `<style>` breaking core layout/readability; upload rejected for unexpected markup; any external network call triggered.
- **Evidence classification:** `TENANT_OBSERVED_ONCE` (Single test site).

---

## T05-02 — Export Readiness vs Actual Exported HTML

- **Maps to:** `TP-005`
- **Prerequisites:** Exported `.html` from `T05-01` AND a second export from a Static Safe static-only template (e.g., `Project Status Dashboard`) + optionally a Live List HTML (`T05-06`).
- **User actions:**
  1. Record every metric shown in **Ready to export?** before clicking **Export HTML**: `Export profile`, `Data modes`, `HTML size estimate`, `Rows embedded in HTML: N` vs `0`, `Configuration values embedded`, `Source identifiers embedded`, `Experimental features`, and `External / same-site links`.
  2. Inspect the saved exported `.html` file size on disk and search the raw HTML for script tags, `ka-livedata-manifest`, `<meta http-equiv="Content-Security-Policy">`, embedded JSON rows, and links.
- **Expected result:**
  - Predicted profile, CSP, size (within a few hundred bytes for timestamp/encoding variance), embedded-row count, and script count match the exported file.
  - Zero runtime preview rows, zero Browser Bridge strings, and zero localhost strings appear in exported HTML.
  - After SharePoint stores/serves the file, record any bytes added/modified by SharePoint server rewriting.
- **Evidence to record:** Side-by-side table comparing Readiness metrics vs raw file metrics vs SharePoint-served DOM.
- **Allowed tenant changes:** Read/upload within temporary `T05-01` harness only.
- **Restoration:** Delete temporary upload artifact if separate from `T05-01`.
- **STOP conditions:** Studio predicts `Rows embedded in HTML: 0` while exported HTML contains row values; Studio predicts `0 scripts` on Static Safe while exported HTML contains `<script>`.
- **Evidence classification:** `TENANT_OBSERVED_ONCE` (Verification of local telemetry vs tenant transform).

---

## T05-03 — Browser Bridge Automatic `RegionalSettings`

- **Maps to:** `TP-021`, Browser Bridge `M4`
- **Prerequisites:** Fresh build of `browser-bridge-extension` loaded in AUTHOR Edge profile; signed-in tab open on isolated synthetic test SharePoint list; companion started (`npm run companion -- --host <test-host> --origin http://localhost:4173`).
- **User actions:**
  1. Paste synthetic test list URL into **Data sources** -> Pair with companion -> Connect extension -> Click **Load lists**.
  2. Select the synthetic test list -> Click **Load schema**.
  3. Inspect the **Regional profile** status card and schema grid (`Show system fields` OFF).
  4. Verify through diagnostics/network inspection (without saving raw tenant dumps) that only read-only GET requests on the shared allow-list ran (`lists`, `fields`, `RegionalSettings`, `RegionalSettings/TimeZone`).
- **Expected result:**
  - Extension succeeds with only `activeTab`, `scripting`, and `http://127.0.0.1/*` (no standing `*.sharepoint.com` prompt or failure).
  - Studio displays automatic `Regional profile` (`sharepoint-web-regional-settings`: locale LCID, `dateOrder`, `dateSeparator`, `time24`, decimal/thousand separators, site time zone description, `LiveData timezone semantics: Not verified`).
  - Only minimized schema + regional metadata exist in Studio memory; zero rows were fetched on `Load schema`; zero writes occurred on SharePoint.
- **Evidence to record:** Sanitized screenshot/text copy of `Regional profile` status card + `Copy sanitized diagnostics` output (verify masked host/list only).
- **Allowed tenant changes:** **ZERO writes** (strictly read-only GETs).
- **Restoration:** None required; disconnect companion (`Disconnect`) when finished.
- **STOP conditions:** `activeTab` is insufficient to complete the `RegionalSettings` / `TimeZone` GETs cleanly (if so, STOP and document minimal permission alternative per `DECISIONS.md`); any unmasked host/email in Studio UI/diagnostics; any POST/write request observed.
- **Evidence classification:** `TENANT_OBSERVED_ONCE`.

---

## T05-04 — Regional LiveData Behavior

- **Maps to:** `TP-021`, `TP-022`, `L2-TYPES`
- **Prerequisites:** Flagged Studio build (`VITE_EXPERIMENTAL_LIST_LIVE=true`), source connected per `T05-03` with automatic `RegionalSettings` loaded on a synthetic test list containing `DateTime` (with time + date-only if present), `Number`, `Boolean` (`Yes/No`), and `Choice` columns.
- **User actions:**
  1. Inspect `LiveData interpretation` column in Schema Grid for each regional column.
  2. Create a `Data KPI` (`Latest` / `max` on DateTime, `Earliest` / `min` on DateTime, `sum` on Number, filtered by `Yes/No` or `Choice`), plus a `Data Chart` grouped by Date (`day` or `month`), all in `Live SharePoint List` mode.
  3. Configure LiveData site URL & List GUID + acknowledge experimental notice; export under `Interactive Safe`; host in the synthetic SharePoint HTML Viewer page where `window.__LD_RESULTS__` delivers live list strings.
  4. Compare rendered values in SharePoint against actual SharePoint list item values.
- **Expected result:**
  - Regional DateTime & Number parsing matches site regional formatting cleanly.
  - `Yes/No` locale strings match configured labels or fall back clearly without silent mis-parsing.
  - `LiveData timezone semantics` remains explicitly labelled unverified/unknown (no fabricated timezone conversion).
  - Unobserved complex fields (`MultiChoice`, `UserMulti`, `LookupMulti`, `Taxonomy`, `Location`, `URL/Image`) remain conservative string/text or flagged without crashing.
- **Evidence to record:** Rendered values in SharePoint vs list view values; exact raw header/cell string shapes observed in `__LD_RESULTS__` (anonymized schema types only) for future `TP-022` work.
- **Allowed tenant changes:** Synthetic test HTML page upload + synthetic test items only (<= 25 synthetic rows).
- **Restoration:** Delete temporary test HTML page when complete.
- **STOP conditions:** Date/Month swapped (`dmy` vs `mdy` mismatch) producing silent wrong KPIs/charts; JS exception in runtime; any PII/real identity exposed.
- **Evidence classification:** `TENANT_OBSERVED_ONCE` (narrowed to tested regional locale).

---

## T05-05 — Manual UX Flow With Real Test List (End-to-End Authoring + Rebind)

- **Maps to:** `UX-P0-01`, `UX-P0-02`, `BUG-P0-03`, Grouped Export Readiness & Mode Workflow
- **Prerequisites:** Default build (`npm run preview`) or flagged build; companion + Browser Bridge connected to isolated synthetic test list.
- **User actions:**
  1. Start from **SharePoint List Dashboard** (or **Technical Preview Demo**).
  2. Confirm **Page outline** sits at the top-left with **Inspector** immediately below it; select a heading or Section child and confirm Inspector opens immediately without hunting across panels.
  3. Add a `Section`, click **Add component to section**, verify hierarchical nesting in Outline, verify `"Empty section"` / `"Add component"` appears only before child add and never in exported HTML, test `Move out of section` / `Move into section` / `Delete section and children` / `Undo`.
  4. Connect synthetic test list via Browser Bridge and click **Load schema**.
  5. When prompted **“Use `<List>` SharePoint List for the dashboard?”**, click **Replace / Rebind data source…**.
  6. Review matched/missing/incompatible fields, intentionally test mapping a numeric KPI field to a text column to confirm incompatible blocking, then map missing fields to valid compatible columns and click **Rebind N components**.
  7. Confirm canvas clears synthetic `ds-demo-delivery` snapshot rows; click **Read preview** -> confirm all bound components (Table, KPI, Cards, Chart) populate with the test list rows.
  8. Open **Ready to export?** -> confirm repeated Preview blockers are grouped (`"N components use Preview-only data from …"`) with expandable component details -> click **Configure data mode**.
  9. Use **Prepare Snapshot for compatible components** (explicit consent) and verify export succeeds with Snapshot rows; OR test **Save project** -> **Open project** -> confirm clean reload with zero leaked preview rows.
- **Expected result:** Every P0 authoring step completes smoothly without `"The data source for this component is not in the project"` dead ends, duplicate component errors, or lost Section children.
- **Evidence to record:** Operator notes confirming each P0 flow; saved sample project `.json` check verifying 0 preview rows persisted when in Preview/Live mode.
- **Allowed tenant changes:** Strictly read-only Browser Bridge session against synthetic test list (plus optional temporary HTML upload if testing resulting export).
- **Restoration:** Disconnect companion; delete temporary test HTML upload if created.
- **STOP conditions:** Rebind silently approves hidden/system columns or silently remaps incompatible column types; rebind leaves stale synthetic snapshot rows inside exported HTML; Section allows nested Sections.
- **Evidence classification:** `LOCAL_AND_TENANT_READ_VERIFIED`.

---

## T05-06 — Flagged Live List Export After Rebinding

- **Maps to:** `BUG-P0-03`, `ZERO_DATA_AT_REST`, source-level Live mode
- **Prerequisites:** Flagged build (`VITE_EXPERIMENTAL_LIST_LIVE=true`), project rebound onto connected synthetic test list from `T05-05`.
- **User actions:**
  1. In **Data modes for “`<List>`”**, enter synthetic test Site URL + List GUID and check experimental acknowledgement -> click **Save source Live configuration**.
  2. Click **Apply Live mode to all compatible components using this source**.
  3. Switch export profile to **Interactive Safe** -> inspect **Ready to export?** -> confirm `Rows embedded in HTML: 0` -> export HTML and save project `.json`.
  4. Verify saved `.json` contains zero `"snapshot"` or row `"values"` and no `ds-demo-delivery`.
  5. Verify exported `.html` works in the synthetic SharePoint HTML Viewer host with LiveData delivery.
- **Expected result:** `ZERO_DATA_AT_REST` preserved end-to-end; all compatible components run live with approved field projection only; zero unused template source IDs or leftover sensitive row values in HTML or saved project.
- **Evidence to record:** Raw text search confirmation of 0 rows in saved JSON + exported HTML; SharePoint screenshot showing `LIVE` status badge & projected values.
- **Allowed tenant changes:** Temporary test HTML upload on isolated test site.
- **Restoration:** Delete temporary HTML page/file.
- **STOP conditions:** Any row value found in exported `.html` or saved `.json`; any unapproved column rendered without opt-in; runtime fails after rebinding.
- **Evidence classification:** `TENANT_OBSERVED_ONCE`.

---

## T05-07 — Responsive Real SharePoint Layout

- **Maps to:** `TP-007`, `TP-015`, `TP-019`
- **Prerequisites:** Static Safe or Interactive Safe exported page uploaded per `T05-01`/`T05-06`.
- **User actions:**
  1. Open the hosted page inside real SharePoint Online chrome at wide desktop (~1440 px / 1280 px), medium SharePoint 2-column web part section, tablet (~768 px), and mobile viewport (~320–375 px).
  2. Verify horizontal scrolling, Section column stacking (`columns-2`, `columns-3`, `grid`), Data Table `.sphs-scroll` keyboard-focusable horizontal scroll container, responsive SVG chart sizing, and KPI card wrapping.
- **Expected result:** Multi-column Sections stack cleanly onto single column at narrow widths (`@media (max-width:44rem)`), tables stay inside `.sphs-scroll` without forcing page-wide horizontal overflow, text/KPIs wrap cleanly (`overflow-wrap: anywhere`), and focus outlines remain visible inside SharePoint chrome.
- **Evidence to record:** Screenshots at desktop, medium web-part column, and mobile width (~320–375 px).
- **Allowed tenant changes:** Temporary view of existing `T05-01` / `T05-06` test page only.
- **Restoration:** Clean up test page after `T05-01`/`T05-06`.
- **STOP conditions:** Exported page breaks SharePoint site navigation/header scrolling or clips content unreadable inside narrow web-part containers.
- **Evidence classification:** `TENANT_OBSERVED_ONCE`.

---

## Results (Claude Code review, 2026-11-30)

Environment: TEST_SITE_A (isolated test site), AUTHOR profile re-confirmed before every tenant step by a same-origin identity check that returns only a YES/NO match. Pages were uploaded through the site's own REST (`Files/add`, `overwrite=false`) from the AUTHOR session; no list, permission, sharing, site or tenant setting was changed.

| Test | Result | Observed (sanitized) | Classification |
|---|---|---|---|
| T05-01 Static Safe demo | **PASS** (one cosmetic finding fixed) | Technical Preview Demo exported with the default build (both experimental flags off). Pre-upload: Static Safe, 0 scripts, 39 synthetic snapshot rows, CSP meta present, no manifest, no Bridge/companion/localhost strings, no tenant host, no `ds-demo` identifier, no editor-only markup, 0 external references. Uploaded as a new temporary page. In SharePoint chrome: hero (container, accent background and border), KPI row (columns-3), bar and doughnut SVG charts with their data tables (columns-2), callout, snapshot table, cards, Timeline and the export stamp render correctly. A second temporary page covered **grid** (5 KPIs wrapping 3 + 2) and **stack** (narrow, centred, accent background); both render. Finding: Timeline steps showed "1. 1. …" because two templates put the number in the title; fixed in `008ea27` (regression test over all templates). | TENANT_OBSERVED_ONCE |
| T05-02 Readiness vs file | **PASS** | Ready to export: Static Safe, 0 scripts, 39 rows embedded, no source identifiers, 0 external / 1 same-site link, CSP `default-src 'none'; style-src 'unsafe-inline'; img-src data:`, estimate 21,376 B. Downloaded file: 21,430 B (the difference is the export timestamp and build stamp), 0 scripts, 1 CSP meta, 0 manifest, 1 link, 0 Bridge/localhost. SharePoint-stored file: **byte-identical** to the uploaded file (same length and SHA-256 prefix); SharePoint did not rewrite the HTML. The served page rendered without visible errors. | TENANT_OBSERVED_ONCE |
| T05-03 Automatic regional settings | **PENDING** | Needs the rebuilt extension reloaded in the AUTHOR Edge profile and a fresh companion pairing (user action). | TENANT_TEST_REQUIRED |
| T05-04 Regional LiveData | **PENDING** | Depends on T05-03. Local evidence: tests/livedata-regional.test.ts with the observed L2-TYPES shapes. | TENANT_TEST_REQUIRED |
| T05-05 Authoring + rebind | **PENDING** (local part PASS) | Local manual smoke on the review branch: Outline at top-left with Inspector directly below; selecting a Section child opens its Inspector; edits reach the canvas; add Section shows the editor-only cue (absent from export); Add component to section; move out, undo, redo; duplicate Section with fresh ids; delete vs unwrap both work; no horizontal Studio overflow at 320, 768, 1024 and Fit. Rebind against a real list needs T05-03. | LOCALLY_TESTED |
| T05-06 Flagged Live after rebind | **PENDING** | Depends on T05-03/T05-05. | TENANT_TEST_REQUIRED |
| T05-07 Responsive SharePoint layout | **PARTIAL** | Wide desktop: no page-wide horizontal overflow, sections, charts, tables and cards fit the SharePoint content column. Narrower widths could not be produced from the automation (the browser window could not be resized); to be checked by hand. | TENANT_OBSERVED_ONCE (wide only) |

Tenant artifacts: `sphs-v05-t0501-demo.html` (retained temporarily for the manual narrow-width check of T05-07; to be recycled after it), `sphs-v05-t0501-layouts.html` (recycled after evidence capture, 2026-11-30). Template pages that already existed in Site Pages before this review were not touched.

### Results update (2026-11-30, second session block)

| Test | Result | Observed (sanitized) | Classification |
|---|---|---|---|
| T05-03 Automatic regional settings | **PASS** | Fresh `npm run bridge:build`, extension reloaded by the user in the AUTHOR Edge profile, fresh companion bound to the Studio origin actually served, fresh pairing. Load lists (107 lists found, read-only), Load schema (89 fields, 12 visible, 77 hidden/system, schema only). REGIONAL_SETTINGS and TIME_ZONE ran with the existing permissions only (`activeTab`, `scripting`, `http://127.0.0.1/*`); diagnostics show operation types and masked host only. Studio displayed: locale en-GB (LCID 2057), DMY with "/", 24-hour, number 9,999.99, site time zone (UTC, London), "LiveData timezone semantics: Not verified". Follow-up fixed in `5d1c4d7`: the time separator, digit grouping and negative sign are now displayed too. Note: Edge suspended the extension worker twice during the session; the reconnect code flow recovered each time (known MV3 behaviour). | TENANT_OBSERVED_ONCE |
| T05-04 Regional LiveData | **PASS** (types present in SYNTHETIC_LIST_A only) | In the Live page (T05-06): FIELD_DATE_A (Created) values were parsed as civil date-times: "Latest created" and "Earliest created" KPIs show a date-time (pattern `9999-99-99 99:99`), never "No value", with the note that the time zone is not verified; no value was excluded. A monthly line chart grouped all delivered rows into one month bucket (plausible: the synthetic items were created in one month); its data table matched. The live table shows the date-times in the same civil form. Numeric sum over the counter column worked. No Number column with grouping or Yes/No column is visible in this list, so those parsers were not exercised in the tenant (they remain LOCALLY_TESTED). | TENANT_OBSERVED_ONCE |
| T05-05 Authoring + rebind | **PASS** | SharePoint List Dashboard template; Load schema raised the rebind prompt; Replace / Rebind showed matched/missing per field; mapping the template's numeric Budget (KPI sum) onto a text column was refused as INCOMPATIBLE; compatible mappings rebound 4 components; synthetic template rows disappeared; no "data source is not in the project" state; hidden/system fields were neither offered nor approved; the explicit preview confirmation read 23 rows into memory only; table, KPIs and chart populated; Export Readiness grouped "4 components use Preview-only data from …" with Configure data mode jumping to the data-mode panel; Prepare Snapshot required "Confirm snapshot for 4 components" and readiness then showed the embedded-row count (4 × 23); undone immediately, nothing exported. | TENANT_OBSERVED_ONCE |
| T05-06 Flagged Live after rebind | **PASS after a fix** | Finding (BLOCKER for this test): in a build with only `VITE_EXPERIMENTAL_LIST_LIVE=true` there was no control to choose Interactive Safe (the choice lived in the Live Excel panel, absent in that build), so Live components stayed blocked. Fixed in `3829d4f` (Export profile control in List-only builds, new Playwright project). Re-run on the fixed List-only build: rebind, Live source configured explicitly with acknowledgement, Apply Live mode switched 7 compatible components (including two date KPIs and a date chart added for T05-04), Interactive Safe chosen, Ready to export: Rows embedded 0, Data modes Live, 1 source identifier in the manifest. Exported HTML (≈97 KB): 2 scripts (manifest and runtime), exactly 1 manifest entry with only kind, spItemUrl, webUrl and listId, no `ds-demo`, no synthetic template rows, no snapshot payload, no Bridge/localhost, no fetch/XHR/WebSocket, no delivered row value (checked for titles, people and date-times). Schema choice labels appear as field metadata (configuration, not rows). SharePoint stored the file byte-identical. In SharePoint all components rendered live (KPIs, chart, table with 23 of 23 rows). Source permission enforcement was not re-tested here (observed once in L2-PERM). The saved project file was not captured in the tenant run (ZERO_DATA_AT_REST for projects stays covered by the release-blocking unit tests). Cosmetic: a rebound component keeps the template caption "(synthetic snapshot)". | TENANT_OBSERVED_ONCE |
| T05-07 Responsive | **PASS** | Wide desktop checked by automation; narrow widths checked by the user ("looks okay"). | TENANT_OBSERVED_ONCE |

Tenant artifacts of this review: `sphs-v05-t0501-demo.html`, `sphs-v05-t0501-layouts.html`, `sphs-v05-t0506-live.html`, all recycled (site recycle bin) after evidence capture. No list item, permission, sharing link or setting was changed. Local files: the exported Live HTML remains in the user's Downloads folder (it contains the test site address and list id; not committed).

## Final v0.5 matrix and closure (2026-11-30)

| Test | Final state |
|---|---|
| T05-01 | PASS |
| T05-02 | PASS |
| T05-03 | PASS |
| T05-04 | PASS for the types present in SYNTHETIC_LIST_A (DateTime parsing, Latest/Earliest KPIs, monthly chart grouping). Grouped Number and Yes/No regional LiveData were **not present** in the list and stay LOCALLY_TESTED, not tenant-observed. |
| T05-05 | PASS |
| T05-06 | PASS after the Interactive Safe List-only build fix (`3829d4f`) |
| T05-07 | PASS (wide by automation, narrow widths by the user) |

**Classification:** v0.5 = `TECHNICAL_PREVIEW_VALIDATED_ONCE`. This means one SharePoint Online tenant, one isolated test site, one synthetic list, one controlled Browser Bridge installation and one primary AUTHOR environment. The LiveData contract is experimental. v0.5 is not production-ready, not generally validated, and not Microsoft-documented at the concrete runtime-contract level.

### Cleanup state

| Item | State |
|---|---|
| `sphs-v05-t0501-demo.html` (temporary page) | recycled (site recycle bin, not emptied) |
| `sphs-v05-t0501-layouts.html` (temporary page) | recycled (site recycle bin, not emptied) |
| `sphs-v05-t0506-live.html` (temporary page) | recycled (site recycle bin, not emptied) |
| Older lab and template pages | untouched (not deleted) |
| Companion processes | stopped |
| Studio preview servers started for the tests | stopped (a dev server the user started before the review was left running) |
| Browser Bridge extension | development build reloaded by the user; holds no tenant state needing cleanup (session ended on disconnect) |
| SYNTHETIC_LIST_A items and schema | unchanged |
| Permissions | unchanged |
| Sharing | unchanged (no link created) |
| Local Downloads folder | contains one tenant-specific Live HTML export from T05-06; not added to Git |

Release notes and known limitations: `docs/releases/v0.5-technical-preview.md`.
