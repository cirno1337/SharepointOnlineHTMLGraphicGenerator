# v0.8 — SharePoint Data & Dashboard Integration (spec, Phase 0)

Status: **APPROVED (owner, 2026-12-07)**: OD-1 A, OD-2 A, OD-3 A (§7). Phase 1 implemented (D-052, `LOCALLY_TESTED`); V08-T04 waits for the owner to reload the extension.
Branch: `feature/v08-sharepoint-data-integration` cut from `feature/data-foundation` @ `797cd93`.
ADRs: D-052 (reconnect ergonomics inside the approved manifest, accepted with Phase 1); D-053 (evidence-gated value forms for additional List column types, accepted with Phase 2); proposed: D-054 (Dashboard Generation Wizard), D-055 (data KPI visual extras).

## 0. Baseline (Step 0 result, 2026-12-07)

| Check | Result |
| --- | --- |
| `feature/data-foundation` | `797cd93` = `origin/feature/data-foundation` = `feature/v07-authoring-site-context` (v0.7 merged, D-051 included). `main` untouched (`7f4a566`). |
| Working tree | Clean. |
| New branch | `feature/v08-sharepoint-data-integration` at `797cd93`, not pushed, no commits. |
| Gates | Not re-run in Step 0. Last recorded at `797cd93`: unit 867, bridge 85, e2e 93. |

## 1. Invariants (unchanged, re-asserted)

- Exports: Static Safe `scriptCount === 0`; no `<meta>` CSP (D-051); no connector/Bridge/companion code or data (`tests/data-boundary.test.ts`).
- `ZERO_DATA_AT_REST` (D-033, release-blocking): live components never persist or export rows; preview rows stay memory-only; a snapshot needs the informed confirmation.
- Frozen v0.1–v0.5 fixtures and `classic` exports byte-identical. Every schema addition is optional; absent = today's output. `DATA_CSS` stays byte-identical when no new option is used.
- Bridge: GET only, same-origin, `src/core/bridge/allowlist.ts` unchanged (7 ops), extension manifest unchanged (`tests/bridge-manifest.test.ts`), unless OD-2 says otherwise.
- List LiveData stays EXPERIMENTAL behind `VITE_EXPERIMENTAL_LIST_LIVE`; coercion reads only observed forms (D-036); site time zone is metadata, never a conversion. `npm run runtime:list` after any change to the bundled runtime.
- Never create or modify a SharePoint list on `Testing_Aleksander` without the owner's explicit approval in this thread.

## 2. What exists today (inspection summary)

| Area | Current state | Gap for v0.8 |
| --- | --- | --- |
| Reconnect (`DataSourcesPanel.tsx` ~L354, L1002) | After Connect + Load lists, one button per saved source ("Reconnect "X""), matched by `listServerRelativeUrl` **or** title (first match wins). Preview needs a separate read per source. | One button per source; title fallback is silently ambiguous; preview read is a second step per source; no reconnect hint at project open. |
| Edge pause (`edgeConnectionState`, UX1) | PAUSED → "Create reconnect code" → copy → paste in popup → Connect current tab. The operation that hit the pause fails and must be clicked again. | The failed operation is not resumed; 4–5 clicks per pause. Auto-resume impossible without `storage` + `externally_connectable` (lifecycle doc, design B). |
| Status (`dashboard.ts sourceStatus`, `SourceStatusPanel.tsx`) | connected / not-connected, preview loaded/expired/none, live, regional, component counts, problems. | No `paused` / `needs-relink` state, no next-step action. |
| Type mapping (`sharepoint/native.ts`) | All target types mapped (`date` via DisplayFormat, `currency`, `multi-choice`, `multi-person`, `multi-lookup`, `url`/`image`, `location`, `taxonomy`). REST preview `normalizeValue` handles them; `taxonomy` is never `$select`ed, so its preview is always empty; `image` accepts only absolute `https://` values. | REST shapes of these types never observed in the tenant. |
| List LiveData coercion (`livedata/list/regional.ts`) | Observed: `DD/MM/YYYY HH:mm`, grouped numbers, `Yes`, single `id;#display`. `UNVERIFIED_LIVE_TYPES` = multi-choice, multi-person, multi-lookup, url, image, location, taxonomy, attachments, json, unknown → text + `unverified-type`. `date` and `currency` go through the date/number paths although their LiveData forms were never observed. | Date-only and Currency forms unobserved; volume observed only at 23 rows. |
| Volume | Bridge preview: `$top` ≤ 26, 25 kept, `partial` flag; no paging (by design). LiveData: host delivered **all** 23 rows; Studio limits 5,000 rows / 5 MB, warnings at 500/2,000. | Unknown whether the host pages or caps above 100 / 5,000 items. |
| Dashboard (`dashboard.ts`) | `chartRecommendations` + one-click `listDashboardTemplate` (heading, Rows KPI, total KPI, ≤2 charts, table, flat, no section layout). `suggest.ts` rules exist but drive single components only. | No multi-step wizard, no toggles, no layout, no theme-aware composition (TP-002). |
| `dataKpi` (`renderData.ts`) | Label, value, description. Static `kpi` has icon, badge, trend, progress (`renderRichKpi`, v0.6). | No icon, badge, target/progress. `dataCards` accent colours are hard-coded hex (not theme tokens). |

## 3. Phase 1 — Project & source reconnect ergonomics (D-052)

Goal: save → reopen → reconnect → refresh in **one** guided flow; a pause costs one paste, not a repeated operation. Manifest and allow-list unchanged.

### Module map

**Core (pure, tested)**
- `src/core/data/reconnect.ts` (new)
  - `matchSavedSources(sources: DataSource[], lists: ListSummary[]): SourceMatch[]` — per source: `matched` (by `listServerRelativeUrl`, case-insensitive), else `matched` by full `live.listId` GUID when configured, else `matched-by-title` only when exactly one list has that title, else `ambiguous` (n candidates, no auto choice) or `missing`. Never by masked id.
  - `reconnectSummary(matches)` → counts and plain-language lines for the UI.
- `src/core/data/dashboard.ts` — `SourceStatus.connection` gains `'paused' | 'needs-relink'`; new `nextStep: 'connect' | 'reconnect-code' | 'relink' | 'read-preview' | 'confirm-snapshot' | 'none'` (TP-004). Counts only, never values.

**Editor**
- `DataSourcesPanel.tsx`
  - After Load lists: one **"Reconnect saved sources (n)"** button that relinks all `matched` sources at once; `matched-by-title` / `ambiguous` / `missing` listed with a per-source choice (list picker reuses the existing rebind flow, `rebind.ts`).
  - Optional **"Also read previews"** checkbox next to it: reads ≤25 rows per relinked source with the same sample consent text as today, shown once for the listed sources (no new consent wording; rows stay memory-only).
  - **Resume after pause:** the operation that failed with `extension-paused` is kept in memory (`pendingOp`: op kind + source id, never rows) and re-run automatically when the edge state returns to CONNECTED; the user sees "Resumed: Load schema for X". Cleared on Disconnect or after 10 min.
  - Reconnect code: generated automatically when PAUSED is detected (no "Create reconnect code" click) and copied with one button; text reduced to the two remaining steps.
- `App.tsx` — on project open with saved sources: one dismissible banner "N data sources need reconnecting to show previews" → jumps to the Data tab. Replaces repeated per-component "Reconnect data source to preview" prompts in the needs-attention list with one grouped line per source (existing map at ~L107).
- `SourceStatusPanel.tsx` — shows `paused` / `needs-relink` and a button for `nextStep`.
- Snapshot refresh: "Refresh snapshot" on a snapshot component re-reads the preview and re-opens the informed confirmation with before/after row counts (no silent overwrite).

**Unchanged:** `src/core/bridge/*`, `companion/*`, `browser-bridge-extension/*` (source and manifest). Popup copy unchanged so the dev build need not be re-audited.

### Real-Edge end-to-end pass (V08-T04)
Rebuilt `bridge:build`; the owner reloads the unpacked extension (owner action; Claude never installs it). In order: pair → `LISTS` → `LIST_METADATA` + `LIST_FIELDS` (schema) → `REGIONAL_SETTINGS` + `TIME_ZONE` (profile shown) → `LIST_ITEMS_PREVIEW` (≤25) → `SITE_PAGES` (link picker) → idle ≥ 40 s → PAUSED → paste code → pending op resumes → save project → reload Studio → reopen → "Reconnect saved sources" → previews back. Record timings and click counts; no tenant write.

## 4. Phase 2 — Unverified SharePoint column types (TP-022 / L2-TYPES, D-053)

Rule: a type leaves `UNVERIFIED_LIVE_TYPES` (or gets a REST preview fix) **only** after its form is observed in the tenant; each form is recorded as a masked pattern (digits → 9, letters → A) with counts, never values or column names. Unobserved types stay text + warning.

### 4.1 What we can probe read-only (no list change)

| Step | Method | Output |
| --- | --- | --- |
| P2-R1 Inventory | AUTHOR profile, existing Bridge ops `LISTS` + `LIST_FIELDS` on every visible list of the test site | Per list alias (`SYNTHETIC_LIST_A`, `..._B` …): counts by `TypeAsString` + `DisplayFormat` for DateTime + `AllowMultipleValues`. Tells us whether any existing list already carries Currency, MultiChoice, LookupMulti, URL/Image, Location, Taxonomy or date-only **with values**. |
| P2-R2 REST shapes | `LIST_ITEMS_PREVIEW` (≤25 rows) on lists found in R1; patterns classified in the tab script, values discarded | Discovery-side shape per type (e.g. `{results:[…]}` vs array, `{Url,Description}`, JSON string for Image/Location, `{Label,TermGuid,WssId}`). `UserMulti` on `SYNTHETIC_LIST_A` is empty in all 23 rows (known). |
| P2-R3 LiveData shapes | Needs the existing L2 probe page approach (a lab `.html` in Site Pages, counts only) | Same pattern table for LiveData strings. A page upload is a Site Pages write: covered by OD-1. |

Expected from today's evidence: `SYNTHETIC_LIST_A` covers only Text, Choice, DateTime (date+time), User, UserMulti (empty), Counter, hidden Number/Integer/Boolean, system Lookups. So R1/R2 are cheap and may find nothing new; the rest needs P2-W.

### 4.2 What needs one approved synthetic list (P2-W, OD-1)

List alias `SYNTHETIC_LIST_V08` (generic list, Testing_Aleksander only), created from the AUTHOR browser session via REST (never through the Bridge, which stays GET-only), synthetic values only:

| Column (alias) | Type / settings | Purpose |
| --- | --- | --- |
| C_DATEONLY | DateTime, DisplayFormat DateOnly | Date-only form |
| C_CURRENCY | Currency, site locale, 2 decimals | Symbol, separators |
| C_NUMBER / C_PERCENT | Number 2 decimals / Number ShowAsPercentage | Visible grouped number, percentage form |
| C_BOOL | Yes/No visible | confirm `Yes`/`No` |
| C_MULTICHOICE | Choice, multiple, 5 choices | separator form |
| C_USERMULTI | Person, multiple, only AUTHOR + TEST_VIEWER | separator, display names vs e-mail (counts `@` only) |
| C_LOOKUP / C_LOOKUPMULTI | Lookup (single / multiple) to `SYNTHETIC_LIST_V08_REF` (small helper list, 5 rows) | `id;#display` multi form |
| C_URL / C_PICTURE | Hyperlink / Picture (URL Format=Image) | `url, description` form |
| C_IMAGE | Image (Thumbnail) — 1 small synthetic PNG | JSON string form (writes to Site Assets) |
| C_LOCATION | Location | JSON string or address text |
| C_NOTE | Multiple lines, plain | visible Note |
| (Taxonomy) | **Only if an existing term set is usable without a term-store write**; otherwise `NOT_TESTED_TERM_STORE_WRITE` | Managed metadata |

Items: **150** synthetic rows (crosses the Bridge 25 cap and the REST default page of 100), ~20 % empty cells per column, a few non-ASCII and comma/semicolon-containing texts (separator ambiguity).

Probes on this list: P2-R2 (REST shapes), P2-R3 (LiveData shapes, new lab page `sphs-lab-v08-types.html`), and volume **V08-T09**: rows delivered by LiveData vs `ItemCount` (150), Bridge `partial: true` at 25.

Optional (OD-1 option C): volume list with **5,100** rows to observe LiveData above the 5,000 list view threshold and Studio's 5,000 row limit.

Cleanup after the run: recycle the lab page and the Site Assets image folder; keep or recycle the lists as the owner chooses in OD-1 (recommended: keep `SYNTHETIC_LIST_V08` for regression, hidden from navigation).

### 4.3 Code after observation (per type, only for observed forms)

- `src/core/livedata/list/regional.ts` — one parser per observed form, each with its pattern recorded in D-053; the type leaves `UNVERIFIED_LIVE_TYPES` only with its parser. Multi values → `string[]` only when the separator form is unambiguous (e.g. `;#` pairs); otherwise stays text. Date-only → civil `YYYY-MM-DD` (no time, no zone). Currency → number only if the symbol position/form is constant per column and the profile number check passes; the symbol is never converted.
- `src/core/livedata/list/project.ts` — warnings per type unchanged in shape (counts only).
- `src/core/sharepoint/native.ts` + `src/core/bridge/allowlist.ts restPlan.items` — `taxonomy` added to `$select` (still matches the existing `LIST_ITEMS_PREVIEW` regex: no new op, no new shape); `image` accepts the observed JSON form, emitting only an `https://` or server-relative URL as text.
- `npm run runtime:list`; `tests/livedata-list-*.test.ts` fixtures use the masked patterns, never tenant values.
- Docs: `docs/testing/sharepoint-list-live-provider-test.md` (L2-TYPES v0.8 section), `docs/research/sharepoint-list-livedata-observed.md`, `BACKLOG_STATUS_V05.md` TP-022.

## 5. Phase 3 — Dashboard Generation Wizard (TP-002, D-054) & data visual parity (D-055)

### 5.1 Wizard

**Core**
- `src/core/data/dashboardPlan.ts` (new, pure, deterministic, schema + column selection only, never rows)
  - `planDashboard(source, selected?) → DashboardPlan { items: PlanItem[] }`, `PlanItem = { id, kind: 'kpi'|'chart'|'table'|'cards', title, why, enabled, component }`.
  - Rules (reusing `chartRecommendations` and `suggest`): Rows KPI; total/average KPI per first number/currency column (≤ 4 KPIs); Yes/No completion KPI (share of Yes) if a boolean is selected; ≤ 2 charts from `chartRecommendations`; one table of selected columns; cards only when a title-like text **and** a choice/status column exist (`enabled: false` by default otherwise). Approved (`include === true`, non-system, non-hidden) fields only.
  - `DASHBOARD_LAYOUTS = ['stacked', 'kpi-row-2-1', 'kpi-row-grid']`.
  - `buildDashboard(plan, layout, opts: { hasH1 }) → Component[]` — heading + Sections using existing layouts (`columns-3`/`grid` for the KPI row, `columns-2-1` for chart + table/cards, `stack` fallback); active theme is inherited (no per-component colour). Every data component has `binding.mode = 'design-preview'`.
- `listDashboardTemplate` stays byte-for-byte the same (existing tests); the wizard does not replace it.

**Editor**
- `src/editor/DashboardWizard.tsx` (new), opened from the Data tab and the Start experience ("Create dashboard from data"):
  1. pick source (connected, schema-file or Excel-imported);
  2. review items: checkbox + "why" text per item, column picker for each KPI/chart;
  3. pick layout (three cards with a small schematic), live preview in a `sandbox=""` iframe through `renderPage` with the memory-only preview context;
  4. "Insert dashboard" → one new reducer action `insert-many` (`src/editor/state.ts`, single undo step; today `insert` adds one component per step) at the end of the page or after the selected section.
- No automatic use of all columns; nothing inserted until the last click.

### 5.2 `dataKpi` and `dataCards` parity (D-055)

- `src/core/data/binding.ts` `DataKpiSchema` (additive, optional): `icon` (catalog name, same `icon()` schema as `kpi`), `badge` (text ≤ 40), `target` (`{ value: finite number > 0, label?: text ≤ 40 }`). Trend is **not** added: it needs a comparison period the data does not define.
- `src/core/data/viewModel.ts kpiViewModel` → `progress?: number` = value / target × 100 (clamped 0–100, only for numeric results), text "N% of target" (never colour-only).
- `src/core/export/renderData.ts` — when any extra is set, render with the existing `sphs-kpi--rich` structure (`__top`, `__icon`, `__badge`, `__progress`) from `renderVisual.ts`; the rich-KPI CSS flag (`renderVisual.ts` ~L155) also turns on for a `dataKpi` with extras. No extra = today's markup.
- Live mode: icon and badge are rendered statically in the placeholder head (configuration, not data); progress is computed by the list runtime (`runtime/entry.ts` ~L259) with `textContent` and the existing `sphs-p-N` classes → `npm run runtime:list`.
- `dataCards`: accent classes `.sphs-accent-0..6` get theme-token variants emitted **only** for non-`classic` themes (classic `DATA_CSS` unchanged); contrast checked with axe under every v0.6 theme; status pill reuses `sphs-kpi__badge` styling tokens.
- Inspector: `src/editor/DataComponentEditor.tsx` gains icon picker (existing catalog picker), badge, target fields.

## 6. Test matrix

L = local (unit/e2e, gates in CLAUDE.md §7), T = tenant (Testing_Aleksander, AUTHOR profile unless stated). Status starts `NOT_RUN`.

| ID | Phase | Kind | What | Pass criterion |
| --- | --- | --- | --- | --- |
| V08-T01 | 1 | L | `matchSavedSources` unit tests: path, GUID, unique title, ambiguous, missing, renamed list | No auto match on ambiguous title; deterministic |
| V08-T02 | 1 | L | e2e (mock bridge): save → reload → reopen banner → Reconnect saved sources (n) → Also read previews | ≤ 3 clicks from open to previews; rows never in project JSON (`zero-data-at-rest` extended) |
| V08-T03 | 1 | L | e2e: forced `extension-paused` → auto code → reconnect → pending op resumes | Op runs once, no duplicate read; pendingOp cleared |
| V08-T04 | 1 | T | Real Edge pass (§3), all 7 ops incl. `SITE_PAGES`, pause ≥ 40 s | All ops succeed; manifest + allow-list byte-identical; no tenant write |
| V08-T05 | 1 | L | `bridge:test`, `tests/bridge-manifest.test.ts`, allow-list test unchanged | Green with zero diff in those files |
| V08-T06 | 2 | T | P2-R1 read-only inventory | Type-count table recorded (aliases only) |
| V08-T07 | 2 | T | P2-R2 REST shapes (existing lists, then `SYNTHETIC_LIST_V08` if approved) | Pattern table per type |
| V08-T08 | 2 | T | P2-R3 LiveData shapes via lab page (approval) | Pattern table per type; page recycled |
| V08-T09 | 2 | T | Volume: 150 rows (and 5,100 if OD-1 C) LiveData delivered vs ItemCount; Bridge 25 + `partial` | Counts recorded; no Studio refusal below its limits |
| V08-T10 | 2 | L | Coercion tests for observed forms only; unobserved stay text + warning; `runtime:list` drift; zero-data-at-rest | Green |
| V08-T11 | 2 | T | Studio live page on `SYNTHETIC_LIST_V08`: KPIs/table/cards/chart with new types | Observed types render without `unverified-type`; others still warn |
| V08-T12 | 3 | L | `planDashboard`/`buildDashboard` unit: determinism, approved fields only, all design-preview, caps | Green |
| V08-T13 | 3 | L | Wizard e2e: keyboard-only flow, single undo, axe 0, overflow 0 at 320/768/1024/1440 under every theme | Green |
| V08-T14 | 3 | L | `dataKpi` extras snapshot export: Static Safe counts 0; frozen goldens + classic byte-identical | Green |
| V08-T15 | 3 | L | Live `dataKpi` extras in `listlive` e2e (runtime progress, textContent only) | Green |
| V08-T16 | 3 | T | Upload a wizard dashboard (snapshot and live variants) to Site Pages; view **and** Edit mode (V06-T04 quirk) | Renders; no console CSP errors; recycled after |
| V08-T17 | all | T | Cleanup record: lab pages, Site Assets folders, lists per OD-1 | Listed in the test doc |

## 7. Open decisions (owner)

- **OD-1 — Phase 2 tenant writes on Testing_Aleksander.** (A, recommended) Approve `SYNTHETIC_LIST_V08` + helper `..._REF` with the columns in §4.2, 150 synthetic rows, one lab probe page and one test image; keep both lists afterwards for regression; Taxonomy only if no term-store write is needed. (B) Read-only only (P2-R1/R2 on existing lists); everything not found stays string-only in v0.8. (C) = A plus a 5,100-row volume list (slower to create; tests the 5,000 threshold).
- **OD-2 — Bridge auto-resume.** (A, recommended) Keep the manifest unchanged in v0.8; Phase 1 cuts a pause to "paste one auto-generated code" and resumes the failed operation. (B) Open a dedicated manifest audit (`storage` session + `externally_connectable` for the Studio localhost origin) as a separate v0.9 track with its own threat-model update and tenant re-test.
- **OD-3 — `dataKpi` target/progress in Live mode.** (A, recommended) Icon, badge and target/progress in snapshot **and** live (list runtime change, `runtime:list`, re-test in V08-T16). (B) Extras in snapshot/static exports only; live KPI shows icon and badge but no progress (no runtime change).

## 8. Phase order and stop points

Phase 1 → gates + commit → STOP for owner review → Phase 2 R-steps (read-only) → (OD-1 approval) W-steps → code for observed forms → STOP → Phase 3 → STOP. Nothing pushed or merged without the owner's OK; never merge to `main`.

## 9. Owner decisions (2026-12-07)
- **OD-1 A.** Create `SYNTHETIC_LIST_V08` and the helper lookup list `SYNTHETIC_LIST_V08_REF` (150 synthetic rows, one lab probe page, one synthetic test image) from the AUTHOR browser session, never through the Bridge. Keep both lists hidden from navigation afterwards for regression. Test Taxonomy only if it needs zero term-store writes.
- **OD-2 A.** Bridge manifest and `allowlist.ts` unchanged in v0.8; automatic reconnect code plus `pendingOp` resume.
- **OD-3 A.** `dataKpi` icon, badge and target/progress in Snapshot and Live (list runtime change, `npm run runtime:list`, drift and e2e tests). No trend without a comparison period.

## 10. Phase 1 result (2026-12-07, `LOCALLY_TESTED`)
Implemented as D-052. Deviation from §3: the "Also read previews" checkbox became a confirmation dialog ("Read all previews") that appears after "Reconnect saved sources (n)", so the consent text is always shown before a read. V08-T01 (unit `tests/reconnect.test.ts`), V08-T02 (`e2e/components.spec.ts`), V08-T03 (`e2e/bridge.spec.ts`, M4.1 test) and V08-T05 (bridge tests, manifest and allow-list unchanged) pass locally. V08-T04 (real Edge) **PASS** once (`TENANT_OBSERVED_ONCE`, `docs/testing/v0.8-tenant-validation.md`).

## 11. Phase 2 result (2026-12-07, `LOCALLY_TESTED`; tenant forms `TENANT_OBSERVED_ONCE`)
Implemented as D-053; evidence and masked patterns in `docs/testing/v0.8-tenant-validation.md` (V08-T06..T11). Deviations from §4: (1) multi values are split only when unambiguous, as §4 requires; the observed separator `"; "` is ambiguous for people and lookups, so several of those stay text with `ambiguous-multi`, and multi-choice cells are split against the column choices; (2) Image (thumbnail) and Location are not delivered by LiveData (empty strings), so they stay unverified; (3) Taxonomy `NOT_TESTED`: list-column creation bound to an existing term set failed (HTTP 500) and no term-store write is allowed; (4) the 5,100-row volume list (OD-1 C) was not created. The lists stay off the Quick Launch but visible in Site Contents.

## 12. Phase 3 result (2026-12-07, `LOCALLY_TESTED`; tenant `TENANT_OBSERVED_ONCE`)
Implemented as D-054 and D-055. V08-T12 and V08-T14 (`tests/dashboard-plan.test.ts`), V08-T13 (`e2e/data.spec.ts`: keyboard flow, one undo, axe 0 in the wizard; wizard dashboards with KPI extras under all six themes at 320/768/1024/1440: axe 0, no overflow) and V08-T15 (`tests/livedata-list-runtime.test.ts`, `e2e/listlive.spec.ts`) pass locally. V08-T16 PASS once and V08-T17 recorded in `docs/testing/v0.8-tenant-validation.md`. Deviations from §5: (1) the Yes/No KPI is a count of Yes rows, not a share (a share needs a ratio calculation `dataKpi` does not have; a target shows it as progress); (2) cards in the narrow side column of `kpi-row-2-1` get one column and at most 6 cards; (3) the data-card status pill takes the theme's muted colour rather than the `sphs-kpi__badge` styles; (4) the wizard's source list offers every source with approved columns (list or Excel), connected or not; the preview shows the usual "reconnect to preview" state when no sample is loaded.

## 13. v0.8 closure (2026-12-08): `TENANT_VALIDATED_ONCE`
One tenant, one synthetic test site, locale 2057; not production-ready. Taxonomy `NOT_TESTED`; Thumbnail and Location are not delivered by LiveData and stay text. Pre-v0.8 lab pages on the test site were left untouched.

| ID | Kind | Status |
|---|---|---|
| V08-T01 | L | PASS (`LOCALLY_TESTED`) |
| V08-T02 | L | PASS (`LOCALLY_TESTED`) |
| V08-T03 | L | PASS (`LOCALLY_TESTED`) |
| V08-T04 | T | PASS once (`TENANT_OBSERVED_ONCE`) |
| V08-T05 | L | PASS (manifest and allow-list unchanged) |
| V08-T06 | T | DONE (read-only inventory) |
| V08-T07 | T | DONE (REST shapes) |
| V08-T08 | T | DONE (LiveData shapes; Taxonomy `NOT_TESTED`) |
| V08-T09 | T | DONE (150/150 rows, 106 columns) |
| V08-T10 | L | PASS (`LOCALLY_TESTED`) |
| V08-T11 | T | PASS once (`TENANT_OBSERVED_ONCE`) |
| V08-T12 | L | PASS (`LOCALLY_TESTED`) |
| V08-T13 | L | PASS (`LOCALLY_TESTED`) |
| V08-T14 | L | PASS (`LOCALLY_TESTED`) |
| V08-T15 | L | PASS (`LOCALLY_TESTED`) |
| V08-T16 | T | PASS once (`TENANT_OBSERVED_ONCE`) |
| V08-T17 | T | DONE (cleanup recorded; synthetic lists kept; pre-v0.8 lab pages untouched) |
