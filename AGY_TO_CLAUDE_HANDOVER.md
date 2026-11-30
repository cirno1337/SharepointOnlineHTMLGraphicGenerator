# AGY to Claude Code Formal Handover — `agent/technical-preview-v0.5`

**Classification:** `TECHNICAL_PREVIEW_CANDIDATE` (local engineering complete; controlled tenant validation pending)  
**Policy reminders:** Zero real SharePoint tenant access was performed. Do NOT merge directly to `main`; review and integrate into `feature/data-foundation` only after completing local review and controlled test-tenant checks (`T05-01`–`T05-07`).

---

## 1. Frozen Branch State

- **Current branch:** `agent/technical-preview-v0.5`
- **Last code commit SHA:** `7ee67509bd31dc3b0fafb5989b8c8c6e2ec85635` (followed only by the documentation-only `docs(handover)` commit at `HEAD`)
- **Remote branch:** `origin/agent/technical-preview-v0.5` (pushed and matching local `HEAD`)
- **Working tree:** Clean (`git status --short` empty)

---

## 2. Baseline & Divergence Check

- **Base branch:** `origin/feature/data-foundation` (`de19a1886fa04b907afe58e8e745b9de34da04ef`)
- **Merge base:** `git merge-base origin/feature/data-foundation HEAD` -> `de19a1886fa04b907afe58e8e745b9de34da04ef`
- **Changes on `origin/feature/data-foundation` NOT in `agent/technical-preview-v0.5`:** None (`git log de19a188..origin/feature/data-foundation` is empty as of handover).
- **Code delta (`de19a188..7ee6750`):** `44 files changed, 4898 insertions(+), 161 deletions(-)` across 14 code/test/release commits (+1 final handover docs commit).

---

## 3. Authoritative Commit Inventory (Chronological)

| Order | SHA | Title | IDs | Major Files | Behavioral Change | Schema / Migration Impact | Tenant Val Required |
|---|---|---|---|---|---|---|---|
| 1 | `f780f09` | `feat(export): add authoritative Export Readiness panel (TP-005)` | `TP-005` | `src/core/exportReadiness.ts`, `src/editor/ExportReadinessPanel.tsx`, `src/editor/App.tsx`, `tests/export-readiness.test.ts` | Single authoritative readiness, HTML size, links, CSP, a11y, and data-at-rest summary | None (`Ready`/read-only derived model) | **YES** (`T05-02`) |
| 2 | `9357535` | `feat(layout): add responsive Section layout system and Timeline component (TP-007)` | `TP-007`, `TP-010` | `src/core/project.ts`, `src/core/export/render.ts`, `src/editor/Inspector.tsx`, `src/editor/Outline.tsx`, `src/editor/Preview.tsx`, `src/editor/state.ts`, `tests/layout.test.ts` | 1-level `Section` container (`stack`, `container`, `columns-2/3`, `grid`, spacing/style) + `Timeline` component + Preview width switcher | Additive in `ProjectSchema` (`schemaVersion: 1`); legacy projects load unchanged | **YES** (`T05-01`, `T05-07`) |
| 3 | `beef53e` | `feat(start,templates): add Start Experience, Technical Preview Demo, and 5 polished templates (TP-001, TP-011, TP-012)` | `TP-001`, `TP-011`, `TP-012` | `src/core/templates/catalog.ts`, `src/editor/StartExperience.tsx`, `src/editor/App.tsx`, `tests/templates.test.ts` | Start experience + 7 templates including `Technical Preview Demo` showcase (synthetic `ds-demo-delivery` source) | None (uses v1 `ProjectSchema`) | **YES** (`T05-01`) |
| 4 | `db7ee3d` | `feat(chart,table): complete Chart Inspector options and Interactive Table scale tests (TP-003, TP-006)` | `TP-003`, `TP-006` | `src/core/data/binding.ts`, `src/core/data/chart.ts`, `src/core/export/renderChart.ts`, `src/editor/DataComponentEditor.tsx`, `runtime.generated.ts`, `tests/chart.test.ts`, `tests/interactive-table-perf.test.ts` | Chart ordering, max categories (`2..12`), 4 palettes, description; regenerated List runtime; 2k-row Interactive Table benchmarks | Additive optional `DataChartSchema.chart` props; existing charts load cleanly | NO |
| 5 | `7b9c4a6` | `feat(lifecycle): add bounded undo/redo, file input reset, and lifecycle regression tests (TP-013)` | `TP-013` | `src/editor/state.ts`, `src/editor/App.tsx`, `tests/project-lifecycle.test.ts`, `e2e/studio.spec.ts` | 30-step in-memory undo/redo cleared on project load; repeated same-file reopen fix | None (in-memory only) | NO |
| 6 | `8c9f4b4` | `perf(build): split vendor/livedata chunks, lazy-load LiveDataPanel, and use import.meta.dirname (TP-016, TP-017)` | `TP-016`, `TP-017` | `vite.config.ts`, `browser-bridge-extension/vite.config.ts`, `src/editor/App.tsx` | Lazy-load `LiveDataPanel`; manual Vite chunk groups (`react-vendor`, `zod-vendor`, `livedata-core`); ESM `import.meta.dirname` | None | NO |
| 7 | `427836e` | `audit(perf,a11y,sec): optimize formatCount, harden section/timeline escaping, add perf/sec/axe tests (TP-018, TP-019, TP-020)` | `TP-018`, `TP-019`, `TP-020` | `src/core/data/viewModel.ts`, `src/core/export/render.ts`, `runtime.generated.ts`, `tests/performance-audit.test.ts`, `tests/security-audit.test.ts`, `e2e/studio.spec.ts` | Optimize `formatCount` path; allow-list / escape Section/Timeline output; add Playwright full-Studio axe + perf + security tests | None | NO |
| 8 | `7048820` | `docs(release): add v0.5 Technical Preview release checklist (TP-023)` | `TP-023` | `docs/testing/v0.5-technical-preview-checklist.md` | Initial Technical Preview candidate checklist | None | NO |
| 9 | `e905566` | `fix(dev): scope Vite dependency discovery to Studio entry` | Dev regression | `vite.config.ts`, `tests/dev-config.test.ts` | Add `optimizeDeps: { entries: ['index.html'] }` so root `npm run dev` ignores extension `popup.html` | None | NO |
| 10 | `698e874` | `feat(ux): place Inspector directly below Page Outline (UX-P0-01)` | `UX-P0-01` | `src/editor/App.tsx`, `src/editor/Outline.tsx`, `src/editor/Inspector.tsx`, `e2e/studio.spec.ts` | Move Inspector into left column immediately below Outline; auto-select on Add; component-identifying heading | None | **YES** (`T05-05`) |
| 11 | `a63a0cf` | `feat(ux): complete Section container authoring, hierarchy, and editor empty cue (UX-P0-02)` | `UX-P0-02` | `src/editor/state.ts`, `src/editor/Outline.tsx`, `src/editor/Inspector.tsx`, `src/editor/App.tsx`, `src/core/export/render.ts`, `tests/section-authoring.test.ts`, `e2e/studio.spec.ts` | Section "Add component to section", Move In/Out/Up/Down, Unwrap, delete confirmation, deep-copy dup, editor-only empty cue (excluded from export) | None beyond v1 1-level Section schema | **YES** (`T05-05`) |
| 12 | `5a61d01` | `fix(data): add explicit source replacement and field rebind workflow (BUG-P0-03)` | `BUG-P0-03` | `src/core/data/rebind.ts`, `src/editor/DataSourcesPanel.tsx`, `src/editor/state.ts`, `tests/rebind.test.ts`, `e2e/components.spec.ts` | Explicit post-connect rebind prompt & field compatibility planner (no hidden auto-approval, no silent incompatible remap, no row carryover) | None (produces valid v1 `ProjectSchema`) | **YES** (`T05-05`, `T05-06`) |
| 13 | `c027f81` | `feat(ux): group repeated export blockers and add source-level data mode actions` | Export/Mode UX | `src/core/exportReadiness.ts`, `src/core/data/rebind.ts`, `src/editor/ExportReadinessPanel.tsx`, `src/editor/DataSourcesPanel.tsx`, `src/editor/App.tsx`, `tests/grouped-readiness.test.ts`, `e2e/listlive.spec.ts` | Group identical blockers per source with `[ Configure data mode ]` jump + consent-gated batch Snapshot + flagged batch Live | None | **YES** (`T05-05`, `T05-06`) |
| 14 | `7ee6750` | `chore(ux): preserve per-component messages in grouped readiness details and update E2E assertion` | Export/Mode UX | `src/editor/ExportReadinessPanel.tsx`, `e2e/components.spec.ts` | Render full per-component issue messages inside grouped `<details>` + align E2E assertion with grouped blocker | None | NO |
| 15 | *(this handover commit)* | `docs(handover): prepare Claude Code v0.5 review and tenant validation` | Handover | `AGY_TO_CLAUDE_HANDOVER.md`, `BACKLOG_STATUS_V05.md`, `docs/testing/v05-technical-preview-tenant-validation.md` | Handover package & controlled tenant validation matrix | None | NO |

---

## 4. Feature Delta & Validation Classification

- **AUTHORING UX:**
  - Start Experience (`StartExperience.tsx`): `LOCAL_ONLY` (axe + 320 px verified).
  - Left-column `Outline` -> `Inspector` arrangement (`UX-P0-01`): `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` interactive flow check in `T05-05`.
  - Section container authoring, child hierarchy, Move In/Out/Up/Down, Duplicate deep copy, Delete/Unwrap policy, editor-only Empty section cue (`UX-P0-02`): `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` (`T05-05`).
  - Bounded Undo/Redo (30 steps) & Responsive Preview (`Fit`/`320`/`768`/`1024`): `LOCAL_ONLY`.
- **DATA UX:**
  - Source replacement / rebinding (`BUG-P0-03`), template source remapping prompt, strict hidden/system & type-compatibility guardrails: `LOCAL_ONLY` (mocked) + `TENANT_TEST_REQUIRED` against a real test list (`T05-05`, `T05-06`).
  - Grouped Preview/Export blockers + `[ Configure data mode ]` jump + source-level Snapshot/Live batch actions + Data Source status cards: `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` (`T05-05`, `T05-06`).
- **COMPONENTS:**
  - Chart Inspector (`sort`, `maxCategories`, `palette`, `description`, `showTable`): `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` live chart in `T05-04`.
  - Interactive Table (search, sort, 10/25/50 paging, 2k-row benchmarks): `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` inside SharePoint Host in `T05-06`.
  - `Timeline` + responsive `Section` layouts: `TENANT_TEST_REQUIRED` inside real SharePoint chrome (`T05-01`, `T05-07`).
- **EXPORT:**
  - Export Readiness, data-at-rest summary, grouped blockers: `LOCAL_ONLY` + `TENANT_TEST_REQUIRED` file comparison (`T05-02`).
- **TEMPLATES:**
  - `Technical Preview Demo` + 5 polished templates: `TENANT_TEST_REQUIRED` upload & chrome check (`T05-01`).
- **QUALITY:**
  - Full WCAG 2.1 AA `axe-core`, 320 px responsiveness (`scrollWidth <= clientWidth`), performance audit, Vite code splitting, `import.meta.dirname` bridge config, and Vite `optimizeDeps.entries` dev-server fix: `LOCAL_ONLY` (real SharePoint narrow-column responsiveness tracked in `T05-07`).

---

## 5. Exact Final Test Baseline (Code HEAD `7ee6750`)

- `npm run typecheck`: PASS (`tsc --noEmit`, 0 errors)
- `npm run lint`: PASS (`eslint .`, 0 errors, 0 warnings)
- `npm test` (`npx vitest run`): **42 test files / 604 tests PASSED**
- `npm run bridge:typecheck`: PASS
- `npm run bridge:lint`: PASS
- `npm run bridge:test`: **7 test files / 78 tests PASSED**
- `npm run build`: PASS (`vite v8.4.0`, 191 modules)
- `npm run bridge:build`: PASS (`vite v8.4.0`, 109 modules)
- `npx playwright test --trace off --reporter=list`: **55 / 55 PASSED** (across `studio.spec.ts`, `components.spec.ts`, `listlive.spec.ts`, `livedata.spec.ts`, `bridge.spec.ts`, `data.spec.ts`)
- **WCAG 2.1 AA (`axe-core`)**: 0 violations across all Studio editor panels, Start Experience, Data Sources, Export Readiness, exported Static Safe pages (at 320 px too), and Interactive Safe Live pages.
- **320 px responsive check**: 0 horizontal overflow (`scrollWidth <= clientWidth`) verified in `e2e/studio.spec.ts` (Inspector + Section + Timeline + Technical Preview Demo).
- **`ZERO_DATA_AT_REST`, Exported HTML Boundary, Golden Baseline**: ALL PASS (`tests/zero-data-at-rest.test.ts`, `tests/data-boundary.test.ts`, `tests/livedata-export.test.ts` baseline 6556 B SHA-256 unchanged, `tests/security-audit.test.ts`, `tests/section-authoring.test.ts`, `tests/rebind.test.ts`, `tests/grouped-readiness.test.ts`).

---

## 6. Build & Development Environment Findings

- **Vite root dev dependency-scan fix (`e905566`):** Root `vite.config.ts` had no `optimizeDeps.entries`, causing Vite 8's dependency scanner during `npm run dev` to discover `browser-bridge-extension/public/popup.html` and fail scanning `popup.js`. Fixed cleanly via `optimizeDeps: { entries: ['index.html'] }` in root `vite.config.ts`; pinned with regression test `tests/dev-config.test.ts` (including spawning Vite dev server with forced dependency scan).
- **Production Studio bundle layout (`npm run build` on `7ee6750`):**
  - `dist/assets/index-*.css`: ~8.25 kB
  - `dist/assets/LiveDataPanel-*.js`: ~6.31 kB (lazy-loaded)
  - `dist/assets/zod-vendor-*.js`: ~92.30 kB
  - `dist/assets/livedata-core-*.js`: ~173.90 kB
  - `dist/assets/react-vendor-*.js`: ~218.34 kB
  - `dist/assets/index-*.js`: ~258.27 kB
  - `dist/assets/exceljs.min-*.js`: ~929.36 kB (remains intentionally lazy; note Vite's >500 kB chunk warning still notes `exceljs.min`)
- **Browser Bridge build separation:** `npm run bridge:build` emits `browser-bridge-extension/dist/{background,popup,shared-*}.js` cleanly with `import.meta.dirname` (no `__dirname` warning).
- **Frozen dependencies & manifest:** `package-lock.json` and `browser-bridge-extension/public/manifest.json` are byte-identical to `origin/feature/data-foundation`.
- **npm `allowScripts` / esbuild note:** No `.npmrc` modifications exist in the repo; local runs succeeded directly in Windows PowerShell with existing installed dependencies.

---

## 7. Security Invariants Verified (Zero Regressions)

- **`ZERO_DATA_AT_REST`:** Verified (`tests/zero-data-at-rest.test.ts`, `tests/section-authoring.test.ts`, `tests/grouped-readiness.test.ts`, `e2e/listlive.spec.ts`): Live components keep 0 runtime rows in exported HTML and saved JSON (including inside Section children); Browser Bridge sample previews live in React memory only; no person values or raw `__LD_RESULTS__` persisted; no cookies or tokens touched.
- **Exported HTML boundary:** Verified (`tests/data-boundary.test.ts`, `tests/security-audit.test.ts`): exported HTML contains zero Browser Bridge, companion, localhost, CLI, editor-only (`Empty section` / `data-sphs-editor-only`), or arbitrary `fetch` code. `src/core/data/rebind.ts` imports strictly pure data/project modules.
- **Browser Bridge manifest (`browser-bridge-extension/public/manifest.json`):** `permissions: ["activeTab", "scripting"]`, `host_permissions: ["http://127.0.0.1/*"]` ONLY; verified by `tests/bridge-manifest.test.ts`.
- **Experimental feature flags:** `VITE_EXPERIMENTAL_EXCEL_LIVE` and `VITE_EXPERIMENTAL_LIST_LIVE` remain **OFF (`false`) by default**. Batch `Apply Live mode` stays disabled unless flagged AND explicitly acknowledged on the source.
- **Source rebind invariants:** `rebind.ts` excludes `hidden`/`system` fields from auto-matching & selectable dropdowns (never flips `fieldSettings.*.include = true`), refuses silent incompatible remapping, preserves missing filters so validator flags them, and discards synthetic/snapshot rows (resets `mode` to `design-preview`).
- **Section nesting invariant:** Enforced 1-level `Section` child limit in Zod (`SectionComponentSchema`), state reducer (`add`, `insert`, `move-into-section`), and UI pickers.
- **New security/adversarial tests added:** `tests/security-audit.test.ts`, `tests/section-authoring.test.ts`, `tests/rebind.test.ts`, `tests/grouped-readiness.test.ts`, `tests/dev-config.test.ts`.

---

## 8. Project / Schema & Migration Review Matrix

| Area | Persisted in Project JSON? | Schema / Version Change? | Existing Projects Loadable? | Migration Implemented? | Regression Test Location |
|---|---|---|---|---|---|
| `Section` children & layout props (`layout`, `gap`, `maxWidth`, `align`, `bg`, `border`, `padding`) | YES (`page.components`) | Additive v1 (`children` default `[]`) — no version bump | YES | Yes: `flattenComponents`, `mapComponents`, `projectAtRest`, `migrateLegacyLiveKpis` traverse children | `tests/layout.test.ts`, `tests/section-authoring.test.ts`, `tests/zero-data-at-rest.test.ts` |
| `Timeline` (`steps[]`) | YES (`page.components`) | Additive v1 — no version bump | YES | N/A | `tests/layout.test.ts`, `tests/security-audit.test.ts` |
| `dataChart` options (`order`, `maxCategories`, `palette`) | YES (`chart` object) | Optional properties added cleanly | YES | N/A | `tests/chart.test.ts` |
| Undo / Redo (`MAX_HISTORY = 30`) | NO (in-memory only) | NO | YES | Clears history on project load | `tests/project-lifecycle.test.ts` |
| Source Rebinding (`rebind.ts`) | Only resulting updated `DataComponent` bindings & optional `dataSources` list | NO | YES | Updates `dataSourceId`, remaps compatible fields, resets to `design-preview` & drops `snapshot` | `tests/rebind.test.ts`, `e2e/components.spec.ts` |
| Grouped Readiness (`GroupedIssue`) | NO (derived view state) | NO | YES | N/A | `tests/grouped-readiness.test.ts` |
| Source-level Modes (`prepareBatchSnapshotPlan` / `applySourceLiveMode`) | Only confirmed `snapshot` or `mode: 'live'` via standard `DataBindingSchema` | NO | YES | Live strips any `snapshot` | `tests/grouped-readiness.test.ts`, `e2e/listlive.spec.ts` |
| Templates (`catalog.ts`) | Only when user saves project created from a template | NO | YES | Synthetic `ds-demo-delivery` replaceable via `BUG-P0-03` flow | `tests/templates.test.ts`, `tests/rebind.test.ts` |

**Claude pre-merge focus:** Review `src/core/project.ts` (`SectionComponentSchema`, `migrateLegacyLiveKpis`, `projectAtRest`), `src/core/data/rebind.ts`, `src/editor/state.ts`, and `src/core/export/render.ts` (`data?.target === 'editor'` empty-section exclusion).

---

## 9. Manual Product Review Findings Resolved

1. **`UX-P0-01` (Inspector placement):** Moved Inspector immediately below Page Outline in the left column; component selection and creation open Inspector immediately with identifiable header (`e2e/studio.spec.ts`).
2. **`UX-P0-02` (Section container authoring):** Added explicit **Add component to section**, hierarchical Outline, `Move into section` / `Move out of section` / `Move up` / `Move down`, `Unwrap children`, deep-copy Section duplication, delete confirmation for non-empty Sections, 1-level nesting lock, and editor-only `"Empty section"` / `"Add component"` preview cue (`tests/section-authoring.test.ts`, `e2e/studio.spec.ts`).
3. **`BUG-P0-03` (Connected SharePoint source not reaching template/data components):** Added automatic detection of placeholder/missing component bindings (`ds-demo-delivery`, etc.) when a real list connects, `"Use <List> SharePoint List for the dashboard?"` prompt, **Replace / Rebind data source** mapping UI with compatibility enforcement, and full canvas preview rehydration (`tests/rebind.test.ts`, `e2e/components.spec.ts`).
4. **Repeated preview/mode blockers + mode workflow:** Grouped identical validation blockers per source in `ExportReadinessPanel` with expandable component details and `[ Configure data mode ]` jump, paired with source-level `#source-modes` explaining `Preview` / `Snapshot` / `Live` and providing batch Snapshot (consent-gated) & Live (flag + acknowledgement-gated) transitions (`tests/grouped-readiness.test.ts`, `e2e/listlive.spec.ts`).

---

## 10. Tenant Validation Matrix

Detailed step-by-step protocol written to:
`docs/testing/v05-technical-preview-tenant-validation.md` (`T05-01` through `T05-07`).

---

## 11. Deferred Items (Not Required for v0.5)

- **POST_V05:** `TP-002` full multi-widget auto Dashboard Generation Wizard (templates + chart suggestions + rebind suffice for v0.5); `TP-008` Accordion component; `TP-009` Tabs component; broader `TP-022` SharePoint type coercions beyond conservative text/warnings until `T05-04` observations; multi-locale/enterprise rollout matrix; store packaging/distribution of Browser Bridge extension; CLI (`M6-A`) interactive auth setup.

---

## 12. Strict Merge Blockers

Do **NOT** integrate into `feature/data-foundation` if ANY of the following occur during review:
1. Any gate failure (`typecheck`, `lint`, `npm test`, `npm run build`, `bridge:*`, or `npx playwright test --trace off`).
2. Any `ZERO_DATA_AT_REST` failure (live/preview rows appearing in saved `.json` or exported `.html`).
3. Any exported HTML boundary violation (bridge/localhost/editor-only `Empty section` markup appearing in export).
4. Any unauthorized Browser Bridge manifest permission or `package-lock.json` drift.
5. Any project migration failure on older v1 JSON files.
6. Source rebind silently approving hidden/system fields, silently remapping incompatible columns, or carrying snapshot rows into Live/preview rebinds.
7. Recursive Section nesting corruption or undo/redo state corruption.
8. Regression in `npm run dev` dependency scan (`popup.js` / extension popup error).
9. Any P0 manual workflow (`UX-P0-01`, `UX-P0-02`, `BUG-P0-03`, grouped readiness) failing interactive verification.
*(Note: Controlled tenant validations `T05-01`–`T05-07` are tracked as `TENANT_TEST_REQUIRED` and should NOT block local code review, though they are required before tagging/releasing a candidate for wider pilot.)*

---

## 13. Recommended Claude Code Review Order

1. `git fetch origin && git checkout agent/technical-preview-v0.5 && git merge-base origin/feature/data-foundation HEAD` (verify clean base `de19a188`).
2. Run clean local gates (`npm run typecheck && npm run lint && npm test && npm run build && npm run bridge:typecheck && npm run bridge:lint && npm run bridge:test && npm run bridge:build && npx playwright test --trace off`).
3. Inspect `src/core/project.ts` & `src/editor/state.ts` (Section 1-level schema, undo/redo, container actions).
4. Inspect `tests/zero-data-at-rest.test.ts`, `tests/data-boundary.test.ts`, and `src/core/export/render.ts` (baseline parity + editor-only cue isolation).
5. Verify `git diff origin/feature/data-foundation -- browser-bridge-extension/public/manifest.json package-lock.json` is empty.
6. Inspect `src/core/data/rebind.ts` & `src/editor/DataSourcesPanel.tsx` (`BUG-P0-03` mapping safety & source-level batch mode guards).
7. Inspect `src/core/exportReadiness.ts` & `src/editor/ExportReadinessPanel.tsx` (grouped blocker clarity + detail preservation).
8. Perform manual local smoke test via `npm run dev`:
   - Confirm clean startup without `popup.js` scan warning;
   - Start Experience -> `Technical Preview Demo` -> Outline -> Inspector order -> Section child authoring -> mock Source Rebind -> Preview -> Snapshot / Live flow.
9. Execute controlled tenant validation matrix `docs/testing/v05-technical-preview-tenant-validation.md` (`T05-01` through `T05-07`) on isolated synthetic test tenant.
10. Once review + validation pass, merge/cherry-pick into `feature/data-foundation` (do **not** merge to `main` prematurely).
