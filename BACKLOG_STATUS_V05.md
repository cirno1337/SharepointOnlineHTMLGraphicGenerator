# SharePoint HTML Studio — v0.5 Backlog Status Summary

Derived from `BACKLOG.md` and actual verified state on `agent/technical-preview-v0.5` (clean HEAD prior to handover docs commit: `7ee6750`). Note: `BACKLOG.md` is stored as a legacy single-line file; this companion status index avoids rewriting `BACKLOG.md` formatting while giving an authoritative per-item disposition.

| ID | Title | Status | Notes / Commits / Evidence |
|---|---|---|---|
| **TP-001** | Technical Preview start experience | **DONE** *(TENANT_TEST_REQUIRED: n/a local)* | `beef53e` — Start panel with blank project, 7 templates, SharePoint/Excel quick links, experimental badges, axe & 320 px verified (`tests/templates.test.ts`, `e2e/studio.spec.ts`). |
| **TP-002** | Dashboard generation wizard | **DEFERRED** | Post-v0.5. Current release includes chart recommendations + 1-click *Create SharePoint List Dashboard* template in `DataSourcesPanel`, plus `SharePoint List Dashboard` / `Technical Preview Demo` templates with explicit Source Rebind (`BUG-P0-03`). |
| **TP-003** | Chart Inspector completion | **DONE** | `db7ee3d` — Sort order (`value`/`label`), max categories (`2..12`), palette (`default`, `ocean`, `earth`, `high-contrast`), description, toggleable accessible table (`tests/chart.test.ts`, `e2e/listlive.spec.ts`). |
| **TP-004** | Data Source status UX | **DONE** | Baseline + enhanced by `c027f81`: source status cards (`SourceStatusPanel`), collapsed technical diagnostics, plus explicit source-level **Data modes** (`Preview` / `Snapshot` / `Live`) panel (`#source-modes`) & batch actions. |
| **TP-005** | Export Readiness panel | **DONE** (`TENANT_TEST_REQUIRED` for tenant file transform) | `f780f09`, `c027f81`, `7ee6750` — Authoritative readiness summary, data-at-rest metrics, source states, HTML byte size estimate, links count, a11y status, grouped blockers + `[ Configure data mode ]` jump (`T05-02` pending). |
| **TP-006** | Interactive Data Table polish | **DONE** | `db7ee3d` — Verified search, Clear search, keyboard sort, pager, 10/25/50 page sizes, plus synthetic 25 / 500 / 2,000-row performance benchmarks (`tests/interactive-table-perf.test.ts`). |
| **TP-007** | Responsive layout system | **DONE** (`TENANT_TEST_REQUIRED` inside SharePoint chrome) | `9357535`, `a63a0cf` — `Section` (`container`, `stack`, `columns-2`, `columns-3`, `grid`, gap/padding/width/align/bg/border) + full Section container authoring (`UX-P0-02`) + responsive preview switcher (`T05-01`, `T05-07` pending). |
| **TP-008** | Accordion component | **DEFERRED** | Post-v0.5 (`POST_V05`). |
| **TP-009** | Tabs component | **DEFERRED** | Post-v0.5 (`POST_V05`). |
| **TP-010** | Timeline / Process Steps | **DONE** (`TENANT_TEST_REQUIRED` inside SharePoint chrome) | `9357535`, `427836e` — Semantic `<ol>` timeline with `complete`/`in-progress`/`blocked`/`pending` badges, dates, notes, XSS-escaped output (`tests/layout.test.ts`, `tests/security-audit.test.ts`, `e2e/studio.spec.ts`). |
| **TP-011** | Template polish | **DONE** (`TENANT_TEST_REQUIRED` selected uploads) | `beef53e` — 5 polished templates (`Project Status Dashboard`, `SharePoint List Dashboard`, `Power Platform Solution Portal`, `Employee Onboarding`, `Troubleshooting Portal`) + `Compatibility Baseline`. |
| **TP-012** | Technical Preview demo template | **DONE** (`TENANT_TEST_REQUIRED` via `T05-01`) | `beef53e` — Full `Technical Preview Demo` showcase with hero, KPIs, bar/doughnut charts, table, cards, timeline, callout, responsive sections (`tests/templates.test.ts`, `e2e/studio.spec.ts`). |
| **TP-013** | Project lifecycle audit | **DONE** | `7b9c4a6`, `a63a0cf`, `5a61d01` — Bounded Undo/Redo (30 steps), file-input reset, duplicate/delete, section deep-copy/unwrap, save/reopen/export, source rebind (`tests/project-lifecycle.test.ts`, `tests/section-authoring.test.ts`, `tests/rebind.test.ts`). |
| **TP-014** | Error/empty/loading polish | **DONE** | `UX-P0-02` editor-only Empty section affordance; `BUG-P0-03` explicit missing-source/rebind flow; grouped Export Readiness blockers (`c027f81`) with recoverable `[ Configure data mode ]` action. |
| **TP-015** | Responsive final audit | **DONE** (`TENANT_TEST_REQUIRED` via `T05-07`) | Audited at 320 px desktop/mobile in `e2e/studio.spec.ts` (`UX-P0-01`, `UX-P0-02`, Start/Demo, Section/Timeline) with 0 horizontal overflow (`scrollWidth <= clientWidth`). |
| **TP-016** | Frontend bundle optimization | **DONE** | `8c9f4b4` — Lazy-loaded `LiveDataPanel` (`6.31 kB`), code-split `react-vendor` (`218.34 kB`), `livedata-core` (`173.90 kB`), `zod-vendor` (`92.30 kB`), preserved lazy `exceljs.min` (`929.36 kB`). |
| **TP-017** | Vite config forward compatibility | **DONE** | `8c9f4b4`, `e905566` — Replaced `__dirname` with `import.meta.dirname` in `browser-bridge-extension/vite.config.ts`; added `optimizeDeps: { entries: ['index.html'] }` in `vite.config.ts` with `tests/dev-config.test.ts`. |
| **TP-018** | Performance audit | **DONE** | `427836e` — Single-pass `formatCount` / cached grouping (`viewModel.ts`, regenerated `runtime.generated.ts`); verified 25 / 500 / 2,000 row benchmarks (`tests/performance-audit.test.ts`, `tests/interactive-table-perf.test.ts`). |
| **TP-019** | Accessibility audit | **DONE** | `427836e`, verified at `7ee6750` — Full-Studio WCAG 2.1 AA + keyboard Tab + component/export `axe-core` checks across all Playwright suites (0 violations). |
| **TP-020** | Security/adversarial Technical Preview audit | **DONE** | `427836e`, `a63a0cf`, `5a61d01`, `c027f81` — Hardened escaping (`tests/security-audit.test.ts`), `ZERO_DATA_AT_REST` (`tests/zero-data-at-rest.test.ts`), import boundary (`tests/data-boundary.test.ts`), safe rebind & mode guards. |
| **TP-021** | Regional profile controlled tenant validation | **TENANT_TEST_REQUIRED** | Local regional parsing/Bridge GET tests pass; live `REGIONAL_SETTINGS`/`TIME_ZONE` verification scheduled as `T05-03` & `T05-04`. |
| **TP-022** | Unverified SharePoint value types | **PARTIAL** (`TENANT_TEST_REQUIRED`) | Conservative string/warning architecture verified locally; real tenant `__LD_RESULTS__` payload shapes remain unverified (`POST_V05` for additional types after `T05-04`). |
| **TP-023** | Technical Preview release checklist | **DONE** | `7048820` — `docs/testing/v0.5-technical-preview-checklist.md` + updated validation plan (`docs/testing/v05-technical-preview-tenant-validation.md`) + `AGY_TO_CLAUDE_HANDOVER.md`. |

### Additional P0 Manual Review Resolutions Included in v0.5
- **UX-P0-01** (`698e874`): Inspector placed immediately under Page Outline; auto-opens on component creation/selection — **DONE (LOCAL_ONLY verified)**.
- **UX-P0-02** (`a63a0cf`): Section container authoring, child hierarchy, explicit Move In/Out/Up/Down, Unwrap, delete confirmation, deep-copy duplicate, 1-level nesting enforcement, editor-only empty cue — **DONE (LOCAL_ONLY + `T05-05` tenant smoke)**.
- **BUG-P0-03** (`5a61d01`): Explicit template/missing source replacement & compatible field mapping workflow (`rebind.ts` + `DataSourcesPanel`) — **DONE (LOCAL_ONLY + `T05-05`/`T05-06` tenant smoke)**.
- **Grouped Export Readiness & Batch Mode Actions** (`c027f81`, `7ee6750`): Repeated preview/mode errors grouped per source with expandable per-component details, `[ Configure data mode ]` jump, consent-gated batch Snapshot, and flagged-only batch Live — **DONE (LOCAL_ONLY + `T05-05`/`T05-06`)**.

### Claude Code review and tenant validation (2026-11-30)
- Integrated into `feature/data-foundation` (merge `95fcda6`), review fixes `d8ab088`, `008ea27`, `3829d4f`, `5d1c4d7`.
- **TP-021:** `TENANT_OBSERVED_ONCE` (T05-03 PASS, T05-04 PASS for the types present in the synthetic list).
- **TP-005, TP-007, TP-010, TP-011, TP-012:** `TENANT_OBSERVED_ONCE` (T05-01, T05-02, T05-07 PASS).
- **BUG-P0-03 and grouped readiness:** `TENANT_OBSERVED_ONCE` (T05-05, T05-06 PASS).
- New finding fixed: Export profile choice missing in List LiveData-only builds (T05-06).
- **TP-022:** unchanged (`PARTIAL`): grouped Number and Yes/No were not present visibly in the synthetic list; Date-only, MultiChoice, UserMulti values, LookupMulti, URL/Image, Location and Taxonomy remain text.

### Milestone closed (2026-11-30)
v0.5 = `TECHNICAL_PREVIEW_VALIDATED_ONCE`. Final T05 matrix, cleanup and known limitations: `docs/testing/v05-technical-preview-tenant-validation.md`, `docs/releases/v0.5-technical-preview.md`. v0.6 proposal (not started) follows.

#### v0.6 proposal (prioritized, not implemented)
- **P0:**
  - remove stale template labels such as "(synthetic snapshot)" after rebind;
  - normal-user soak testing on the test site;
  - project and source usability polish (save/reopen/reconnect flow, fewer reconnect prompts).
- **P1:**
  - Dashboard Generation Wizard (TP-002);
  - Accordion (TP-008) and Tabs (TP-009);
  - further responsive polish;
  - additional templates.
- **P2 research (tenant evidence first, list changes need approval):**
  - Date-only;
  - grouped Number and Yes/No regional LiveData;
  - MultiChoice, UserMulti, LookupMulti, URL/Image, Location and Taxonomy;
  - a second locale;
  - a second tenant.
- **Platform decisions:**
  - Browser Bridge packaging and distribution (store or enterprise deployment, update strategy);
  - CLI connector decision (M6-A stays BLOCKED_BY_CLI_AUTH_SETUP).
