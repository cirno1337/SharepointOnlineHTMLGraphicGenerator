# Data-bound components audit (M5)

Date: 2026-11-27. Scope: `dataTable`, `dataKpi`, `dataCards`, the binding model, view models, renderer, preview store, add-to-page wizard, suggestions, snapshot consent and export rules. Method: implementation, then an adversarial pass (sample leakage, accidental export, person names in project JSON, stale previews, source switching, field removal and type change, hostile and long values, transform cost, numeric edge cases, inaccessible states, snapshot consent bypass, flaky tests). No tenant request was made for this milestone; the Browser Bridge was exercised only by the local harness.

## Why data did not appear in the editor before M5
By design, not a bug. Before M5 the component model had no data-bound type (`heading`, `text`, `callout`, `link`, `stamp`, `kpi`, `table`, `liveKpi`); `kpi` and `table` bind only to local Excel snapshots. "Selected fields" were a per-source `include` flag that configured the Data Explorer and decided which columns a preview reads. Sample rows lived in `DataSourcesPanel` local state and never reached application state, and there was no action to create a component from a source. Nothing was broken, so no existing path needed fixing.

## Findings
| ID | Sev | Finding | Result |
|---|---|---|---|
| A1 | HIGH (fixed) | A snapshot built from the whole sample would embed rows that the component's own filters exclude (a KPI "Status = Open" would carry every row in the HTML source). | Rows are filtered before embedding; a test proves excluded rows and values never appear. |
| A2 | HIGH (fixed) | A snapshot could go stale: adding a column or loosening a filter after embedding would silently show blanks or an incomplete subset, or export an unconfirmed selection. | Snapshot records `fields` and `filtersKey`; any mismatch is `snapshot-stale` and an export error until a new snapshot is confirmed. |
| A3 | HIGH (fixed) | A preview read before a column was ticked would show blanks without saying why. | `PreviewSample.fields`; a missing column makes the component ask for a new preview. |
| A4 | MEDIUM (fixed) | Two components with the same default caption produced duplicate landmark names (axe `landmark-unique`). | Region names carry the kind ("(table)", "(cards)"); a validation warning for equal titles. |
| A5 | MEDIUM (fixed) | `NaN`/`Infinity` could reach the screen from `formatValue` for non-finite numbers. | Non-finite values render as empty; KPI results are checked with `isFinite`; tests with 1.7e308 sums. |
| A6 | MEDIUM (fixed) | Opening a project that embeds snapshots gave no hint that it will export those rows. | The open message names it; saving asks for confirmation; export validation warns. |
| A7 | MEDIUM (fixed) | Component columns could be chosen that the preview does not read. | Only columns ticked in the data source are offered; an unticked column is a state, not blanks. |
| A8 | LOW (accepted) | Filter values are saved with the project and can contain a person's name or another business value typed by the user. | Documented; they are the user's own configuration, and the Save confirmation already warns about tenant-sensitive content. |
| A9 | LOW (accepted) | KPIs describe a sample (at most 25 rows). | Every KPI states "Based on a preview/snapshot of N rows (a sample, not the whole list)". Whole-list aggregation needs LiveData or a larger read and is out of scope. |
| A10 | LOW (accepted) | A hand-edited project file can carry a `snapshot` without the consent step. | The rows are visible on the canvas on open, the open message and the Save/Export validation warn; the consent record (`confirmedAt`) is informational, not an integrity guarantee. |
| A11 | LOW (open) | Search, live sorting and pagination of the table are not offered: Static Safe pages have no script. | Initial sort and filters apply; interactive behavior needs the Interactive Safe runtime (separate decision). |

## Reviewed and sound (with tests)
- **Sample persistence:** previews live in `App` state only; `JSON.stringify(project)` contains no row values, no person names (`tests/data-components.test.ts`, e2e); the project only gains `binding.snapshot` after a confirmation.
- **Accidental export:** the exporter renders with no data context, which resolves a design-preview component to a placeholder; validation blocks export with the exact required message; a render with `target: 'export'` ignores previews even if passed.
- **Identity and secrets:** no UPN, token, cookie or host in components; people are display names only.
- **Hostile values:** `<script>`, `<img onerror>`, `javascript:`, `$&`, `$'`, `$\``, U+2028/2029/0085, `"><svg onload>`, already-escaped text and 5000-character strings render as escaped text; no `href`, no markup; values are cut at 500 characters; `validateHtml` reports no error on those pages.
- **Transform cost:** at most 25 rows, 10 filters, 3 sorts, cards capped at 12; no regular expressions from users; all through the shared transform functions.
- **Source switching and removal:** switching a component's source clears columns, filters, sorts and snapshot; a removed source or column is a state; one broken component does not affect the others (tested).
- **Boundary:** the exporter imports only pure data modules (`binding`, `viewModel`, `transform`, `types`); a test forbids any connector, bridge, sharepoint or companion import there; no scripts were added to exports (Static Safe stays script-free, `scanExport` unchanged).

## Accessibility audit
axe-core 4.14 (wcag2a, wcag2aa, wcag21a, wcag21aa, best-practice) on an export-profile page with table, KPI and cards in three states (rows, needs-sample placeholders, empty): zero violations after A4. Table: real `<table>`, `<caption>`, `<th scope="col">`, `aria-sort` on the sorted column, a note linked by `aria-describedby`, a focusable labelled scroll region, a visually hidden header when "Show header" is off. KPI: a labelled group with the calculation sentence as description; value never color-only. Cards: a semantic list, the status as text (the accent colour is decoration), field names announced for status and metadata. Editor controls have explicit labels; the filter rows are labelled groups. Not claimed: keyboard sorting, search and pagination (not available).

## Residual risks
Real-tenant item shapes for URL, image, location, taxonomy and multi-value columns remain UNVERIFIED_IN_TENANT (values arrive empty or as display text); currency shows no symbol because the locale id is not mapped; dates are UTC.

## Controlled real-browser validation (2026-11-29)
Observed on 2026-11-29 through the Browser Bridge against the approved test list: lists, schema (89 fields, 12 visible, 77 hidden/system), the preview confirmation before any item request, 23 rows into memory only, Disconnect; M5-RB-10 (GET-only boundary) PASS. The component-level results of the first run (Data Table 23 rows, Data KPI 17 "based on a sample of 23 rows", Data Cards 12, no sample rows in the saved project, reopen needs reconnect and reconnect restores the components, Disconnect expires previews, design-preview export blocked) were reported by the user for 2026-11-27 and are recorded as user-reported only: they were not written down that day and were not re-observed. Sanitized case table: `docs/testing/browser-bridge-test.md`. Controlled M5 validation is closed.
