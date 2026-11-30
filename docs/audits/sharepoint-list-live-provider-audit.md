# Audit: SharePoint List LiveData provider (experimental), 2026-11-29

Scope: commits d0dedaf..HEAD on `feature/data-foundation` (parser, projection, coercion, provider, runtime bundle, live components, editor, interactive table, chart foundation). An independent read-only reviewer audited the implementation adversarially; every BLOCKER/HIGH and the low-risk MEDIUM findings were fixed with regression tests (`tests/livedata-list-runtime.test.ts`, "audit regressions" and "audit M1"). Evidence classes: the contract is `TENANT_OBSERVED_ONCE`; this code is `LOCALLY_IMPLEMENTED` and `LOCALLY_TESTED`, not `TENANT_VALIDATED`.

| ID | Sev | Finding | Status |
|---|---|---|---|
| H1 | ~~HIGH~~ reclassified 2026-11-30: data-minimization concern, NOT a confidentiality blocker | Technical observation unchanged: projection limits what Studio shows; the host delivers every readable field of every readable row into the viewer's page runtime. Product assumption (2026-11-30): a viewer allowed to use a LiveData page may read the whole source list, so this delivery is not a confidentiality failure. | Audience warning shown in validation and in the configuration form: "Use Live SharePoint List only when everyone who can view this page is permitted to read the source list. SharePoint may deliver additional readable list fields to the page runtime even when components display only selected columns." Projection stays mandatory for component isolation, schema correctness, deterministic bindings and avoiding accidental rendering or logging. Consumed `__LD_RESULTS__` entries are deleted (hygiene). The real boundary is data at rest (ZERO_DATA_AT_REST) and viewer authorization (L2-PERM). |
| H2 | HIGH | A live component's snapshot fallback was serialized whole into `data-sphs-cfg` (unused columns, all rows). | Fixed, then superseded (2026-11-30) by the data-at-rest invariant: a live component has no data fallback; its snapshot is neither exported nor saved (`projectAtRest`), and switching to Live drops it. |
| H3 | HIGH | Live field approval was enforced only by the editor pickers; an edited project could bind unselected or system fields. | Fixed: validation error and render refusal for fields not selected for reading in the data source; warning for system, hidden, person or sensitive-named columns. |
| M1 | MEDIUM | `validateHtml` did not check the live configurations. | Fixed: each placeholder must point at a list entry and carry exactly the fields its component needs. Note: an export can still be edited after upload; validation protects Studio's output, not the tenant copy. |
| M2 | MEDIUM | `renderPage` emitted list output regardless of the build flag; the tenant report ignored list flags. | Fixed: `renderPage(..., { listLive })`; App and the tenant report pass the flags; report comment corrected. The flag is a build-time switch, not a security boundary. |
| M3 | MEDIUM | Date-only coercion of a date-time shifted the day through UTC. | Fixed: a date-time for a date-only column stays text with a warning until the format is observed. |
| M4 | MEDIUM | Shared transforms parsed any string as a date; KPIs silently excluded unreadable numbers. | Fixed: only ISO strings are compared as instants; live KPIs state how many values were excluded. |
| M5 | MEDIUM | Interactive table reformatted every cell on every keystroke; Intl objects created per cell. | Fixed: per-table cell cache, cached number formatters, 200 ms search debounce. |
| M6 | MEDIUM | Denial could look like an empty live list. | **Closed 2026-11-30 (L2-PERM):** a viewer without list access received a "rows" result with no readable content and no error (shape E); no data appeared. Studio now shows `NOT_DELIVERED` for that shape and `NO_ROWS_DELIVERED` for headers without rows, never an empty list or a 0 KPI. |
| L1 | LOW | `cfg.fields` carried field ids and native schema. | Fixed: minimal field facts only. |
| L2 | LOW | A failed resolve in the live branch was labelled LIVE. | Fixed: failure state. |
| L3 | LOW | Row count overstated when the projection was capped. | Fixed. |
| L4 | LOW | Number edge cases (more than 15 significant digits, underflow to 0, -0). | Fixed: text with a warning; -0 normalized. |
| L5 | LOW | Validator accepted list entries with only the Excel runtime (and the reverse) and duplicate list entries. | Fixed. Mixed Excel + List sources above 10 still blocked (accepted). |
| L6 | LOW | Inline-handler and `javascript:` heuristics can match attribute text in the configuration. | Accepted (false positive only; escaping is correct). |
| L7 | LOW | Refresh cooldown is client-side; refresh depends on the host reloading the frame. | Accepted (observed behavior). |
| L8 | LOW | The runtime drift test depends on the installed Vite version. | Accepted (a dependency bump fails loudly). |

Reviewed and sound: attribute JSON escaping, manifest JSON escaping, textContent-only rendering, SVG chart escaping, header validation and `Object.create(null)` records, parser bounds, per-component error isolation, diagnostics without values or identifiers, exact runtime string match in the validator.

Remaining risk (cannot be fixed in Studio): the host delivers the whole list to the viewer's browser; whether it enforces the viewer's list and item permissions is unknown until L2-PERM. Readiness therefore stays: LIST_PROVIDER_LOCAL `LOCALLY_TESTED`, LIST_PROVIDER_TENANT blocked.

## 2026-11-30 data-at-rest invariant
Product clarification: the security boundary for list data is **data at rest**, plus viewer authorization. Live mode HTML must contain zero list rows; projects must not persist LiveData or Browser Bridge preview rows. Implemented: no snapshot in live configurations or saved projects, no data fallback in the live runtime, `projectAtRest` on save and load, Live and Snapshot at-rest labels, configuration values identified in validation and the filter editor. Release-blocking test suite: `tests/zero-data-at-rest.test.ts` (sentinels through preview, project state and serialization, mock preview, live configuration, live export, manifest, data attributes, runtime, validation report, tenant-test report, diagnostics, console, committed files). L2-PERM remains release-blocking: PAGE yes / LIST no must give no live rows.

## 2026-11-30 L2-PERM
Permission isolation PASS once in the test tenant (Case C no rows, Case B rows, restored). The remaining tenant risk is reproducibility and item-level permissions (not tested). Security audit state: no BLOCKER or HIGH open; M6 closed; LOW L6, L7, L8 accepted.
