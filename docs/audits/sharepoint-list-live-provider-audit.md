# Audit: SharePoint List LiveData provider (experimental), 2026-11-29

Scope: commits d0dedaf..HEAD on `feature/data-foundation` (parser, projection, coercion, provider, runtime bundle, live components, editor, interactive table, chart foundation). An independent read-only reviewer audited the implementation adversarially; every BLOCKER/HIGH and the low-risk MEDIUM findings were fixed with regression tests (`tests/livedata-list-runtime.test.ts`, "audit regressions" and "audit M1"). Evidence classes: the contract is `TENANT_OBSERVED_ONCE`; this code is `LOCALLY_IMPLEMENTED` and `LOCALLY_TESTED`, not `TENANT_VALIDATED`.

| ID | Sev | Finding | Status |
|---|---|---|---|
| H1 | HIGH | Projection limits what Studio shows, not what a viewer receives: the host's full result stays in the frame, and the notice implied protection. | Fixed: new exposure notice (validation warning and the configuration form): SharePoint still delivers every field of every row the viewer may read; do not use List LiveData where viewers must not read other columns. The runtime deletes the consumed `__LD_RESULTS__` entries (defence in depth only). The export gate stays until L2-PERM. |
| H2 | HIGH | A live component's snapshot fallback was serialized whole into `data-sphs-cfg` (unused columns, all rows). | Fixed: the fallback is reduced at export to the needed fields, the component's filters and its row/card limit; snapshot staleness is validated for live components too. |
| H3 | HIGH | Live field approval was enforced only by the editor pickers; an edited project could bind unselected or system fields. | Fixed: validation error and render refusal for fields not selected for reading in the data source; warning for system, hidden, person or sensitive-named columns. |
| M1 | MEDIUM | `validateHtml` did not check the live configurations. | Fixed: each placeholder must point at a list entry and carry exactly the fields its component needs. Note: an export can still be edited after upload; validation protects Studio's output, not the tenant copy. |
| M2 | MEDIUM | `renderPage` emitted list output regardless of the build flag; the tenant report ignored list flags. | Fixed: `renderPage(..., { listLive })`; App and the tenant report pass the flags; report comment corrected. The flag is a build-time switch, not a security boundary. |
| M3 | MEDIUM | Date-only coercion of a date-time shifted the day through UTC. | Fixed: a date-time for a date-only column stays text with a warning until the format is observed. |
| M4 | MEDIUM | Shared transforms parsed any string as a date; KPIs silently excluded unreadable numbers. | Fixed: only ISO strings are compared as instants; live KPIs state how many values were excluded. |
| M5 | MEDIUM | Interactive table reformatted every cell on every keystroke; Intl objects created per cell. | Fixed: per-table cell cache, cached number formatters, 200 ms search debounce. |
| M6 | MEDIUM | Denial could look like an empty live list. | Partly: KPI wording now says "delivered to you"; zero-row delivery added to the L2-PERM matrix. Open until L2-PERM. |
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
