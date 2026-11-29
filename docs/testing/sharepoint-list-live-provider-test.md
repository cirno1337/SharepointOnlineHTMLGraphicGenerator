# SharePoint List LiveData provider: tests and controlled tenant tests

## Automated (synthetic data only, no tenant)
| File | Covers |
|---|---|
| `tests/livedata-list.test.ts` | Parser (valid, empty, missing rows, zero headers, missing content, wrong format, malformed JSON, host error/errorCode sanitized, duplicate/too many/hostile/prototype headers, short rows padded, wide rows refused, too many rows, payload limit, large/null/Unicode/HTML/formula values); default-deny projection (extra sensitive fields never appear, system fields only when approved, missing/unknown field warnings, malicious unused fields inert, volume and coercion warnings with counts only); coercion (text, person, strict numbers incl. NaN/Infinity/localized, booleans, strict ISO dates without roll-over, unverified types string-only) |
| `tests/livedata-list-runtime.test.ts` | Minimum manifest entry, validator refusals, no unused field names or rows in the export, export gates (flag, acknowledgement, Interactive Safe, permission test), persistence without rows, runtime drift; jsdom runtime: Table/KPI/Cards parity with the editor view models, per-component failure states, labelled snapshot fallback, fixed refresh message with cooldown, hostile values inert, type warnings; interactive table state, runtime controls, refusal outside live mode |
| `tests/chart.test.ts` | Chart grouping and aggregation, bounds, refusals, accessible static SVG, escaping, Static Safe validity |
| `tests/data-boundary.test.ts` | Provider off by default; the List runtime has no network, storage, connector, `innerHTML`, `console` or `eval` vocabulary |
| `e2e/listlive.spec.ts` | Default build disabled; flagged UI, notices and export gate; exported runtime in Chromium (no network, no storage, fixed refresh message); axe on live, denied, no prefetch, malformed, empty and fallback states; keyboard; interactive table keyboard and axe; chart axe |

Synthetic fixtures: `tests/fixtures/livedata-list/` (shape-faithful to the observation: 78 internal-name headers including system and person fields, 23 positional string rows; invented values).

## Controlled tenant tests (prepared, NOT executed; each needs explicit approval)
Use only SYNTHETIC_LIST_A, the existing lab site, new pages named `sphs-lab-l2-*`; record sanitized results only.

**L2-RB-01 Studio-generated List LiveData page.** Build Studio with `VITE_EXPERIMENTAL_LIST_LIVE=true VITE_EXPERIMENTAL_LIST_LIVE_TENANT_TEST=true`; configure the list source (site address, list id), add a live Data Table, KPI, Cards and an interactive table on fields that exist in the list, export Interactive Safe, upload as a new page, open in view mode. Record: states, row and KPI shape (counts only), no unused fields visible, refresh behavior, edit-mode message, stored-file comparison.

**L2-PERM (security gate).** With the non-admin TEST_VIEWER account in its own browser profile (signed in by the user): baseline (page and list denied) → Case C: break inheritance on the one L2 page and grant TEST_VIEWER Read on it only; expect PAGE accessible, LIST denied, and **no list data** in the page (`HOST_ACCESS_DENIED`, `NO_PREFETCH` or an error; never rows; record whether headers arrive with zero rows, which would look like an empty list). If rows appear: stop, `BLOCKED_SECURITY`. → Case B: grant TEST_VIEWER direct Read on the list only; expect live data. → Restore: remove both grants, restore page inheritance, compare with the baseline, verify denial again. No group, site or sharing change. Blocked so far: the TEST_VIEWER session is not available to Claude (`BLOCKED_USER_INTERACTION`).

**L2-TYPES.** Read-only observation of how existing columns of SYNTHETIC_LIST_A serialize (probe page counting patterns, no values). Columns not present in the list (currency, multi-choice, multi-person, lookup, URL, image, location, taxonomy, date-only, localized number/date) need list changes: separate approval.

**L2-FRESHNESS.** Change one synthetic value, Refresh without reload, record the delay, restore. Writes list data: separate approval.
