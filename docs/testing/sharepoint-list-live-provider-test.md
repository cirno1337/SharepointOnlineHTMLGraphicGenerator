# SharePoint List LiveData provider: tests and controlled tenant tests

## Automated (synthetic data only, no tenant)
| File | Covers |
|---|---|
| `tests/livedata-list.test.ts` | Parser (valid, empty, missing rows, zero headers, missing content, wrong format, malformed JSON, host error/errorCode sanitized, duplicate/too many/hostile/prototype headers, short rows padded, wide rows refused, too many rows, payload limit, large/null/Unicode/HTML/formula values); default-deny projection (extra sensitive fields never appear, system fields only when approved, missing/unknown field warnings, malicious unused fields inert, volume and coercion warnings with counts only); coercion (text, person, strict numbers incl. NaN/Infinity/localized, booleans, strict ISO dates without roll-over, unverified types string-only) |
| `tests/livedata-list-runtime.test.ts` | Minimum manifest entry, validator refusals, no unused field names or rows in the export, export gating (build flag, acknowledgement, Interactive Safe; no tenant-test flag), persistence without rows, runtime drift; jsdom runtime: Table/KPI/Cards parity with the editor view models, per-component failure states, labelled snapshot fallback, fixed refresh message with cooldown, hostile values inert, type warnings; interactive table state, runtime controls, refusal outside live mode |
| `tests/chart.test.ts` | Chart grouping and aggregation, bounds, refusals, accessible static SVG, escaping, Static Safe validity |
| `tests/data-boundary.test.ts` | Provider off by default; the List runtime has no network, storage, connector, `innerHTML`, `console` or `eval` vocabulary |
| `e2e/listlive.spec.ts` | Default build disabled; flagged UI and notices; exported runtime in Chromium (no network, no storage, fixed refresh message); axe on live, denied, no prefetch, malformed, empty and fallback states; keyboard; interactive table keyboard and axe; chart axe |

Synthetic fixtures: `tests/fixtures/livedata-list/` (shape-faithful to the observation: 78 internal-name headers including system and person fields, 23 positional string rows; invented values).

## Controlled tenant tests (prepared, NOT executed; each needs explicit approval)
Use only SYNTHETIC_LIST_A, the existing lab site, new pages named `sphs-lab-l2-*`; record sanitized results only.

**L2-RB-01 Studio-generated List LiveData page.** Build Studio with `VITE_EXPERIMENTAL_LIST_LIVE=true` (at the time of the run a temporary tenant-test flag also lifted the permission gate; both were removed after L2-PERM, D-034); configure the list source (site address, list id), add a live Data Table, KPI, Cards and an interactive table on fields that exist in the list, export Interactive Safe, upload as a new page, open in view mode. Record: states, row and KPI shape (counts only), no unused fields visible, refresh behavior, edit-mode message, stored-file comparison.

**L2-PERM (security gate).** With the non-admin TEST_VIEWER account in its own browser profile (signed in by the user): baseline (page and list denied) → Case C: break inheritance on the one L2 page and grant TEST_VIEWER Read on it only; expect PAGE accessible, LIST denied, and **no list data** in the page (`HOST_ACCESS_DENIED`, `NO_PREFETCH` or an error; never rows; record whether headers arrive with zero rows, which would look like an empty list). If rows appear: stop, `BLOCKED_SECURITY`. → Case B: grant TEST_VIEWER direct Read on the list only; expect live data. → Restore: remove both grants, restore page inheritance, compare with the baseline, verify denial again. No group, site or sharing change. Blocked so far: the TEST_VIEWER session is not available to Claude (`BLOCKED_USER_INTERACTION`).

**L2-TYPES.** Read-only observation of how existing columns of SYNTHETIC_LIST_A serialize (probe page counting patterns, no values). Columns not present in the list (currency, multi-choice, multi-person, lookup, URL, image, location, taxonomy, date-only, localized number/date) need list changes: separate approval.

**L2-FRESHNESS.** Change one synthetic value, Refresh without reload, record the delay, restore. Writes list data: separate approval.

## L2-RB-01 result (2026-11-30, executed with approval): PASS
A Studio Interactive Safe export (commit 64fb923 code) with three live KPIs, a live table, an interactive live table and live cards over SYNTHETIC_LIST_A was rendered with SYNTHETIC identifiers; the real site address and list id were substituted inside the browser (taken from the existing control page's manifest, so the key equals the observed `spItemUrl`) and uploaded as the NEW page `sphs-lab-l2-rb01.html`. No tenant identifier was written to disk; the local file was deleted.

| Check | Result |
|---|---|
| Manifest stored | exactly `kind, listId, spItemUrl, webUrl`; no authoring marker; 2 scripts (manifest, List runtime) |
| View mode | every component LIVE: total records 23 (list item count 23), distinct statuses 2, live table 23 of 23 rows sorted by title, cards rendered |
| Studio wording | "Calculated from the LiveData rows SharePoint currently delivered to you (23 rows)", "Loaded from SharePoint at …", "Recent list changes may take time to appear." |
| Interactive table | 10 rows per page, Next page, sort toggle (descending), search narrowed to the matching rows with an aria-live count; no network request by the page |
| DateTime column | the "Latest created" KPI showed "No value" and "23 values could not be read as dates and were excluded": the LiveData DateTime strings are NOT strict ISO with a zone (format still unobserved; conservative coercion behaved as designed). Input for L2-TYPES. |
| Refresh | the host reloaded the frame; components re-rendered LIVE with a new loaded time |
| Edit mode | SharePoint banner "Live data isn't available while editing"; every component showed the NO_PREFETCH message; Discard edits; stored file unchanged (same size and modification time, not checked out) |
| **Data at rest in the tenant** | the stored file was compared read-only with the list's item titles and author/editor display names: **0 of 22 distinct values present**; no snapshot in any configuration |
| Upload rewrite | stored 69,818 bytes vs 69,452 characters uploaded (SharePoint's usual additions) |

Open from this run: L2-PERM (release-blocking), L2-TYPES (DateTime format), L2-FRESHNESS.

## L2-PERM result (2026-11-30, executed with approval, restoration included): PASS
Page `sphs-lab-l2-rb01.html`, list SYNTHETIC_LIST_A, viewer **TEST_VIEWER** (the non-admin account used for LD-07, in its own Edge profile, signed in by the user; two addresses the user gave resolved to the same SharePoint user, which received every grant). AUTHOR made the permission changes through the SharePoint REST API from the author's browser; TEST_VIEWER reported what the page showed (states and counts only). No group, site, sharing-link or list-data change.

| Phase | Page | List | TEST_VIEWER saw | Result |
|---|---|---|---|---|
| Baseline | inherits, 16 assignments; no item access for TEST_VIEWER | inherits, 16 assignments; no item access | page and list: "You need access" | suitable |
| Case C: page inheritance broken (copy), Read for TEST_VIEWER on the page only | Read | inherits, no access | every component (3 KPIs, live table, interactive table, cards): "The list data SharePoint delivered could not be read." **No count, no row, no card.** | **CASE_C_PASS** |
| Case B: list inheritance broken (copy; it inherited before), Read for TEST_VIEWER on the list | Read | Read | KPIs 23 and 2 (date KPI "No value", 23 excluded as before), live table 23 of 23 rows, interactive table page 1 of 3, 6 cards; "Loaded from SharePoint at …" | **CASE_B_PASS** |
| Restoration: both grants removed, page and list inheritance reset | inherits, 16 assignments, equal to the baseline and to the site | inherits, 16 assignments, equal to the baseline | page and list: "You need access" | **RESTORED** |

C → B comparison (TENANT_OBSERVED_ONCE, not Microsoft-documented): same user, same HTML page, same list, same browser profile, same runtime; the only changed variable was direct Read on the list. Case C: page access yes, list access no, LiveData rows **no**. Case B: page access yes, list access yes, LiveData rows **yes**. The host therefore delivered list rows according to the viewer's own list permission in this test.

Denial shape (audit M6): in Case C the runtime state was MALFORMED_DATA, which (by the runtime's mapping) means the result key WAS present with `format: "rows"`, no `error`/`errorCode`, and content that did not parse into headers and rows (missing, null or without headers). Shape class **E (another shape)**: not an explicit access error (A), not a missing key (B), not headers with zero rows (C), not rows=[] with headers (D). The exact payload was not captured (no probe page was authorized for TEST_VIEWER). Studio change after the test: this case is now `NOT_DELIVERED` ("SharePoint did not deliver readable list data. You may not have access to the list, or the data is unavailable."), and headers with zero rows are `NO_ROWS_DELIVERED` ("SharePoint delivered no list rows. The list may be empty, or you may not have access to it."), so a denial never reads as an empty list. Limited Access entries and the User Information List entry were left untouched (TEST_VIEWER already had site-level Limited Access from LD-07).

## L2-TYPES, read-only part (2026-11-30)
Executed from the author's own browser profile (AUTHOR) with read-only REST metadata calls only; no page, list, permission or file change. Results are type counts, never column names or values.

- The HTML viewer's LiveData frame cannot be read from the hosting page (one frame sandboxed without `allow-same-origin`, one on another origin: both `SecurityError`). Observing how values serialize therefore needs a probe page running inside the frame (a new lab file in Site Pages), which is a tenant write and waits for separate approval.
- SYNTHETIC_LIST_A (generic list, 23 items, 89 fields by schema; LiveData delivered 78 headers in L1-03). Field types present (TypeAsString, counts): Text 5 (+4 hidden), Choice 2, DateTime 2 (Created, Modified), User 2 (Author, Editor), UserMulti 1, Counter 1, Lookup 8 (+28 hidden), Boolean 2 (hidden), Integer 5 (hidden), Number 1 (hidden), Guid 2 (hidden), Note 1 (hidden), Computed 21, ContentTypeId 1, File 1, ModStat 1, Attachments 1.
- Coverage without list changes: Text, Choice, DateTime (date and time), User, UserMulti, Counter, Integer, Number (hidden system column only), Boolean (hidden), Lookup (system), Guid, Note (hidden). **Not present** (need list changes and separate approval): Currency, MultiChoice, visible Number, URL/Image, Location, managed metadata, date-only DateTime, a visible multi-line Note, localized number/date formats.

## L2-TYPES probe result (2026-11-30, approved; AUTHOR profile; TENANT_OBSERVED_ONCE)
Probe page `sphs-lab-l2-types.html` (new lab file in Site Pages: the control page's manifest plus a probe script; the column-type map was embedded in the page in the browser, nothing written to disk). Inside the frame it classified every delivered cell into a pattern and displayed **counts per column type only** (no values, no column names). Digits in shapes are masked as 9. Site regional settings read through REST: locale 2057 (en-GB), 24-hour time, decimal ".", thousands ",", time zone UTC (London). No list, permission or sharing change.

| Type (delivered columns) | Observed pattern counts (23 rows) | Reading |
|---|---|---|
| DateTime (2) | 46 × `99/99/9999 99:99` | **`DD/MM/YYYY HH:mm`**: 92 date-time cells overall, first part > 12 in 50, second part never > 12; 24-hour (hour > 12 in 8); no seconds; **no time zone** |
| Number (1, hidden) | `999` × 9, `9,999` × 14 | locale-formatted with a **thousands separator** (matches the site's ","); not invariant |
| Integer (4, hidden) | plain digits | invariant |
| Counter (1) | plain digits | invariant |
| Boolean (2, hidden) | `Yes` × 23, empty × 23 | **localized words**, not true/false or 1/0 |
| User (2) | display text with ", " × 46 | display names, no e-mail |
| UserMulti (1) | empty × 23 | shape unobserved (no values in the list) |
| Lookup (31, mostly system) | includes `;#` × 23, date-times, GUIDs, digits | mixed; system lookups carry `id;#value` or derived values |
| Choice (2) | text, digits | plain text |
| Guid, Text, Note, Computed | as expected (Note empty) | text |

Consequences for Studio (no code change yet): today's coercion is strict and invariant, so DateTime, grouped numbers and Yes/No stay text with a warning, which is the designed conservative behavior (the "Latest created" KPI showed "No value" in L2-RB-01 for exactly this reason). Whether LiveData follows the site or the viewer's regional settings, and whether date-times are in site-local or UTC time, is **not observed** (the run was in UTC winter time, author and site share the format). A locale-aware coercion would have to be pinned to declared site regional settings and tested with a viewer whose locale differs before it is trusted.

### L2-TYPES follow-up (2026-11-30)
Studio now reads the observed forms through an experimental regional profile (D-036). The next controlled test, without changing any language or regional setting: open the existing Studio page with a regional profile as TEST_VIEWER after the author grants page and list Read again (as in L2-PERM Case B, restored afterwards), and compare the delivered date-time order and number separators with the author's (states and pattern counts only). It answers whether LiveData follows the site or the viewer only if the two accounts' regional settings already differ; otherwise the question stays open.
