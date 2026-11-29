# SharePoint List LiveData experiments (L1 ledger)

Tenant `tenant-A`, list `SYNTHETIC_LIST_A`, browser Microsoft Edge driven through the Claude browser extension in the author's own signed-in session. Pages are new files in Site Pages named `sphs-lab-l1-*.html` (plus the Copilot control page). Variants are built inside the browser from the stored bytes of the control page; no tenant identifier or value is written to disk or Git. Nothing was deleted, overwritten, renamed, or written to the list. Read-only REST calls: Site Pages file names and sizes, the control page's stored bytes.

| ID | Date | MS-documented | Tenant-observed | Control | Single variable | Expected | Actual | Class | Security implications | Next |
|---|---|---|---|---|---|---|---|---|---|---|
| L1-01 | 2026-11-29 | list live data supported; contract not documented | yes | n/a | Copilot-created page from the list | live values | KPI 23, status KPIs, table, Loaded time, Refresh; "Share linked content" card (view-only links) approved by the user; Copilot reported the live-data view link could not be created | TENANT_OBSERVED_ONCE | Copilot offers a sharing mutation by default; viewers need direct list access | verify list sharing state read-only if needed |
| L1-02 | 2026-11-29 | no | yes | L1-01 | uploaded byte-identical copy (`sphs-lab-l1-copy.html`) | UNKNOWN | same KPIs and table | TENANT_OBSERVED_ONCE (PASS) | any page author who knows the list's site and id can reference it | reproduce once |
| L1-03 | 2026-11-29 | no | yes | L1-02 | `render()` replaced by a shape probe (`sphs-lab-l1-probe.html`) | UNKNOWN | 1 result key = `spItemUrl`; props `spItemUrl, format, content`; `format: rows`; content JSON `{headers, rows}`; 78 internal-name headers incl. system and person fields; 23 positional string rows; no metadata or error | TENANT_OBSERVED_ONCE | **whole-list delivery of 78 fields incl. hidden/system/person: STOP condition**; user decided to continue | L1-PERM |
| L1-03b | 2026-11-29 | no | yes | L1-02 | person-field probe (`sphs-lab-l1-person-probe.html`, counts only) | UNKNOWN | person cells are display names: no `@`, no `;#`, not numeric | TENANT_OBSERVED_ONCE | personal data limited to display names in this list | none |
| L1-04 | 2026-11-29 | no | yes | L1-02 | remove `ms-sp-authoring-source` only | UNKNOWN | PASS | TENANT_OBSERVED_ONCE | marker not required | none |
| L1-05 | 2026-11-29 | no | yes | L1-02 | remove the manifest script only | no prefetch | FAIL: "No prefetched result" | TENANT_OBSERVED_ONCE | manifest causal | L1-06 |
| L1-06a | 2026-11-29 | no | yes | L1-02 | manifest without `kind` | UNKNOWN | FAIL; host banner "Something went wrong"; "Could not derive driveId from spItemUrl" | TENANT_OBSERVED_ONCE | `kind` selects list vs file handling | none |
| L1-06b | 2026-11-29 | no | yes | L1-02 | manifest without `label` | UNKNOWN | PASS | TENANT_OBSERVED_ONCE | none | none |
| L1-06c | 2026-11-29 | no | yes | L1-02 | manifest without `listId` | UNKNOWN | FAIL: no prefetched result | TENANT_OBSERVED_ONCE | none | none |
| L1-06d | 2026-11-29 | no | yes | L1-02 | manifest without `webUrl` | UNKNOWN | FAIL: no prefetched result | TENANT_OBSERVED_ONCE | none | none |
| L1-06e | 2026-11-29 | no | yes | L1-02 | manifest without `spItemUrl` | UNKNOWN | FAIL: no prefetched result under the page's key | TENANT_OBSERVED_ONCE | none | none |
| L1-06f | 2026-11-29 | no | yes | L1-02 | manifest with only `spItemUrl` | FAIL | FAIL; host error as L1-06a | TENANT_OBSERVED_ONCE | minimum = kind + spItemUrl + webUrl + listId | reproduce |
| L1-CSP | 2026-11-29 | no | yes | L1-02 | Studio Interactive Safe CSP meta inserted first in `<head>` | UNKNOWN | PASS | TENANT_OBSERVED_ONCE | Studio CSP compatible | none |
| L1-EDIT | 2026-11-29 | no | yes | L1-02 | Edit mode once, Discard edits | no data | "Live data isn't available while editing"; "No prefetched result"; file unchanged, not checked out | TENANT_OBSERVED_ONCE | none | none |

## Prepared, NOT executed (need separate approval)
**L1-PERM (permission isolation).** Page access yes, list access no, with the non-admin TEST_VIEWER account used for LD-07. Expected invariant: the viewer receives no list data (error or empty result) and nothing from the author's session. Needs a permission change on the list or page: separate approval. Also check item-level permissions (an item the viewer cannot read must not be delivered).
**L1-FRESHNESS.** Author changes one synthetic value; viewer clicks Refresh without reloading; record old/new value and delay; restore only if approved. Writes list data: separate approval.
**L1-VOLUME.** A synthetic list with more than 100, 500 and 5,000 items (or a larger existing synthetic list) to find any row cap and the content size; needs a list change or a new list: separate approval.
**L1-TYPES.** A synthetic list (or new synthetic columns) with number, currency, date-only, date-time, yes/no, choice, multi-choice, lookup, multi-person, URL and calculated columns, to record each column's string format. Needs a list change: separate approval.
Pages created by L1 (kept, not deleted): the Copilot control page and `sphs-lab-l1-copy`, `-probe`, `-person-probe`, `-nomarker`, `-nomanifest`, `-man-no-kind`, `-man-no-label`, `-man-no-listid`, `-man-no-weburl`, `-man-no-spitemurl`, `-man-only-spitemurl`, `-csp`.
