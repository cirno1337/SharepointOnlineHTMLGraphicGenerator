# SharePoint List LiveData experiments (L1 ledger)

Tenant `tenant-A`, list `SYNTHETIC_LIST_A`, browser Microsoft Edge driven through the Claude browser extension in the author's own signed-in session. Pages are new files in Site Pages named `sphs-lab-l1-*.html` (plus the Copilot control page). Variants are built inside the browser from the stored bytes of the control page; no tenant identifier or value is written to disk or Git. Nothing was deleted, overwritten, renamed, or written to the list. Read-only REST calls: Site Pages file names and sizes, the control page's stored bytes.

| ID | Date | MS-documented | Tenant-observed | Control | Single variable | Expected | Actual | Class | Security implications | Next |
|---|---|---|---|---|---|---|---|---|---|---|
| L1-01 | 2026-11-29 | list live data supported; contract not documented | yes | n/a | Copilot-created page from the list | live values | KPI 23, status KPIs, table, Loaded time, Refresh; "Share linked content" card (view-only links) approved by the user; Copilot reported the live-data view link could not be created | TENANT_OBSERVED_ONCE | Copilot offers a sharing mutation by default; viewers need direct list access | verify list sharing state read-only if needed |
| L1-02 | 2026-11-29 | no | yes | L1-01 | uploaded byte-identical copy (`sphs-lab-l1-copy.html`) | UNKNOWN | same KPIs and table | TENANT_OBSERVED_ONCE (PASS) | any page author who knows the list's site and id can reference it | reproduce once |
| L1-03 | 2026-11-29 | no | yes | L1-02 | `render()` replaced by a shape probe (`sphs-lab-l1-probe.html`) | UNKNOWN | 1 result key = `spItemUrl`; props `spItemUrl, format, content`; `format: rows`; content JSON `{headers, rows}`; 78 internal-name headers incl. system and person fields; 23 positional string rows; no metadata or error | TENANT_OBSERVED_ONCE | **whole-list delivery of 78 fields incl. hidden/system/person: STOP condition** | user decision |
| L1-04 | pending | | | L1-02 | remove `ms-sp-authoring-source` only | | | | | after decision |
| L1-05 | pending | | | L1-02 | remove the manifest script only | | | | | after decision |
| L1-06.. | pending | | | L1-02 | remove one manifest property at a time (`kind`, `label`, `listId`, `webUrl`, `spItemUrl`) | | | | | only if L1-05 shows the manifest is causal |
| L1-CSP | pending | | | L1-02 | insert Studio Interactive Safe CSP meta only | | | | | after decision |
| L1-EDIT | pending | | | L1-01 | open Edit mode once, discard | | | | | after decision |

## Prepared, NOT executed (need separate approval)
**L1-PERM (permission isolation).** Page access yes, list access no, with the non-admin TEST_VIEWER account used for LD-07. Expected invariant: the viewer receives no list data (error or empty result) and nothing from the author's session. Needs a permission change on the list or page: separate approval. Also check item-level permissions (an item the viewer cannot read must not be delivered).
**L1-FRESHNESS.** Author changes one synthetic value; viewer clicks Refresh without reloading; record old/new value and delay; restore only if approved. Writes list data: separate approval.
**L1-VOLUME.** A synthetic list with more than 100, 500 and 5,000 items (or a larger existing synthetic list) to find any row cap and the content size; needs a list change or a new list: separate approval.
**L1-PERSON.** A probe that reports whether person cells contain `@` (count only), to classify the personal-data exposure; one more new page, no list change.
