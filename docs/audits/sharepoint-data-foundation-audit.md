# SharePoint data foundation audit

Date: 2026-11-27. Scope: M0 to M2 (complete), M3 slice, M4 architecture, Data Explorer. Method: a separate adversarial pass after the implementation, reading the code as an attacker (hostile URLs, hostile schema files, hostile list content, a malicious local process, a rebinding web page) and as a user (wrong accounts, wrong tenants, denied access). No tenant operation was performed. Verification limits: the CLI for Microsoft 365 is **not installed** here and the Field REST reference could not be reached, so the CLI slice and REST property names are verified only against the documented commands and fake data.

**Recommendation: M0 to M2 can be used; M3 needs the real-CLI run (M6) before it is called done; M4 must not proceed to an extension until its permissions are audited and a read-only test is approved.**

## Findings and corrections
| ID | Sev | Finding | Correction |
|---|---|---|---|
| F1 | HIGH (fixed during implementation) | The first pairing design let any request, even an unsigned one, establish the pairing, so a garbage request inside the 2-minute window would have kept the pairing alive past expiry. | Only a correctly signed first request establishes it; test "a failed first request does not establish the pairing". |
| F2 | HIGH (fixed during implementation) | The first bridge URL guard was a deny-list regex (easy to miss a write endpoint). | Replaced by an allow-list of four anchored GET shapes; tests for writes, `$batch`, `contextinfo`, sharing/role endpoints, traversal, absolute URLs. |
| F3 | MEDIUM (fixed) | The schema-file executable-content regex matched benign titles such as "Condition = f(x)". | Event handlers are detected only inside a tag; regression test, real handlers still rejected. |
| F4 | MEDIUM (fixed) | Long text was flattened only when the column was flagged rich text; HTML in an unflagged note would be shown (escaped, not executed). | Any long-text value that looks like HTML is flattened to plain text; plain text with comparison signs is untouched. |
| F5 | MEDIUM (fixed) | `Integer` columns were mapped to the auto-counter type. | `Integer` maps to number (0 decimals); `Counter` stays counter. |
| F6 | MEDIUM (fixed) | A CLI item read denied after a successful schema read surfaced as a generic access error. | Mapped to `schema-loaded-sample-denied`. |
| F7 | MEDIUM (fixed) | The Windows `.cmd` refusal of arguments with `%` surfaced as an unknown error; a replayed companion request (after a Studio reload) gave no hint. | New classification and recovery hints. |
| F8 | MEDIUM (fixed) | The pairing code stayed in the input field after use; an identity change inside one session was silent. | The field is cleared after a successful connection; a changed masked identity needs a confirmation. |
| F9 | MEDIUM (fixed) | Dates carried no time-zone caveat. | `date-timezone` warning on date columns (UTC as returned; the site time zone is not applied). |
| F10 | MEDIUM (fixed) | No sanitized diagnostics existed. | `DiagnosticsLog` (typed events with no free-text fields), preview and copy button, scrubber, tests. |
| F11 | LOW (resolved in M4) | Companion sessions had no absolute lifetime. | Idle 30 min, absolute 2 h, explicit Disconnect, 410 afterwards (D-029, tests). |
| F12 | LOW (open) | Masked identities can collide (`a***@x.com`). | Acceptable for the confirmation prompt; do not use as proof of identity. |
| F13 | LOW (open) | `toLowerCase` comparisons and `<` string ordering are not locale-aware. | Documented in the transform module. |

## Reviewed and sound (with tests)
Exported HTML boundary (byte-identical exports with and without data sources; no connector, localhost, pairing or tenant vocabulary; source scan of exporter and runtime); no cookie/storage/header/token-cache access anywhere in connector code; `fetch` only in the Studio-side companion client, only to 127.0.0.1, `credentials: 'omit'`; companion binds loopback only, checks Host/Origin/HMAC/replay/expiry/size/host binding/allow-list; process runner has no shell string, no exec, strict Windows guard, timeout, output cap, cancellation; CLI vocabulary has no login/logout/request/write command; URL parser never throws and never resolves against an unvalidated base; samples are memory only; people reduced to display names; schema file and project contain no rows or identities; existing Excel, Live Excel and static exports unchanged (all earlier tests pass).

## Unresolved risks (need tenant evidence or approval)
1. Real CLI output shapes (person/lookup expansion, exit codes) and a real-run acceptance of M3. 2. REST `Field` property names and the GET form of the fields collection and the `RootFolder` expansion (bridge request plan). 3. The extension itself: manifest audit, injected function review, companion wiring for the bridge channel. 4. Date-only values and time zones. 5. National-cloud hosts. 6. List LiveData: unobserved; provider disabled.

## Tenant actions that still need approval
M6 read-only discovery on an authorized synthetic list (stop and ask if none exists); anything that creates lists/columns/data, changes permissions, generates a page from list LiveData or creates sharing links; installing an extension.


## M6-B review (2026-11-27)
Method: adversarial pass after the real read-only REST verification and the corrections. No further tenant request.

| ID | Sev | Finding | Correction |
|---|---|---|---|
| G1 | MEDIUM (fixed) | Calculated columns report `OutputType` (a number), not `ResultType`; relying on the schema XML alone would fail if it were absent. | `OutputType` fallback; tests. |
| G2 | MEDIUM (fixed) | Decimals and percentage are not properties; they were ignored. | Read from the schema XML and `ShowAsPercentage`; tests. |
| G3 | MEDIUM (fixed) | `ComplianceAssetId` and the `_ColorHex0`/`_ColorTag0`/`_Emoji0` helper columns would have been offered as normal columns. | General rule for read-only base columns plus the helper pattern; tests. |
| G4 | MEDIUM (fixed) | A long `SchemaXml` would have dropped the whole field (and with it part of the schema). | Truncated instead of failing; test. |
| G5 | HIGH-risk class, none found, hardened | Absolute-URL substitution and path traversal in the in-tab executor input. | `toSameOriginPath` accepts only a validated site path plus an allow-listed plan path and returns a path, never a host; tests for absolute and protocol-relative URLs, dot segments, encoded dots/slashes, backslashes, queries, fragments. |
| G6 | LOW (open) | The connector asks for one extra row (26) to detect truncation; the user-visible limit is 25. | The extra row is dropped before it reaches Studio; consider a "truncation unknown" mode that requests exactly 25. |
| G7 | LOW (open) | Non-null lookup, number, URL, currency and multi-value item shapes, date-only columns and error bodies were not observable in this list. | Remain UNVERIFIED_IN_TENANT. |

Reviewed and sound: people reduced to `{ Title }` by the request itself and again by the normalizer (no e-mail, login or claims in the observed data or the fixtures); empty lookups absent and handled; column-formatting JSON never read; samples memory only; no raw response, name, id, host or value in Git; exported HTML boundary tests unchanged and passing; the allow-list was not widened.
