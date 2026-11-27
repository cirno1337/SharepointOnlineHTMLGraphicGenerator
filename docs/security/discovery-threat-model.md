# Discovery threat model (design-time connectors)

Scope: URL parsing, schema/sample discovery, the local companion, the CLI connector, the Browser Bridge design and the Data Explorer. Assets: the user's delegated access, tenant identifiers, schema and (memory-only) sample rows, the pairing secret. Principles: read-only, current user's access only, no credential ever read or stored, minimum data, exported HTML never connects.

| # | Threat | Mitigation | Evidence | Residual risk |
|---|---|---|---|---|
| D1 | Cookie, token or header theft | No connector reads cookies, storage, headers or token caches; the CLI keeps its own cache; Studio never signs in; the bridge manifest has no cookies/webRequest/storage/tabs/history (see docs/security/browser-bridge-threat-model.md) | `tests/data-boundary.test.ts` (source scan, manifest) | A compromised browser or CLI is out of scope |
| D2 | Unauthenticated localhost endpoint | Companion binds 127.0.0.1; HMAC over every request with the pairing nonce; pairing expiry (2 min), monotonic ids (replay), request expiry (30 s), exact Origin and Host, 16 KB limit, SharePoint host binding, allow-listed operations | `tests/data-companion.test.ts`, `tests/data-bridge.test.ts` | Any local process that sees the printed pairing code within 2 minutes can pair first; the code is shown only in the user's terminal and field and the field is cleared after use |
| D3 | DNS rebinding / cross-site calls | Host header must be 127.0.0.1 or localhost with a port; Origin must equal the paired Studio origin; preflight only for that origin | companion tests | |
| D4 | Replay or tampering | Monotonic request ids, payload hash in the MAC, failed first request does not establish the pairing | bridge tests | Session lasts until the companion exits (30 idle minutes) |
| D5 | Command injection | Closed `CliOperation` union, strict validators, canonical site URL from the parsed target, argument arrays, no shell except the Windows `.cmd` shim guarded by a metacharacter-free pattern, no free-form command | `tests/data-cli.test.ts` | Windows refuses legitimate arguments with `%` (documented) |
| D6 | Wrong tenant / identity switch | Host binding per request; `tenant-mismatch` in the parser; masked identity shown; confirmation on identity change and on connector switch | tests | Masked identity can collide (`a***@x.com`) |
| D7 | Sample data persistence or leakage | Samples memory only, 50 rows max, selected fields only, discarded on clear/remove; project and schema file have no rows; reports/diagnostics have no values; byte-identical export | `data-core`, `data-integration`, `data.spec.ts` | Browser memory and screenshots |
| D8 | Person data exposure | Display names only; no e-mail/login/avatar; schema file rejects e-mail addresses | tests | A display name is still personal data |
| D9 | Malicious list or field content | Plain-text rendering (React escaping), rich text and HTML-looking long text flattened, only https URLs kept, no formula/column-format interpretation, hostile internal names dropped | tests | |
| D10 | Malicious schema file | Zod, size/nesting limits, prototype keys, executable/token/sharing/e-mail content rejected, version check | `data-core`, `data-audit` | |
| D11 | URL confusion (lookalike hosts, credentials, schemes, traversal, "Invalid base URL") | Strict host pattern, no relative resolution against an unvalidated base, typed errors, no navigation | `tests/data-url.test.ts` | National-cloud/other host patterns need review |
| D12 | Error disguise (403 shown as not found) | Distinct error codes; denied wins over not-found | tests | Real CLI/REST wording unverified until M6 |
| D13 | Logging identifiers | Diagnostics have no field for names/values; stderr sanitised; final scrub | `data-diagnostics` | |
| D14 | Exported page reaching SharePoint | No connector code or data in export; list LiveData provider disabled; validator unchanged | boundary tests | |
| D15 | Over-broad extension permissions | Draft limited to activeTab, scripting, loopback, optional SharePoint host; no shipped extension | manifest test | Real manifest audit pending (M4) |
| D16 | Using author/admin access as proof for users | Connectors run as whoever is signed in; docs and UI say so; LD-07 showed the host evaluates the viewer's own access (Excel) | docs | Studio cannot enforce SharePoint permissions |


## M5 additions (data-bound components)
| # | Threat | Control | Test |
|---|---|---|---|
| E1 | Preview rows exported by accident | Exporter has no preview context; design-preview and live block export; snapshot is the only mode | `tests/data-components.test.ts`, e2e |
| E2 | Rows beyond what the user sees embedded in a snapshot | Rows filtered before embedding, selected fields only, 25 rows, stale detection | same |
| E3 | List values interpreted as HTML or links | Escaped text only; values capped at 500 characters | hostile-values test, axe |
| E4 | Project file leaks business data | No rows persisted except a confirmed snapshot; Save warns | e2e save checks |
