# Browser Bridge threat model (M4)

Assets: the user's SharePoint session in the tab (never touched by us), list schema and sample values (confidential business data), the tenant, the pairing secret.
Trust boundaries: SharePoint tab content (untrusted data) | extension | loopback companion | Studio page | other local web pages, extensions and processes.
Out of scope: malware running as the same OS user (it can read the nonce from memory or the terminal and drive the browser anyway), a compromised browser, a compromised SharePoint tenant.

| # | Threat | Control | Test |
|---|---|---|---|
| B1 | Malicious web page on localhost or elsewhere calls the companion | Exact `Origin` allow-list (Studio origin / pinned extension origin), HMAC with the nonce, loopback peer check, JSON content type | `bridge-companion` (wrong origin, no origin, Studio vs extension routes) |
| B2 | DNS rebinding | `Host` header must be `127.0.0.1:<port>` or `localhost:<port>`; loopback peer check | `bridge-companion` (rebinding) |
| B3 | Lookalike or wrong SharePoint host/tab | Existing URL parser (https only, one-label SharePoint host, no credentials, no lookalike) plus exact match with the host in the pairing code; checked at connect and before every job | `bridge-flow` (6 hostile tab URLs, navigation after grant) |
| B4 | Another Studio / another page uses the pairing | Monotonic request ids; one Studio page per pairing; second page gets `replay` | `bridge-flow`, `bridge-companion` |
| B5 | Replay or stolen request | Request id must increase, 30 s expiry, payload hash, per-role counters; pairing needs a correctly signed first request within 2 minutes | `bridge-companion` |
| B6 | Stolen pairing code | Valid 2 minutes to establish, then only usable with the pinned origins; session max 2 h; shown in a terminal only | residual: same-user local process (out of scope) |
| B7 | Port scanning / fake companion | Companion answers 403/404 without detail; the extension verifies every answer's HMAC, so a fake companion cannot give it work | `bridge-flow` (fake companion) |
| B8 | Arbitrary request through the bridge (write, `$batch`, `contextinfo`, absolute URL, traversal, other host) | One allow-list of four anchored GET shapes bound to the operation; strict job schema (no method/headers/body/code); `toSameOriginPath`; the injected function takes a path only and sanity-checks it | `bridge-broker`, `bridge-companion` (9 hostile jobs), `bridge-injected`, `bridge-manifest` (static rules) |
| B9 | Hostile list titles, column names, cells (HTML/script, huge strings, prototype keys) | Minimized in the tab, re-validated by the companion and Studio, rendered as text only, caps | `bridge-injected` |
| B10 | Oversized responses | Content-length and text caps (5 MB), minimized cap (1 MB), per-collection caps, 16 KB control messages | `bridge-injected`, `bridge-companion`, `bridge-flow` |
| B11 | Data leaving the tab beyond need | In-tab minimization, requested columns only, 25 rows, people/lookups reduced to display text | `bridge-injected`, `bridge-flow` (leak scan) |
| B12 | Identity inference or credential access | No cookie/storage/header/token API, no `tabs`/`identity`/`cookies` permission, no current-user endpoint in the allow-list; masked host only | `bridge-manifest`, `data-boundary` |
| B13 | Data surviving the session | Nothing persisted (no storage permission); samples in Studio memory only; session ends after 30 idle min / 2 h / Disconnect | `bridge-flow`, e2e |
| B14 | Bridge or data in exported HTML | Exporter imports nothing from connectors/bridge; byte-identical export with and without sources | `bridge-manifest`, `data-boundary`, e2e |
| B15 | Page scripts tampering with the injected reader | Runs in the ISOLATED world (own `fetch`); result returned as a string and validated | design; manual check |
| B16 | Another extension talks to the companion | Needs the nonce; the first valid signer pins the origin; others get 403 | `bridge-companion` |
| B17 | Navigation or tenant switch after the grant | `activeTab` is revoked on cross-origin navigation; URL re-checked per job; mismatch -> `tab-mismatch`, no read | `bridge-flow` |
