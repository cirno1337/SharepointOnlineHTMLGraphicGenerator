# Browser Bridge (architecture; not shipped)

Status: protocol, request allow-list, connector and mock transport are implemented and tested in `src/core/bridge` and `src/core/connectors/bridge`. **No extension exists, none is installable and no tenant was used.** M4 is not complete until the permission set is audited and a real read-only test is explicitly approved.

## Flow
```
SharePoint tab (user opened it, user clicks the extension action)
   | same-origin GET only, allow-listed relative URLs, existing browser session
   v
Bridge (MV3 service worker + one-off injected function via chrome.scripting)
   | sanitized JSON only (schema / <= 50 rows), signed with the pairing nonce
   v
Studio on http://localhost:<port>   (via the local companion, never an open endpoint)
```
Page-context code is limited to a single function that performs the GET and returns parsed JSON. The bridge never reads cookies, storage, headers or page HTML, never forwards a token, never scans tabs and never persists anything.

## Pairing and request security (`src/core/bridge/protocol.ts`)
Challenge: random 128-bit pairing id, 256-bit nonce, expiry <= 2 minutes, requested SharePoint host, localhost origin, allowed operations (`schema`, `preview`). The bridge shows host, candidate list, operations and destination; the user confirms. Each request: pairing id, monotonic request id, expiry (<= 30 s), operation, host, origin, SHA-256 of the payload and an HMAC-SHA-256 over those fields keyed by the nonce. Rejected: unknown or expired pairing, replay or non-increasing id, expired or far-future request, bad MAC, tampered payload, wrong origin, changed SharePoint host, operation outside the pairing, payload over 2 MB. A failed first request does not establish the pairing. Tests: `tests/data-bridge.test.ts`.

## Request plan (`restPlan`, `assertReadOnlyRelativeGet`)
Exactly four GET shapes (lists, one list, its fields, its items with `$top`/`$select`/`$expand`), each matched by an anchored pattern; everything else (writes, `$batch`, `contextinfo`, sharing/role endpoints, traversal, absolute URLs) is refused. At most 8 expansions, attachments never selected, `$top` at most 51 (one extra row to detect truncation). Endpoint documentation status is in `docs/research/sharepoint-list-discovery.md` (the GET form of the fields collection and the `RootFolder` expansion are **UNVERIFIED** until M6).

## Permission draft (`browser-bridge-manifest.draft.json`, tested)
`permissions`: `activeTab`, `scripting`. `host_permissions`: `http://127.0.0.1/*`. `optional_host_permissions`: `https://*.sharepoint.com/*` (requested at click time). Not requested: cookies, webRequest, declarativeNetRequest, history, downloads, storage, tabs, nativeMessaging, identity, content scripts, externally_connectable, `<all_urls>`. National-cloud hosts would need a separate decision.

## Before M4 can be called done
1. Permission audit of the real manifest (no new permission may appear). 2. A reviewed injected function (single GET). 3. Companion wiring for the bridge channel (the HTTP side exists for CLI operations only). 4. Explicit approval for a read-only run against an authorized synthetic list.
