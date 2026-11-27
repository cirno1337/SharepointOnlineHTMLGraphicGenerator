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
Exactly four GET shapes (lists, one list, its fields, its items with `$top`/`$select`/`$expand`), each matched by an anchored pattern; everything else (writes, `$batch`, `contextinfo`, sharing/role endpoints, traversal, absolute URLs) is refused. At most 8 expansions, attachments never selected, `$top` at most 51 (one extra row to detect truncation). Endpoint documentation status is in `docs/research/sharepoint-list-discovery.md` (the fields-collection GET and the `RootFolder` expansion were verified against a real list in M6-B, 2026-11-27).

## Permission draft (`browser-bridge-manifest.draft.json`, tested)
`permissions`: `activeTab`, `scripting`. `host_permissions`: `http://127.0.0.1/*`. `optional_host_permissions`: `https://*.sharepoint.com/*` (requested at click time). Not requested: cookies, webRequest, declarativeNetRequest, history, downloads, storage, tabs, nativeMessaging, identity, content scripts, externally_connectable, `<all_urls>`. National-cloud hosts would need a separate decision.

## Before M4 can be called done
1. Permission audit of the real manifest (no new permission may appear). 2. A reviewed injected function (single GET). 3. Companion wiring for the bridge channel (the HTTP side exists for CLI operations only). 4. Explicit approval for a read-only run against an authorized synthetic list.


## M6-B conclusions for the Browser Bridge (2026-11-27)
1. **Schema discovery works as same-origin relative GETs in an authenticated SharePoint tab:** yes, with the four existing allow-listed shapes (lists, list, fields, items), observed against a real list.
2. **A preview of at most 25 rows works the same way:** yes (three rows existed; paging beyond one page is unobserved, and the bridge never follows paging).
3. **Results can be minimized before they leave the page:** yes. The request selects only the chosen fields, people and lookups arrive as `{ Title }` only, and the in-tab function returns just parsed JSON; attachments are never selected. (The connector requests one extra row to detect truncation; the extra row is discarded in the connector and never stored.)
4. **Cookie or token extraction:** **not necessary and not done.** The browser attaches its own session to a same-origin `fetch`; no cookie, token, header, storage or HAR was read.
5. **Permission model (recommended, not yet proven with an extension):** `activeTab` plus `scripting`, used only after the user clicks the extension action in the SharePoint tab, plus a loopback host permission for the companion channel. The optional `https://*.sharepoint.com/*` host permission in the draft is **probably not needed** because the injected function only touches the active tab the user just clicked; keep it optional and request it only if a prototype shows `activeTab` is insufficient (for example after in-tab navigation). The draft manifest is unchanged until that prototype exists.
M4 stays `NOT_STARTED` for the extension: no manifest, injected function or companion channel for the bridge has been built or audited.
