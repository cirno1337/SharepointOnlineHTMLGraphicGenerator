# Browser Bridge security audit (M4)

Date: 2026-11-27. Scope: the unpacked development extension `browser-bridge-extension/`, the companion bridge routes, the broker, the Studio relay and the Data Sources "Edge session" workflow. Method: implementation, then a separate attacker-style pass (malicious localhost page, DNS rebinding, lookalike host, hostile titles/names/cells, second Studio page, replay, stolen code, port scanning, fake companion, restarts, navigation after grant, tenant switch, redirects, HTML/script in responses, oversize, prototype keys). **No tenant request was made. The extension was not installed in any browser.**

## Verdict
**`READY_FOR_CONTROLLED_EXTENSION_INSTALL`**, conditional on the user approving the exact manifest below. No `BLOCKED_SECURITY` finding is open. Not proven until the manual install test: items marked UNVERIFIED_IN_BROWSER.

## 1. Exact `manifest.json` (as built into `dist/`)
```json
{
  "manifest_version": 3,
  "name": "SharePoint HTML Studio Bridge (development build)",
  "version": "0.1.0",
  "description": "Design-time helper for SharePoint HTML Studio. After you click it on a SharePoint tab and enter a pairing code, Studio can read the list names, column definitions and (only after you confirm) up to 25 sample rows from that tab.",
  "minimum_chrome_version": "116",
  "permissions": ["activeTab", "scripting"],
  "host_permissions": ["http://127.0.0.1/*"],
  "action": { "default_title": "SharePoint HTML Studio Bridge", "default_popup": "popup.html" },
  "background": { "service_worker": "background.js", "type": "module" },
  "content_security_policy": { "extension_pages": "script-src 'self'; object-src 'none'; base-uri 'none'; connect-src http://127.0.0.1:*" }
}
```
The test `tests/bridge-manifest.test.ts` pins the key set, every value above and the absence of everything else.

## 2. Permission classification
| Item | Class | Why |
|---|---|---|
| `activeTab` | **REQUIRED** | Temporary access to the one tab the user clicked the extension on; no standing site access. |
| `scripting` | **REQUIRED** | `chrome.scripting.executeScript` of the single reader function, only after the user connected. |
| `host_permissions: http://127.0.0.1/*` | **REQUIRED** | The extension is the only party that talks to the companion; credentials omitted. Not a SharePoint host. |
| Optional SharePoint host permission (draft) | **REMOVED** | `activeTab` is expected to suffice; it was dropped from the draft, no standing `*.sharepoint.com` access exists. If a manual test shows `activeTab` is insufficient the work STOPS and the narrowest alternative is proposed (an optional, user-granted host permission for the one tenant host), never a broad one. |
| `cookies`, `webRequest`, `webRequestBlocking`, `declarativeNetRequest`, `storage`, `tabs`, `identity`, `management`, `bookmarks`, `history`, `downloads`, `nativeMessaging`, `<all_urls>`, `*.sharepoint.com` | **absent** (tested) | |

## 3. Other manifest surfaces
Service worker permissions: only the two permissions above (it holds no extra). CSP: `script-src 'self'; object-src 'none'; base-uri 'none'; connect-src http://127.0.0.1:*`. `web_accessible_resources`: none. `content_scripts`: none (injection only by `executeScript` on demand). `externally_connectable`: none. `commands`, `options_page`, `omnibox`, `devtools_page`, `side_panel`, `incognito` overrides: none. Storage usage: **none** (no `storage` permission; no `localStorage`/`sessionStorage`/IndexedDB/cookie access in extension code, scanned by test); all state is in the service worker's memory. Popup: no inline script or handler, text-only rendering (`textContent`), no remote resource.

## 4. Injected function and channel
Source: `browser-bridge-extension/src/injected.ts` (`readerMain`). One `fetch(path, { method: 'GET', credentials: 'same-origin', redirect: 'error', cache: 'no-store', headers: { Accept: 'application/json;odata=nometadata' } })` with a path validated by the shared allow-list in the service worker; runs in the ISOLATED world; self-contained (tested by running its source in an empty sandbox, and the built `dist` copy as well). It cannot choose method, URL, headers, body or code.
Loopback: extension service worker `fetch` POST to `http://127.0.0.1:<port>/v1/bridge/*` with `credentials: 'omit'`; Studio does the same from its own origin.

## 5. Data flow
- **Leaves the tab:** minimized JSON only (lists: title/id/count/hidden/template/root path; fields: normalization properties; items: requested columns, at most 25 rows, people as display name, lookups as display text and a has-id flag). No cookie, token, header, HTML, e-mail, login name, column-formatting JSON, attachment.
- **Enters Studio:** the same minimized, schema-validated JSON (validated in the tab, again by the companion, again by Studio).
- **Persisted:** schema and the user's field choices in the project (as before); sample rows nowhere (memory only); no pairing code, nonce, host or session anywhere; diagnostics carry operation/connector/duration/outcome/counts only.

## 6. Findings
| ID | Sev | Finding | Status |
|---|---|---|---|
| H1 | HIGH (fixed) | Two overlapping Studio requests could arrive out of order and the second was rejected as a replay. | `RelayTransport` serializes sign-and-send; test. |
| H2 | HIGH (fixed) | Studio's status was an unsigned GET, so the first signed request happened only at the first job and the 2 minute pairing window could pass before it. | Status is a signed request; it establishes the pairing; tests with a fake clock. |
| H3 | MEDIUM (fixed) | The job schema ignored unknown properties (a `method` or `headers` field would have been silently dropped, not refused). | `.strict()`; test with injected `method`/`headers`/`body`. |
| H4 | MEDIUM (fixed) | A taxonomy column was selected as a raw object. | Taxonomy is no longer selected; any non-person/lookup object becomes empty in the tab. |
| H5 | MEDIUM (fixed) | The fields collection was requested with `$top=1000` and rows with `$top=51`; M4 limits are 500 and 26 (25 transferred). | New limits, tests updated; a list with more than 500 fields is truncated (reported through the field count). |
| H6 | MEDIUM (fixed) | A session had no absolute end (F11). | Idle 30 min, absolute 2 h, Disconnect, 410 afterwards, companion exits; tests. |
| M1 | LOW (accepted) | Another installed extension can send requests to the companion; before pinning it can cost the companion a signature check each. | It cannot sign without the nonce; the first valid signer pins the origin. |
| M2 | LOW (accepted) | The shared nonce is valid for the whole session. | A same-user local process is out of scope (it can drive the browser anyway); mitigations: loopback, 2 hours, Disconnect. |
| M3 | LOW (accepted) | Studio's 3 s status poll counts as activity, so an open Studio page keeps the idle timer alive. | By design; the 2 h absolute limit still ends it; a closed page lets idle expire. |
| U1 | RESOLVED (2026-11-29) | `http://127.0.0.1/*` is expected to cover any port; a CORS fallback (exact extension origin echoed, preflight answered) exists in case it does not. | Five random companion ports worked in Edge. |
| U2 | OBSERVED (2026-11-29), see B1 | The MV3 service worker may be suspended during a long poll; the session would then end and the user reconnects (no data loss, nothing persisted). | Confirmed in Edge; now finding B1. |
| B1 | MEDIUM (fixed in M4.1, see below) | Edge suspends the service worker about 30 s after the last extension event; a pending long-poll `fetch` does not keep it alive. The in-memory session is lost, Studio keeps showing "Connected" for up to 45 s (`EXTENSION_SEEN_MS`) and the next job ends with "The request timed out." Nothing is read or exposed. | Workaround: start the reads right after connecting (all three finished in about 3 s). A fix (keep-alive without new permissions, or Studio detecting the lost worker sooner) needs a design and a new audit; not changed. |
| B2 | LOW (fixed in M4.1) | Studio's Edge status text says "2 hours maximum" even when the companion runs with `--session-hours 8`. | Text only; the companion enforces the chosen length. |
| U3 | PARTLY VERIFIED (2026-11-29) | `tab.url` availability and the `activeTab` grant lifetime when the popup closes (design assumes the grant persists for the tab until cross-origin navigation). If it does not, STOP: propose an optional host permission for the one tenant host. | `tab.url` and the grant worked after the popup closed for the seconds the reads took; a longer gap is untested (B1). |
| U4 | UNVERIFIED_IN_TENANT | Item shapes for URL, image, location, taxonomy, multi-value, date-only (still unobserved) and error bodies; the prototype transfers none of the object-valued types except people and lookups. | Unchanged from M6-B. |

## 7. Reviewed and sound (with tests)
Exact manifest; no write verb, digest, `contextinfo`, Graph, sharing, permission or identity endpoint anywhere in bridge code (static scan, source comments stripped); one request policy (a test fails if a second definition of the allow-list appears); GET-only injected reader; job strictness; origin pinning and signed answers (a fake companion cannot feed the extension); expiry, replay, operation, host and payload binding; size caps at every layer; no retry loops; hostile list content inert; exported HTML free of any bridge, extension, loopback or discovery vocabulary and byte-identical with or without data sources.

## 8. Developer install (only after approval of the manifest above)
Edge -> `edge://extensions` -> **Developer mode** -> **Load unpacked** -> `browser-bridge-extension/dist` (after `npm run bridge:build`). Then the manual test in `docs/testing/browser-bridge-test.md`.

## Approval
The user approved this exact manifest on 2026-11-27 for a controlled developer install of the unpacked build (`browser-bridge-extension/dist`). Approval covers the manifest only: no tenant operation beyond the read-only manual test in `docs/testing/browser-bridge-test.md`, no publishing, no wider permissions.

## Controlled real-browser validation (2026-11-29)
**M5-RB-10 PASS.** In Edge DevTools Network on the SharePoint tab the user observed GET requests only, in four path categories (lists collection, selected list metadata, fields, items), and no POST, PATCH, PUT, DELETE, MERGE, `contextinfo`, `$batch`, permission, sharing or role-assignment endpoint. The rebuilt manifest was unchanged and byte-identical to the approved build (`permissions: activeTab, scripting`; `host_permissions: http://127.0.0.1/*`; no cookies, history, webRequest, webRequestBlocking, storage, tabs, downloads, nativeMessaging, content scripts or SharePoint host permission). Sanitized case table: `docs/testing/browser-bridge-test.md`. Controlled M4 validation is closed with B1 (MEDIUM, availability) and B2 (LOW) open and U3 partly verified.

## M4.1 lifecycle hardening audit (2026-11-29)
Scope: B1 (MV3 worker suspension) and B2 (negotiated timing). Design and state table: `docs/architecture/browser-bridge-lifecycle.md`. The manifest is byte-identical to the approved one: no permission, host permission, storage, alarms, content script, `externally_connectable` or keep-alive was added.

**B1: FIXED (design C, explicit fast reconnect).** Liveness replaces the 45 s window. CONNECTED means a poll is held, a job is in progress, or the last contact is at most 3 s old. A closed poll connection marks the extension PAUSED at once. A job fails with `extension-paused` immediately, or within the 3 s pickup grace, never by a 30 s timeout. Recovery uses a companion-issued, single-use, short-lived resume salt (only while paused) and a reconnect code carrying a key derived from the pairing nonce. Each resumed worker gets a new epoch with its own key and request ids, and old-epoch traffic fails the MAC. Automatic resume is not possible under the approved manifest: there is no wake channel and no in-memory storage without `storage`. That option is documented for a future approval. **B2: FIXED.** Studio shows the companion's `idleMs`/`maxMs`. Error texts and labels no longer state fixed lengths.

Independent adversarial review of the implementation (a separate reviewer, read-only):

| ID | Sev | Finding | Status |
|---|---|---|---|
| R1 | BLOCKER | none | - |
| R2 | HIGH | none (checked: HMAC domain separation, the code never carries the nonce, the epoch key cannot sign Studio routes, old-epoch MACs fail, answers use the epoch key, origin and host pins unchanged, no persistence) | - |
| L-M1 | MEDIUM (fixed) | A reconnect code stayed usable after a false pause once the live worker polled again; a local holder of the code could take over a live session. | A resume is accepted only while paused; a verified current-epoch poll or deliver, Disconnect and session end clear the challenge; test "audit M1". |
| L-M2 | MEDIUM (fixed) | A job handed to a poll whose connection then closed, or held by the previous epoch, stayed pending until the 30 s timeout (stale Connected). | `dispatchLost` fails it with `extension-paused`; a new epoch fails an old dispatched job; test "audit M2". |
| L-L3 | LOW (fixed) | A request verified under an epoch replaced during its verification was still acted on. | Re-check after verify, `stale-epoch`. |
| L-L4 | LOW (fixed) | A poll whose socket closed during verification was held for 25 s. | Checked before `broker.poll`; paused at once. |
| L-L5 | LOW (fixed) | A failing resume attempt made a concurrent correct one report the code as used. | Concurrent attempt gets `resume-busy` ("try again"); the salt is restored only while still paused. |
| L-L6 | LOW (fixed) | The original pairing code after epoch 2 gave a misleading message. | Mapped to the "already used, use the reconnect code" text; test. |
| L-L7 | LOW (fixed) | Studio kept offering sample reads while PAUSED. | The read button is enabled only while CONNECTED (reads still fail fast otherwise). |
| L-L8 | LOW (fixed) | The resume challenge was not cleared on Disconnect or session end. | Cleared. |
| L-L9 | LOW (fixed) | A second connect in a connected worker could reset keys under the running loop. | Refused while connected; test. |
| R3 | LOW (accepted) | The reconnect code is shown in Studio and can be copied to the clipboard; a same-user local process could read it. | It is single use, bound to the pinned extension origin, expires with the pairing window and is refused while the extension is live. A same-user process is out of scope (M2). |
| U3 | PARTLY VERIFIED | `activeTab` across a worker restart. | Not needed by design C: every reconnect is a click on the action (a fresh grant) and the tab URL is re-validated before any request. |

Readiness before the retest: `READY_FOR_M4_1_CONTROLLED_RETEST`.

**Controlled Edge retest M4.1-RB-01 (2026-11-29): PASS** (all 14 success criteria; old-epoch rejection verified by automated tests only). B1 `RESOLVED_IN_CONTROLLED_EDGE_TEST`, B2 `RESOLVED`. New: UX1 LOW (manual reconnect is cumbersome; not a security or functional defect). Manifest unchanged throughout. M4.1: `CONTROLLED_VALIDATION_COMPLETE`.
