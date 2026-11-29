# Browser Bridge test plan

## Automated (no tenant, no installed extension)
Commands: `npm run bridge:typecheck`, `npm run bridge:lint`, `npm run bridge:test`, `npm run bridge:build`, plus the normal `npm run typecheck|lint|test|build` and `npx playwright test --project=bridge --project=data`.

| File | Covers |
|---|---|
| `tests/bridge-manifest.test.ts` | Exact manifest and absent keys/permissions, CSP, popup page, build output equals manifest, static rules (no write verbs, digest, contextinfo, Graph, sharing, identity, cookies, storage), GET-only injected reader, only loopback POSTs, only the intended chrome APIs, single allow-list definition, exported-HTML boundary |
| `tests/bridge-injected.test.ts` | The real injected function in an empty sandbox (and the built copy): self-contained, one GET with fixed options, unsafe paths refused, minimization of lists/fields/items, person and lookup reduction, 25 rows with the 26th discarded, hostile cells and prototype keys, HTTP/network/JSON/oversize failures |
| `tests/bridge-broker.test.ts` | Job validation (four shapes, op-to-shape binding, strict schema, site path), result validation and caps, pairing code parsing, broker queue, busy, timeout, idle 30 min, absolute 2 h, disconnect |
| `tests/bridge-companion.test.ts` | Raw HTTP: origins (Studio, extension, wrong, uppercase, other schemes, second extension), bad MAC, wrong host, expiry, operation mismatch, tampering, replay, expired pairing, size limits, rebinding Host header, unknown routes, hostile jobs, 410 after disconnect |
| `tests/bridge-flow.test.ts` | Real companion + real injected function + Studio relay and `BridgeConnector`: full read, no extension, wrong/lookalike tabs (no injection), navigation after grant, 401/403/404/malformed/oversize/network, sample denied after schema, disconnect from both sides, lifetimes with a fake clock, serialization and second page, fake companion, companion failure ends the loop, expired pairing |
| `e2e/bridge.spec.ts` | Real browser against a real companion with a Node-side fake extension: pairing and countdown, connect, list, schema only, cancel vs confirm preview, 25 rows memory only, save without rows, byte-identical export, diagnostics without secrets, Disconnect, failure states |

Fixtures are synthetic (`contoso.sharepoint.com`, `fabrikam.sharepoint.com`, fake GUIDs).

## Controlled manual test (needs approval of the manifest and an authorized list)
Prerequisites: manifest approved; `npm run bridge:build`; Studio running; an authorized test list; the AUTHOR (or another authorized) signed-in SharePoint tab.
1. Load the unpacked `dist` (see the README). Confirm `edge://extensions` shows only "Read and change... " **no site access** and the permissions "Access the page you are on when clicked" style entries.
2. Companion + Studio + popup pairing as in the extension README. Verify the popup shows the masked host, "SharePoint Online", the requested operations, Cancel and Connect current tab (no auto-connect).
3. Negative checks: another site's tab (message "This tab does not match the SharePoint site requested by Studio."), a non-SharePoint tab, a wrong code, a code after 2 minutes.
4. Load lists, load schema (counts shown), confirm the preview panel, read 25 rows, Disconnect; confirm the companion exits.
5. Open the extension service worker console and the Network panel: only `127.0.0.1` POSTs from the service worker; in the SharePoint tab only GET requests to `/_api/web/lists...` shaped as the allow-list (no write verb, no `contextinfo`, no `$batch`).
6. Record: U1 (port coverage), U2 (service worker suspension during a poll), U3 (activeTab lifetime). If U3 fails, STOP and propose the narrowest alternative.
Record only sanitized results (no host, ids, names, values) in `docs/research/sharepoint-list-discovery.md`.

## Controlled real-browser run (2026-11-29)
Edge on Windows, the approved unpacked `dist` (byte-identical to the build approved on 2026-11-27: same SHA-256 for all 6 files), Studio dev server on `http://localhost:5173/`, companion with `--pairing-minutes 10 --session-hours 8`, one approved test list on the user's test site. Read-only; no write, permission or sharing change. Sanitized: no host, site, list name, id or value is recorded here.

| Case | Result | Evidence |
|---|---|---|
| M5-RB-01 connect | PASS | Popup "Connect current tab"; Studio showed the masked host. |
| M5-RB-02 load lists | PASS | 107 lists found. |
| M5-RB-03 load schema | PASS | 89 fields discovered, 12 visible, 77 hidden/system; "Schema only: no rows were read." |
| M5-RB-04 preview consent | PASS | The confirmation (up to 25 records, the columns, memory only) appeared before any item request; the user approved it in advance in chat and Claude confirmed it in Studio. |
| M5-RB-05 preview | PASS | 23 rows read into memory only (`$top=26`, list has fewer than 25 items). |
| M5-RB-10 GET-only boundary | **PASS** | Observed by the user in Edge DevTools Network on the SharePoint tab (recording on, Preserve log on, filter cleared, type All). A: every request GET. B: four path categories: lists collection, selected list metadata, fields (`$top=500`), items (`$top=26`, `$select`/`$expand` for the person columns). C: no POST, PATCH, PUT, DELETE, MERGE, `contextinfo`, `$batch`, permission, sharing or role-assignment endpoint. The user reported methods and path categories only (no headers, cookies, payloads, HAR, full URLs or tenant identifiers). |
| Disconnect | PASS | Studio: "Disconnected. The companion ended the session..."; the companion printed "Session ended (disconnected). Companion stopped." and exited 0. |

Note for reruns: the `_api` text filter showed nothing in this Edge build (the Name column shows only the last path segment); clear the filter and look at the four requests instead.

### U1 to U3 (this run)
- **U1 (loopback port coverage): RESOLVED.** `http://127.0.0.1/*` reached five different random companion ports.
- **U2 (service worker suspension): OBSERVED, finding B1.** About 30 s after "Connect current tab" with no extension event, Edge suspended the service worker (`edge://extensions` showed "service worker (Inactive)"). The in-memory session was gone, Studio still showed "Connected" for up to 45 s (`EXTENSION_SEEN_MS`), and Load lists ended with "The request timed out." (twice). Nothing was read and nothing leaked. When the three reads were started within seconds of connecting they all completed in about 3 s (each `scripting.executeScript` call keeps the worker alive).
- **U3 (`activeTab` lifetime): PARTLY VERIFIED.** The grant survived the popup closing for the seconds the reads took; a longer gap could not be tested because of U2.

Not checked in this run: the service worker console (the `127.0.0.1` POSTs from the worker).

### Earlier observations (2026-11-27, reported by the user, not recorded at the time)
The user reported these from the first real-browser M5 run; they were not written down that day and were not re-observed on 2026-11-29: Data Table showed 23 rows; Data KPI showed 17 with "based on a sample of 23 rows"; Data Cards showed 12 cards; the saved project contained no sample rows; reopening required reconnect, and reconnect restored Table/KPI/Cards without recreating them; Disconnect expired the preview data; design-preview export was blocked.

## M4.1 automated lifecycle tests
`tests/bridge-lifecycle.test.ts` (14 tests) and two e2e tests in `e2e/bridge.spec.ts`. A worker is "terminated" by destroying its in-flight requests and dropping its memory (`killableFetch` in `tests/bridgeHarness.ts`). This **simulates** the event; it does not prove that Edge behaves this way. Covered: an active worker completes an operation; a terminated worker shows PAUSED at once (poll connection closed) or after the 3 s grace (silent stop); a read fails fast with `extension-paused` (under 1 s, no 30 s timeout); the companion session survives; a reconnect code starts epoch 2 and reads continue without re-pairing; no reconnect code while live or before the first connect; old-epoch traffic rejected (`bad-mac`); a used, replaced, expired or forged code and another extension origin are refused; two workers racing with one code, only one wins; the original pairing code is refused after a worker restart (message points to the reconnect code); wrong tenant or lookalike tab on wake refused before any request (code not consumed); navigation after the reconnect refused per job; idle, maximum-length and Disconnect end any resume; negotiated timing 2 h default, 8 h chosen (unit and e2e); the manifest has no new permission, host permission, storage or wake surface. The e2e test also runs axe on the PAUSED/RECONNECTING controls and checks the copy button.

## M4.1-RB-01: controlled Edge retest (prepared, NOT executed; needs approval)
Not a content test: only the list names and one schema read of the approved test list. Read-only.
Prerequisite: the extension code changed (manifest byte-identical), so the unpacked build must be reloaded: `npm run bridge:build`, then `edge://extensions` and **Reload** on "SharePoint HTML Studio Bridge (development build)". Confirm that the permissions shown did not change.
1. Fresh companion (`--pairing-minutes 10 --session-hours 8`), pair Studio, open the test list tab, click the extension, paste the code, **Connect current tab**.
2. Immediately **Load lists**: expect "N lists found".
3. Wait 45 to 60 s doing nothing. If possible, check `edge://extensions` for "service worker (Inactive)".
4. Without opening the popup, look at Studio's Edge status, then click **Load schema**.
5. Record one of: `AUTO_RESUMED` (not expected with this design), `PAUSED_AND_FAST_RECONNECT` (target: Studio shows "Edge paused the SharePoint connection..." within about 3 s and the click fails at once with that text), `TIMEOUT` (unacceptable: "The request timed out." or a wait of 30 s), `ERROR` (anything else; note the text).
6. If PAUSED: **Create reconnect code**, **Copy reconnect code**, click the extension on the same tab, paste, **Connect current tab**. Expect CONNECTED within about 3 s, then **Load schema** works without a new companion or pairing.
7. Repeat steps 3 to 6 after about 2 minutes and about 5 minutes in the same companion session.
8. Negative check (optional): paste the reconnect code a second time in the popup; expect "This reconnect code is not valid (already used or replaced)...".
9. **Disconnect**; the companion exits.
Record only the outcomes above and the timings (no host, site, list or values).

### M4.1-RB-01 result (2026-11-29, executed with approval): PASS
Edge on Windows, reloaded unpacked build of `2a93679` (manifest byte-identical), Studio dev server, fresh companion with `--pairing-minutes 10 --session-hours 8`, the approved test list tab. Reads: list names once, schema four times. No sample rows, no write. Studio was driven by Claude from its own browser pane; the user only clicked the extension and pasted codes. Times are approximate (Studio status poll every 3 s).

| Step | Result | Observation |
|---|---|---|
| 01A immediate control | PASS | Load lists right after Connect: about 1.6 s. |
| 01B worker suspension | PASS | Studio went CONNECTED to PAUSED about 30 s after the last operation, every cycle (4 of 4), consistent with Edge's documented 30 s idle termination; the old 45 s stale window is gone. The `edge://extensions` worker state was not reported this time. |
| 01C fast failure | FAST_FAIL_PASS | Load schema while PAUSED failed in 0.05 to 0.12 s with "Edge paused the SharePoint connection. Click the extension on the SharePoint tab to reconnect." No timeout. |
| 01D reconnect | PASS | Create reconnect code, extension icon on the same tab, paste, Connect current tab: back to CONNECTED within one status poll; no companion restart, no new pairing. |
| 01E post-reconnect | PASS | Load schema about 0.5 s; same counts as before (89 / 12 / 77); no stale-epoch, replay or counter error. |
| 01F 2 minutes | PASS | PAUSED, fast failure 0.05 s, reconnect, Load schema 0.5 s. |
| 01G 5 minutes | PASS | PAUSED, fast failure 0.12 s, reconnect, Load schema 0.5 s (fourth worker epoch). |
| 01H B2 | PASS | Status text: "idle timeout 30 minutes, 8 hours maximum". |
| 01I Disconnect | PASS | Studio DISCONNECTED; companion printed "Session ended (disconnected). Companion stopped." and exited 0; its port closed, so no code can be used any more. |

Epochs: four workers in one companion session (pairing plus three reconnects), each with a fresh code; no epoch or replay error appeared. Rejection of old-epoch traffic was not attempted in Edge (it would need a second connect from a live worker); it is covered by the automated tests only.
UX issue (not a functional failure), **UX1 LOW**: each reconnect needs the user to copy a code from Studio, click the extension and paste it (here the codes were relayed through chat, and one reconnect happened about 9 minutes into the 10 minute code lifetime). Removing the step needs automatic resume, which needs new permissions (see `docs/architecture/browser-bridge-lifecycle.md`).
