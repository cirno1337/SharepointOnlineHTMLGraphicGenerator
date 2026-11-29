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
