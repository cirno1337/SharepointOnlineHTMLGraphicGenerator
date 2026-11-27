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
