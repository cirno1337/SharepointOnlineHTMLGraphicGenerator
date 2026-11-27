# SharePoint HTML Studio Bridge (development extension)

A Manifest V3 extension for Edge/Chromium. **Design time only**: after you click it on a SharePoint tab and enter a pairing code, SharePoint HTML Studio can read list names, column definitions and (only after you confirm in Studio) up to 25 sample rows from *that tab*, with *your* existing access, read-only. Nothing it reads can enter an exported HTML page.

Status: **unpacked development build, not published, not installed by Claude.** Install it yourself only after approving the exact manifest (`docs/audits/browser-bridge-security-audit.md`).

## Build
```powershell
npm run bridge:build        # writes browser-bridge-extension/dist (manifest.json, popup.html/css, popup.js, background.js, shared-*.js)
npm run bridge:typecheck
npm run bridge:lint
npm run bridge:test
```

## Install (developer mode, after approval)
1. Edge: open `edge://extensions`, turn on **Developer mode**.
2. **Load unpacked** and choose the `browser-bridge-extension/dist` folder.
3. Do not pin or grant anything else: the extension asks for no site access.

## Use (manual test)
1. Start Studio (`npm run dev`). Note its origin, for example `http://localhost:5173`.
2. Start the companion with that origin: `npm run companion -- --host <tenant>.sharepoint.com --origin http://localhost:5173`. It prints a pairing code valid for 2 minutes.
3. In Studio: Data sources -> Add a SharePoint list -> paste the list URL -> Connection method **Edge session** -> paste the code -> **Pair with companion**.
4. In the SharePoint tab (same tenant): click the extension, paste the **same code**, click **Connect current tab**.
5. In Studio: **Load lists**, choose the list, **Load schema** (schema only), then optionally **Read 25 sample rows** and confirm.
6. **Disconnect** in Studio or the popup. The session also ends after 30 idle minutes or 2 hours.

## What is in here
| File | Role |
|---|---|
| `public/manifest.json` | Exact permission set: `activeTab`, `scripting`, `http://127.0.0.1/*`. Nothing else. |
| `src/injected.ts` | The single function injected into the tab: one same-origin GET, minimization inside the tab. |
| `src/bridgeSession.ts` | In-memory session, tab check, job loop, signing and verification. |
| `src/background.ts`, `src/popup.ts` | Wiring and the popup (text only, no inline script). |

Shared policy code (one copy, bundled from `src/core/bridge`): the read-only request allow-list, job and result schemas, the pairing protocol and the URL parser.
