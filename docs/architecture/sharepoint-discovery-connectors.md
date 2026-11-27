# SharePoint discovery connectors

All connectors implement `SharePointDiscoveryConnector` (`src/core/connectors/types.ts`): `probe`, `connect`, `resolveUrl`, `listLists`, `getListSchema`, `previewItems`, `disconnect`. They are **read-only** and run with the **current user's delegated access**. Failures use distinct codes (`ConnectorErrorCode`); a 403 is never reported as "not found".

| Connector | Status | Security mode | Where it runs |
|---|---|---|---|
| Browser Bridge | architecture, protocol, request allow-list and mock only; no extension shipped | same-origin browser session | extension in the user's SharePoint tab |
| CLI for Microsoft 365 | vertical slice, tested against a fake runner; not yet run against a real CLI in this environment | delegated CLI session | local companion process |
| Schema import | working | offline | Studio |

## Priority and identity
`planConnectorSwitch` (`src/core/connectors/select.ts`): Browser Bridge, then CLI, then schema import. Changing between authenticated connectors with a different (or unknown) masked identity requires explicit confirmation with the prompt "<Connector> is unavailable. Continue using ... signed in as a***@example.com?". The panel also asks for confirmation if the same CLI session suddenly reports a different identity. Identity is displayed masked only and never stored.

## Local companion (`companion/`)
- Node, no dependency beyond the repository's own code. `npm run companion -- --host tenant.sharepoint.com` binds **127.0.0.1** on a random port (never 0.0.0.0), prints a pairing code valid for 2 minutes, exits on Ctrl+C or after 30 idle minutes. No elevated rights, no firewall rule, no credential storage.
- Endpoints: `GET /health` (no detail) and `POST /v1/op`. Every operation request carries: pairing id, monotonic request id, expiry (at most 30 s), operation class, target SharePoint host, origin, payload hash and an HMAC over those fields keyed by the pairing nonce (`src/core/bridge/protocol.ts`). The server also checks loopback peer, exact `Host` header (DNS rebinding), exact `Origin`, content type, a 16 KB body limit, re-validates the operation with the allow-list and requires the operation's SharePoint host to equal the pairing host. Replays, expired pairings, wrong origin/host and operations outside the pairing are rejected before anything runs. Only a correctly signed first request establishes the pairing.
- `NodeCliRunner` starts the CLI directly with an argument array (`shell:false`; on Windows the `.cmd` shim needs a shell, so every argument must first match a strict metacharacter-free pattern, otherwise the operation is refused). Timeout 15 s, output cap 2 MB, cancellation, stderr sanitisation.

## Typed operation layer
`CliOperation` is a closed union: `version`, `status`, `web-get`, `lists`, `list-get`, `fields`, `items-preview` (top <= 51, <= 40 field names matching `^[A-Za-z_][A-Za-z0-9_]{0,59}$`). `buildCliArgs` is the only producer of argument arrays; site URLs are rebuilt from the parsed target (no query, fragment or credentials can reach a command line). There is no login, logout, request, write or free-form command.

## Browser Bridge design (not shipped)
- Request plan (`restPlan`) is a closed set of four exact GET shapes; `assertReadOnlyRelativeGet` rejects everything else (writes, `$batch`, `contextinfo`, role/sharing endpoints, traversal, absolute URLs).
- Pairing: Studio creates `{pairingId, nonce, expiresAt<=2 min, host, origin, allowedOperations}`; the bridge shows the host, the candidate list, the operations and the localhost destination; the user confirms; each request is signed as above. Nothing is persisted.
- Permission draft: `docs/connectors/browser-bridge-manifest.draft.json` (tested): `activeTab`, `scripting`, loopback host permission, optional SharePoint host permission; no cookies, webRequest, history, downloads, storage, tabs, nativeMessaging, no content scripts.
