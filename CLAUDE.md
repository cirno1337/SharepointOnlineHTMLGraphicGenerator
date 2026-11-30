Claude Code Instructions: SharePoint HTML Studio
Mission
Build and maintain an open-source visual editor that exports constrained, accessible HTML for SharePoint Online HTML Pages.

This is not a generic website builder.

Non-negotiable platform rules
Never invent SharePoint support.
Verify platform behavior against current official Microsoft documentation.
Exported pages must not use arbitrary fetch, XMLHttpRequest, WebSocket, Graph calls, SharePoint REST calls, or arbitrary external scripts.
Exported pages must not depend on localStorage.
Do not embed secrets, access tokens, client secrets, refresh tokens, signed URLs, or Power Automate confidential trigger URLs.
Keep unsupported or undocumented functionality behind experimental feature flags.
Keep the editor runtime separate from the exported-page runtime.
Exported HTML must not include GrapesJS, Vite runtime, development code, or editor state.
Treat workbook values as untrusted text.
Never execute workbook formulas or cell HTML.
Excel modes
Supported project modes
Local import: Parse workbook in the browser without uploading it.

Snapshot: Embed selected workbook values into exported HTML.

Live Excel: Experimental until the official SharePoint HTML Page data-binding contract is documented and validated in a real tenant.

Never replace the experimental live provider with a speculative Graph or REST implementation.

Definition of done
A task is not done until relevant commands pass:

npm run typecheck
npm run lint
npm test
npm run build

## Data foundation rules (added 2026-11-27)
- Discovery connectors are design time and read-only. Never read cookies, storage, headers or token caches; never sign in for the user; never store tokens, UPNs or sample rows in projects, schema files, logs, reports or Git.
- Exported HTML must never contain or import connector, bridge, companion or discovery code or data (`tests/data-boundary.test.ts` enforces it).
- CLI access only through the typed `CliOperation` allow-list; no free-form commands; no `m365 request`, login, logout or write commands.
- Do not generalize the Excel LiveData contract to SharePoint Lists. SharePoint List LiveData is EXPERIMENTAL (observed once, D-031): off unless `VITE_EXPERIMENTAL_LIST_LIVE=true`; export available in that build after the explicit acknowledgement and validation (D-034; evidence TENANT_OBSERVED_ONCE, product EXPERIMENTAL_WORKING_FEATURE, never production-ready); emit only the minimum manifest entry; project to approved fields at read time; never log or keep raw results; regenerate the runtime with `npm run runtime:list` after changing anything it bundles (a test fails on drift). Regional LiveData coercion (D-036) reads only observed forms (DD/MM/YYYY HH:mm civil, never UTC; profile-validated numbers; Yes/No for locale 2057; single id;#display lookups) and keeps the raw string; the Bridge reads regional settings only through the two approved fixed operations REGIONAL_SETTINGS and TIME_ZONE (D-038); never add another or a generic REST operation without approval; the site time zone is metadata, never a conversion. Live mode must keep ZERO list rows at rest (export and project; `tests/zero-data-at-rest.test.ts` is release-blocking); configuration values are allowed, row values are not (D-033).

- The Browser Bridge extension (`browser-bridge-extension/`) is a development build: never install, load or publish it on the user's behalf; its manifest is pinned by `tests/bridge-manifest.test.ts` and must not gain permissions, host permissions, content scripts, storage or `externally_connectable` without a new audit. The only request policy is `src/core/bridge/allowlist.ts`. M6-A (real CLI) stays `BLOCKED_BY_CLI_AUTH_SETUP`.

- Data-bound components: design-preview rows never export (validation blocks it), a snapshot is the only exportable mode and needs the informed confirmation; never persist sample rows; render list values as escaped text only; SharePoint List live data is experimental and gated (D-031).
