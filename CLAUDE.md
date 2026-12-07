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
- Do not generalize the Excel LiveData contract to SharePoint Lists. SharePoint List LiveData is EXPERIMENTAL (observed once, D-031): off unless `VITE_EXPERIMENTAL_LIST_LIVE=true`; export available in that build after the explicit acknowledgement and validation (D-034; evidence TENANT_OBSERVED_ONCE, product EXPERIMENTAL_WORKING_FEATURE, never production-ready); emit only the minimum manifest entry; project to approved fields at read time; never log or keep raw results; regenerate the runtime with `npm run runtime:list` after changing anything it bundles (a test fails on drift). Regional LiveData coercion (D-036) reads only observed forms (DD/MM/YYYY HH:mm civil, never UTC; profile-validated numbers; Yes/No for locale 2057; single id;#display lookups) and keeps the raw string; the Bridge reads regional settings only through the two approved fixed operations REGIONAL_SETTINGS and TIME_ZONE (D-038); the only other approved operation is SITE_PAGES (D-049: page titles and .aspx or .html paths of a Site Pages library, for link suggestions); never add another or a generic REST operation without approval; the site time zone is metadata, never a conversion. Live mode must keep ZERO list rows at rest (export and project; `tests/zero-data-at-rest.test.ts` is release-blocking); configuration values are allowed, row values are not (D-033).

- The Browser Bridge extension (`browser-bridge-extension/`) is a development build: never install, load or publish it on the user's behalf; its manifest is pinned by `tests/bridge-manifest.test.ts` and must not gain permissions, host permissions, content scripts, storage or `externally_connectable` without a new audit. The only request policy is `src/core/bridge/allowlist.ts`. M6-A (real CLI) stays `BLOCKED_BY_CLI_AUTH_SETUP`.

- Data-bound components: design-preview rows never export (validation blocks it), a snapshot is the only exportable mode and needs the informed confirmation; never persist sample rows; render list values as escaped text only; SharePoint List live data is experimental and gated (D-031).
# SharePoint HTML Studio — Agent Instructions

> Keep `.github/copilot-instructions.md` and `CLAUDE.md` in sync. All code, UI copy, docs, commit messages, and ADRs MUST be in **English**.

## 1. Project Context
Open-source visual editor exporting constrained, accessible, single-file HTML for **SharePoint Online HTML Pages** (10 MB limit, Static Safe default with zero JS, optional Interactive Safe for experimental LiveData).

Read before planning or editing:
- `DECISIONS.md` (ADRs `D-001`–`D-051` — every constraint is backed by automated gates)
- `IMPLEMENTATION_STATUS.md` and `docs/testing/v0.6-visual-studio-checklist.md`
- `docs/security/csp.md`

## 2. Architecture & Non-Negotiable Boundaries
- `src/core/` — pure, DOM-free domain logic (Zod schemas, theme tokens, static SVG icons, assets, renderers, validators, LiveData runtimes).
- `src/editor/` — React 19 + Vite authoring UI and browser-only helpers (e.g. `imageCompress.ts`).
- `companion/` & `browser-bridge-extension/` — local read-only SharePoint discovery tools.

Never break these 4 automated isolation boundaries:
1. **Core/Editor separation** (`tests/theme.test.ts`): `src/core/*` NEVER imports `src/editor/*` or React.
2. **Connector/Exporter separation** (`tests/data-boundary.test.ts`): Connectors, CLI companion, and Browser Bridge NEVER leak into `src/core/export`, `src/core/livedata`, or `src/core/validate.ts`.
3. **Zero data at rest** (`tests/zero-data-at-rest.test.ts`, release-blocking): Live SharePoint List components NEVER persist or export list rows; preview rows stay memory-only.
4. **Backward compatibility** (`tests/theme-golden.test.ts`): Frozen v0.1–v0.5 fixtures and `classic` theme exports MUST remain byte-identical (the only sanctioned edit was D-051 removing the CSP meta line). All schema additions must be additive with safe defaults.

## 3. Verified SharePoint Online Quirks & Security Rules
- **Static Safe first**: Visual components, themes, Lucide icons, and `<details>/<summary>` accordions MUST work with zero JavaScript (`scriptCount === 0`, `inlineHandlerCount === 0`, `resourceReferenceCount === 0`).
- **No external resources**: No Google Fonts, no external CDN assets, no external `<img src="https://...">`. Links allow root-relative paths and `https://` only.
- **No raw SVG/HTML from users**: Icons come strictly from the allow-listed Lucide path catalog in `src/core/icons/`. `image/svg+xml` data URIs are forbidden everywhere.
- **No `<meta>` CSP (`D-051`)**: Exports carry **no** `<meta http-equiv="Content-Security-Policy">` in any profile (the validator refuses one: `csp-meta-present`). A Studio meta CSP blocked SharePoint's extracted `Site Assets` images (`F-V06-1`) and its injected link-click scripts (`V07-T03`, `ka-html-viewer-link-click`). Security rests on SharePoint's platform CSP plus the export validator. Never reintroduce a meta CSP without a new ADR and tenant evidence.
- **Images (`D-046`)**: SharePoint extracts embedded base64 images into `Site Assets` and does **not** support WebP. Always re-encode uploads client-side to **JPEG** (opaque) or **PNG** (when transparency exists), stripping EXIF. Encoded base64 caps: 1 MB hard / 300 KB warning per asset; 5 MB hard / 2.5 MB warning total.
- **Edit-mode quirk (`V06-T04`)**: Native `<details>/<summary>` works in SharePoint view mode, but direct canvas text editing did not activate Undo in Edit mode. Always test new interactive constructs in both view and Edit modes.
- **Browser Bridge boundary (`M5-RB-10`)**: Keep Browser Bridge strictly **read-only `GET`** against allow-listed same-origin endpoints. Never add write verbs, `contextinfo`, `$batch`, token/cookie extraction, or permission endpoints without an explicit owner ADR.
- **Accessibility & mobile**: 0 `axe-core` WCAG 2.1 AA violations and 0 horizontal overflow (`scrollWidth <= clientWidth`) at 320, 768, 1024, and 1440 px.

## 4. Evidence Discipline
Never claim a new SharePoint/M365 construct is "supported" or "production-ready" from local tests alone. Use exact statuses: `LOCALLY_TESTED` → `TENANT_TEST_REQUIRED` → `TENANT_OBSERVED_ONCE` / `TENANT_VALIDATED_ONCE`.

## 5. Verification Gates (run before every commit)
```bash
npm run typecheck
npm run lint
npm test
npm run bridge:test
npm run build
npm run test:e2e   # set PW_CHROMIUM_PATH to local Chromium/Edge if Playwright browser is not installed