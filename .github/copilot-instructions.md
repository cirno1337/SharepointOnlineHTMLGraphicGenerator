# SharePoint HTML Studio — Agent Instructions

> `CLAUDE.md` and `.github/copilot-instructions.md` are identical copies: change both together. All code, UI copy, docs, commit messages, and ADRs MUST be in **English**.

## 1. Mission & Project Context
Open-source visual editor that exports constrained, accessible, single-file HTML for **SharePoint Online HTML Pages**. The limit is 10 MB. The default profile is Static Safe, with zero JS. Interactive Safe is optional, for experimental LiveData. This is not a generic website builder.

Read before planning or editing:
- `DECISIONS.md`: ADRs `D-001`–`D-053`. Every constraint is backed by automated gates.
- `IMPLEMENTATION_STATUS.md` and `docs/testing/v0.6-visual-studio-checklist.md`.
- `docs/security/csp.md`.

## 2. Architecture & Non-Negotiable Boundaries
- `src/core/`: pure, DOM-free domain logic. Zod schemas, theme tokens, static SVG icons, assets, renderers, validators and LiveData runtimes.
- `src/editor/`: the React 19 + Vite authoring UI and browser-only helpers (e.g. `imageCompress.ts`).
- `companion/` & `browser-bridge-extension/`: local, read-only SharePoint discovery tools.

Never break these 4 automated isolation boundaries:
1. **Core/Editor separation** (`tests/theme.test.ts`): `src/core/*` NEVER imports `src/editor/*` or React.
2. **Connector/Exporter separation** (`tests/data-boundary.test.ts`): exported HTML never contains or imports connector, bridge, companion or discovery code or data. They NEVER leak into `src/core/export`, `src/core/livedata` or `src/core/validate.ts`.
3. **Zero data at rest** (`tests/zero-data-at-rest.test.ts`, release-blocking): live SharePoint List components NEVER persist or export list rows. Preview rows stay memory-only. Configuration values are allowed; row values are not (D-033).
4. **Backward compatibility** (`tests/theme-golden.test.ts`): frozen v0.1–v0.5 fixtures and `classic` theme exports MUST remain byte-identical. The only sanctioned edit was D-051, which removed the CSP meta line. All schema additions must be additive, with safe defaults.

Also:
- Keep the editor runtime separate from the exported-page runtime.
- Exported HTML must not include GrapesJS, the Vite runtime, development code or editor state.

## 3. Platform & Security Rules
- **Never invent SharePoint support.** Verify platform behaviour against current official Microsoft documentation and real-tenant evidence. Keep unsupported or undocumented functionality behind experimental feature flags.
- **Static Safe first.** Visual components, themes, Lucide icons and `<details>/<summary>` accordions MUST work with zero JavaScript (`scriptCount === 0`, `inlineHandlerCount === 0`, `resourceReferenceCount === 0`).
- **No outbound calls or storage.** Exported pages never use arbitrary `fetch`, `XMLHttpRequest`, WebSocket, Graph or SharePoint REST calls, arbitrary external scripts, or `localStorage`.
- **No secrets.** Never embed access or refresh tokens, client secrets, signed URLs or Power Automate confidential trigger URLs.
- **No external resources.** No Google Fonts, no external CDN assets, no external `<img src="https://...">`. Links allow root-relative paths and `https://` only.
- **No raw SVG/HTML from users.** Icons come strictly from the allow-listed Lucide path catalog in `src/core/icons/`. `image/svg+xml` data URIs are forbidden everywhere.
- **No `<meta>` CSP (`D-051`).**
  - Exports carry **no** `<meta http-equiv="Content-Security-Policy">` in any profile. The validator refuses one (`csp-meta-present`).
  - A Studio meta CSP blocked SharePoint's extracted `Site Assets` images (`F-V06-1`) and its injected link-click scripts (`V07-T03`, `ka-html-viewer-link-click`).
  - Security rests on SharePoint's platform CSP plus the export validator.
  - Never reintroduce a meta CSP without a new ADR and tenant evidence.
- **Images (`D-046`).** SharePoint extracts embedded base64 images into `Site Assets` and does **not** support WebP.
  - Always re-encode uploads client-side to **JPEG** (opaque) or **PNG** (when transparency exists), stripping EXIF.
  - Encoded base64 caps: 1 MB hard / 300 KB warning per asset; 5 MB hard / 2.5 MB warning in total.
- **Edit-mode quirk (`V06-T04`).** Native `<details>/<summary>` works in SharePoint view mode, but direct canvas text editing did not activate Undo in Edit mode. Always test new interactive constructs in both view and Edit modes.
- **Accessibility & mobile.** 0 `axe-core` WCAG 2.1 AA violations and 0 horizontal overflow (`scrollWidth <= clientWidth`) at 320, 768, 1024 and 1440 px.

## 4. Excel & Data Rules
- **Excel modes.**
  - Local import parses the workbook in the browser and never uploads it.
  - Snapshot embeds selected workbook values into the export.
  - Live Excel is experimental until the official SharePoint HTML Page data-binding contract is documented and validated in a real tenant. Never replace the experimental live provider with a speculative Graph or REST implementation.
- **Workbook values.** Treat them as untrusted text. Never execute workbook formulas or cell HTML.
- **Discovery connectors** are design-time and read-only.
  - Never read cookies, storage, headers or token caches.
  - Never sign in for the user.
  - Never store tokens, UPNs or sample rows in projects, schema files, logs, reports or Git.
- **CLI access** goes only through the typed `CliOperation` allow-list. No free-form commands; no `m365 request`, login, logout or write commands. M6-A (real CLI) stays `BLOCKED_BY_CLI_AUTH_SETUP`.
- **SharePoint List LiveData** is EXPERIMENTAL (observed once, D-031). Do not generalize the Excel LiveData contract to SharePoint Lists.
  - It is off unless `VITE_EXPERIMENTAL_LIST_LIVE=true`.
  - Export is available in that build only after the explicit acknowledgement and validation (D-034; evidence `TENANT_OBSERVED_ONCE`, product `EXPERIMENTAL_WORKING_FEATURE`, never production-ready).
  - Emit only the minimum manifest entry. Project to approved fields at read time. Never log or keep raw results.
  - Regenerate the runtime with `npm run runtime:list` after changing anything it bundles; a test fails on drift.
- **Regional LiveData coercion (D-036)** reads only observed forms and keeps the raw string:
  - DD/MM/YYYY HH:mm civil time, never UTC;
  - profile-validated numbers;
  - Yes/No for locale 2057;
  - single `id;#display` lookups.
  - D-053 (observed once): date-only `DD/MM/YYYY`, currency `£9,999.99` / `-£9.99`, percent `99%` = 0.99, lookup display text, URL/Picture as the https URL. Multi values (`"; "`-joined) split only when unambiguous (multi-choice against its choices), otherwise text with `ambiguous-multi`. Thumbnail and Location were delivered empty and stay text; Taxonomy is `NOT_TESTED`.

  The site time zone is metadata, never a conversion.
- **Data-bound components.**
  - Design-preview rows never export; validation blocks it.
  - A snapshot is the only exportable mode, and it needs the informed confirmation.
  - Never persist sample rows. Render list values as escaped text only.

## 5. Browser Bridge (`M5-RB-10`)
- **Read-only `GET`** against allow-listed same-origin endpoints only. Never add write verbs, `contextinfo`, `$batch`, token/cookie extraction or permission endpoints without an explicit owner ADR.
- **One request policy.** `src/core/bridge/allowlist.ts` is the only request policy.
  - Regional settings are read only through the fixed operations `REGIONAL_SETTINGS` and `TIME_ZONE` (D-038).
  - The only other approved operation is `SITE_PAGES` (D-049): page titles and `.aspx`/`.html` paths of a Site Pages library, for link suggestions.
  - Never add another operation, or a generic REST operation, without approval.
- **The extension is a development build.** Never install, load or publish it on the user's behalf. Its manifest is pinned by `tests/bridge-manifest.test.ts` and must not gain permissions, host permissions, content scripts, storage or `externally_connectable` without a new audit.

## 6. Evidence Discipline
Never claim that a new SharePoint/M365 construct is "supported" or "production-ready" from local tests alone. Use the exact statuses: `LOCALLY_TESTED` → `TENANT_TEST_REQUIRED` → `TENANT_OBSERVED_ONCE` / `TENANT_VALIDATED_ONCE`.

## 7. Verification Gates (definition of done; run before every commit)
```bash
npm run typecheck
npm run lint
npm test
npm run bridge:test
npm run bridge:build
npm run build
npm run test:e2e   # set PW_CHROMIUM_PATH to local Chromium/Edge if Playwright's browser is not installed
npm run schemas    # only when report/result schemas change; commit the regenerated files
```
