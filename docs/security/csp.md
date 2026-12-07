# Content-Security-Policy review

Status: **no Studio `<meta>` CSP in any export (D-051, 2026-12-07).** Evidence: two real-tenant findings, each `TENANT_OBSERVED_ONCE` (`F-V06-1` and `V07-T03`). D-051 supersedes D-012 (meta CSP kept, reviewed on paper) and the conditional omission in D-046.

## Current rule

`renderPage` (`src/core/export/render.ts`) emits **no** `<meta http-equiv="Content-Security-Policy">` in Static Safe or Interactive Safe, with or without images or links. The LiveData probe page (`src/core/livedata/probe.ts`) has none either.

What enforces it:

- `validateHtml` refuses any CSP meta in either profile. The rule is `csp-meta-present` (error).
- `scanExport(...).cspMetaPresent` must be `false`.
- The `ValidationReport` records `html.csp: null`. Its schema pins this as `z.null()`. `html.cspOmittedReason` always carries `CSP_OMITTED_REASON`.
- Export Readiness shows the same reason as its CSP summary.
- `tests/tenant.test.ts` ("No Studio CSP meta (D-051)") checks this file and the rule.

## Why there is no meta CSP

SharePoint Online renders an uploaded HTML page inside a `blob:` iframe with `sandbox="allow-scripts"`, under its own platform CSP. That CSP was observed once as:

```
default-src 'none'; script-src 'unsafe-inline' 'unsafe-eval'; style-src 'unsafe-inline'; img-src data: blob: <SharePoint hosts>; font-src data: blob:; media-src data: blob:; frame-src 'none'; connect-src 'none'; worker-src 'none'; object-src 'none'; base-uri 'none'; form-action 'none'
```

SharePoint injects nonce'd scripts (`data-html-viewer-injected`) into the page document. These scripts do several things:

- **Link handling.** A trusted click on an `<a>` with user activation is turned into a `ka-html-viewer-link-click` message. The host page then opens a same-tenant URL itself, in the same tab. Other domains need HTML Field Security. The sandbox has no `allow-popups`, so a link can only work through this path.
- Anchor scrolling, media hydration and the "ready" handshake.

A `<meta>` CSP is enforced on top of the platform policy, so the effective policy is their intersection. Studio's former policy blocked platform behaviour twice:

1. **`F-V06-1` (V06-T06..T08).** `img-src data:` blocked the Site Assets URLs that SharePoint rewrites extracted images to. That led to D-046, which dropped the meta for image-bearing pages.
2. **`V07-T03`.** `default-src 'none'` (no `script-src`) blocked SharePoint's injected link-click scripts. Every link in a page without images did nothing.
   - Diagnosed by fetching the viewer frame and listening for `ka-html-viewer-link-click` on the host page.
   - The same file with only the meta line removed worked: a `.html` Site Page link and a `/Forms/AllItems.aspx` library link both navigated in the same tab.

The meta could only ever **remove** capabilities the platform grants; it never added protection the platform lacks inside SharePoint. Its only remaining value was defence in depth for copies of the file opened outside SharePoint, and it broke core behaviour inside SharePoint.

## What keeps exports safe without it

- **Export validator** (`src/core/validate.ts`):
  - Static Safe: no `<script>` (`script-in-static`).
  - Interactive Safe: Studio's own runtime only, byte for byte (`unexpected-script`, `forbidden-api`).
  - No inline handlers (`inline-handler`).
  - No `javascript:` URLs (`javascript-url`).
  - No external resources, CSS or `<link>` (`external-resource`, `external-css`, `link-tag`).
  - No `<base>` (`base-tag`).
  - Data URIs are `data:image/(png|jpeg);base64,` only (`data-uri-type`). Images are Studio-embedded only (`image-source`).
  - Links are root-relative or `https://` only.
- **Escaping.** All author and workbook text is escaped.
- **Zero data at rest.** `tests/zero-data-at-rest.test.ts` is release-blocking.
- **SharePoint's platform CSP and sandbox.** No `connect-src`, `frame-src`, `form-action`, workers or objects. Scripts are the platform's own plus inline (Interactive Safe).

## Rules for the future

1. Do not reintroduce a `<meta>` CSP. A change needs a new ADR backed by real-tenant evidence that it does not block SharePoint's injected scripts, links, images or edit mode.
2. Never loosen the validator to compensate for anything. The validator, not a meta CSP, is Studio's security boundary.
3. A file opened outside SharePoint (downloaded or emailed) has no CSP. It contains no script in Static Safe and no external references, so it fetches nothing.

## History

- **D-012 (v0.1–v0.5).** `default-src 'none'; style-src 'unsafe-inline'; img-src data:` was emitted as a meta and reviewed on paper. The "variant B" diagnostic (meta line removed) was defined to test conflicts with platform-injected content. V07-T03 ran it and confirmed such a conflict.
- **Interactive Safe (LD-04).** It added `script-src 'unsafe-inline'` to let the LiveData runtime run.
- **D-046 (v0.6).** It dropped the meta for image-bearing exports.
- **D-051 (v0.7).** It removes the meta from every export.
- The frozen v0.1–v0.5 goldens were edited once for D-051: only the CSP meta line was removed.
