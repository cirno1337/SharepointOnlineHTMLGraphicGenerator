# v0.7 — WYSIWYG Authoring & Read-Only SharePoint Site Context (spec, Phase 0)

Status: **APPROVED (owner, 2026-12-07)** — OD-1, OD-2 (with the form-control tweak in §2.1) and OD-3 approved.
Branch: `feature/v07-authoring-site-context` from `feature/data-foundation` @ `9a76540` (v0.6 closure; see §0).
Proposed ADRs: D-047 (editor preview selection), D-048 (template-marker cleanup on rebind), D-049 (Bridge `SITE_PAGES`), D-050 (Bridge `SITE_THEME`).

## 0. Baseline (Step 0 result, 2026-12-07)

| Check | Result |
| --- | --- |
| `feature/data-foundation` contains v0.6 | **No.** `feature/data-foundation` = `origin/feature/data-foundation` = `1aaaf7e` (v0.5 close). v0.6 lives only on `feature/v06-visual-studio`. |
| v0.6 merge feasibility | `1aaaf7e` is an ancestor of `b05d2c8` → **fast-forward**, no merge commit, no conflicts. |
| v0.6 branch state | Local `b05d2c8` is **2 commits ahead** of `origin/feature/v06-visual-studio` (`83ab6a2` tenant run 1 docs, `b05d2c8` F-V06-1 fix). |
| Working tree | **Not clean:** uncommitted v0.6 closure edits (`CHANGELOG.md`, `CLAUDE.md`, `IMPLEMENTATION_STATUS.md`, `docs/architecture/v06-visual-studio.md`, `docs/testing/v0.6-visual-studio-checklist.md`, `src/core/capabilities.ts`) recording tenant run 2 / `TENANT_VALIDATED_ONCE`; untracked empty `docs/architecture/ux-ui-improvement.md`. These carried over to the new branch unchanged. |
| Gates on `b05d2c8` + closure edits | `typecheck` ✅, `npm test` ✅ 792/792 (48 files), `bridge:test` ✅ 78/78. `lint`, `build`, `test:e2e` not run in Step 0. |

**Resolved (OD-1, 2026-12-07):** closure edits committed on `feature/v06-visual-studio` as `9a76540` and pushed; `feature/data-foundation` fast-forwarded `1aaaf7e..9a76540` and pushed; `feature/v07-authoring-site-context` re-pointed to `9a76540`; empty `docs/architecture/ux-ui-improvement.md` deleted.

## 1. Invariants (unchanged, re-asserted)

- Exported HTML: no `data-sphs-editor-*` attribute, no editor script, no Bridge/companion/site-context string, Static Safe `scriptCount === 0`. Frozen v0.1–v0.5 fixtures and `classic` exports stay **byte-identical** (`tests/theme-golden.test.ts`); v0.6 template exports byte-identical unless a field introduced here is set.
- All schema additions additive, optional, with defaults that reproduce today's output.
- `ZERO_DATA_AT_REST`: no `localStorage`/`sessionStorage`/IndexedDB; discovered site pages and theme data are **memory-only**; only a value the author explicitly picks (an `href`, an accent hex) becomes project configuration.
- Bridge: `GET` only, same-origin, minimized in the tab, no new extension permissions, manifest test unchanged (`M5-RB-10`). Never store UPNs, author/editor fields or user names.
- `src/core/*` never imports `src/editor/*`.

## 2. Phase 1 — WYSIWYG ergonomics & modularity

### 2.1 Click-to-select in the Preview (D-047)

**Core — `src/core/export/render.ts`**
- New internal helper `withEditorId(html: string, id: string): string` — inserts ` data-sphs-editor-id="<escapeHtml(id)>"` into the **first start tag** of a component's rendered HTML (no-op for `''`). Applied in `renderComponent` only when `opts.data?.target === 'editor'`, for top-level components and section children.
- New export `EDITOR_SELECT_CSS` (outline/hover styles keyed on `[data-sphs-editor-id]`), appended only when `target === 'editor'`; selected state is a separate rule built in the editor (below), never in core output.
- Export path (`EXPORT_DATA_CONTEXT`, `target: 'export'`) unchanged → byte-identical.

**Editor — new `src/editor/previewSelection.ts`**
- `selectionScript(nonce: string): string` — self-contained `<script>`: capture-phase `click` → `closest('[data-sphs-editor-id]')` → `parent.postMessage({ kind: 'sphs-select', nonce, id }, '*')`. `preventDefault()` only for `<a>` navigation and `<summary>` toggles; clicks on `<input>`, `<select>`, `<textarea>`, `<button>` and `<label>` (Interactive Safe LiveData search, sort, pagination) are **never** prevented; they still select the parent block. Reads nothing else from the document; no storage, no network.
- `selectedCss(id: string): string` — `<style>` outlining `[data-sphs-editor-id="<CSS-escaped id>"]` (validated against `/^[A-Za-z0-9_-]{1,64}$/`, otherwise omitted).
- `injectEditorHead(html, parts[])` — inserts at the start of `<head>` (exports carry no `<meta>` CSP since D-051), the same mechanism `injectMockScript` already uses for the MOCK LiveData preview (a meta CSP governs only content after it).

**Editor — `src/editor/Preview.tsx`**
- New props `selectedId?: string | null`, `onSelect?: (id: string) => void`. A per-mount random nonce (`crypto.getRandomValues`).
- `sandbox`: `'allow-scripts'` for every preview when `onSelect` is set (still **never** `allow-same-origin`, see OD-2). Static Safe exports themselves are unaffected; only the editor `srcDoc` gains the script.
- `message` listener accepts only `e.source === iframeRef.current.contentWindow`, `kind === 'sphs-select'`, matching nonce, and an id that exists in the project (checked in `App.tsx`).
- Accessibility: the Outline stays the keyboard path; the iframe gets a visible hint "Click a block to select it".

**Editor — `src/editor/App.tsx`**: pass `selectedId` / `setSelectedId`; on select, scroll the Outline item into view and focus the Inspector heading.

### 2.2 Inspector split (no behaviour change)

`src/editor/Inspector.tsx` (835 lines) → `src/editor/inspector/`:

| File | Content moved from today |
| --- | --- |
| `index.tsx` | `Inspector` shell: header, section container bars, data-component branch, exhaustive `EDITORS` registry `Record<Component['type'], Editor>` (TS fails when a type has no editor). |
| `fields.tsx` | `IntField`, `numOrUndefined`, shared label helpers, `componentSummaryLabel`. |
| `TextEditors.tsx` | heading, text, callout (+ `CalloutExtras`), link, stamp. |
| `KpiEditor.tsx`, `TableEditor.tsx` | static KPI (+ `KpiExtras`) and table incl. `BindingEditor` / `describeBinding`. |
| `TimelineEditor.tsx`, `SectionEditor.tsx` | timeline steps; section layout/background (+ new §3.3 fields). |
| `LiveKpiEditor.tsx` | `LiveKpiEditor` unchanged. |
| `VisualEditors.tsx`, `AssetEditors.tsx` | moved as-is from `src/editor/`. |

`src/editor/Inspector.tsx` stays as a one-line re-export for one release so imports and e2e selectors do not churn. Acceptance: zero test edits other than import paths; e2e green.

### 2.3 Undo coalescing & unsaved-edits warning — `src/editor/state.ts`

- `update` action gains optional `coalesceKey?: string` (convention `"<componentId>:<field>"`). `historyReducer`: if the previous action had the same key and arrived within `COALESCE_MS = 1000` (timestamp passed in the action, `at: number`, so the reducer stays pure and testable), replace `present` **without** pushing to `past`. Any other action, undo, redo, or blur (`commitTyping` action) closes the group.
- Text inputs in editors pass `coalesceKey`; selects/checkboxes/buttons do not.
- `HistoryState` gains `savedRef: Project | null` (set on `load`, project save/download). `isDirty = present !== savedRef`.
- `App.tsx`: `beforeunload` listener registered only while `isDirty` (standard `preventDefault()` + `returnValue = ''`). No persistence of any kind.

## 3. Phase 2 — Visual & v0.5 P0 polish

### 3.1 Replace image — `AssetsPanel`
- **Core** new `src/core/assets/replace.ts`: `replaceAsset(project, fromId, next: Asset): Project` — adds `next`, rewrites `image.assetId`, `hero.assetId`, `hero.mediaAssetId` (§3.2) and `section.backgroundAssetId` from `fromId` to `next.id` (via `mapComponents`), removes `fromId`. Pure; one history entry.
- **Editor** `AssetsPanel`: "Replace…" per asset → file picker → `imageCompress.ts` (JPEG/PNG) → `dispatch({ type: 'replace-asset', fromId, asset })`. Legacy `image/webp` assets show "Convert to JPEG/PNG" which decodes the stored WebP in the browser and re-encodes it through the same compressor (clears `asset-unsupported-format`).

### 3.2 Split Hero layout
- Schema (`project.ts`, Hero): `layout: z.enum(['stacked','split']).optional()` (absent = stacked), `mediaAssetId?: string`, `mediaAlt?: string`, `mediaSide?: 'start'|'end'` (default `end`).
- Render (`renderVisual.ts`): `split` + valid asset → `sphs-hero--split` grid (text column + `<figure><img …></figure>`), CSS `grid-template-columns:1fr 1fr`, single column under `40rem` (media query, no JS, no inline style). Missing asset → stacked output + validation warning `hero-media-missing`. `mediaAlt` required unless decorative (validator).
- CSS block emitted only when a split hero exists (golden unchanged).

### 3.3 Section overlay & focal point
- Schema (Section): `overlay?: 'auto'|'light'|'dark'`, `focal?: 'top'|'center'|'bottom'`. Absent = today's `light` scrim, centred → byte-identical.
- Render: `imageBackgroundClasses` gains a `focal` argument → class `sphs-imgbg--f-top|bottom` (center emits nothing). `auto` reuses `heroScrim`'s luminance rule. No inline `style=""`.

### 3.4 Stale template labels after rebind (v0.5 P0, D-048)
- `src/core/data/rebind.ts`: exported `TEMPLATE_MARKERS = [/\s*\(synthetic snapshot\)\s*$/i]`; `applySourceRebind` strips markers from `caption`/`label`/`title` of rebound components **only when the source being replaced is a synthetic placeholder** (`isSyntheticPlaceholder`). Author-edited captions without the marker are untouched.
- Test asserts every `(synthetic …)` caption in `src/core/templates/catalog.ts` is matched by a marker (guards future templates).

## 4. Phase 3 — Read-only site context via Browser Bridge

Both operations follow the `REGIONAL_SETTINGS`/`TIME_ZONE` pattern: fixed or GUID-only plan, anchored regex, minimization in `browser-bridge-extension/src/injected.ts`, strict Zod schema in `src/core/bridge/minimized.ts`, re-validated by companion and Studio. **No manifest change.**

### 4.1 `SITE_PAGES` (D-049) — same-site link picker
Libraries come from the **existing** `LISTS` op (filter in Studio: `!Hidden && BaseTemplate === 101` Document Library, href = `RootFolder.ServerRelativeUrl + '/Forms/AllItems.aspx'`; the Site Pages (119) root is not suggested because its pages are listed individually; library root URLs are never suggested, see D-049 §3). Only individual pages need a new op:

```text
plan:   /_api/web/lists(guid'<GUID>')/items?$select=Title,FileRef,FSObjType&$top=200
regex:  ^/_api/web/lists\(guid'[0-9a-f-]{36}'\)/items\?\$select=Title,FileRef,FSObjType&\$top=200$
```
- `restPlan.sitePages(listId)` — the GUID must be a `LISTS` row with `BaseTemplate === 119` (checked in Studio before planning).
- In-tab minimizer keeps rows with `FSObjType === 0`, `FileRef` a string starting with `/`, ending `.aspx` or `.html` (case-insensitive), ≤ 400 chars, no `..`, no `//`; `Title` ≤ 255. Drops every other property. Max 200 rows.
- Schema `SitePagesData = { value: { Title?: string; FileRef: string }[] ≤200 }.strict()`.
- Editor: new `src/editor/SiteLinkPicker.tsx` (datalist/combobox) in Hero CTA, Link Cards and Link editors; the chosen path is written to `href` and passes `isSafeHref` like any typed value. Discovery result lives in React state only.

### 4.2 `SITE_THEME` (D-050) — one-click brand accent
```text
candidate plan:  /_api/web/ThemeInfo?$select=AccessibleDescription,ThemeBackgroundImageUri  (fixed string)
```
- **Endpoint not yet verified for modern themes** (OD-3). Microsoft documents `_api/thememanager/*` (POST, tenant-level, out of policy) and the classic `SP.Web.themeInfo` resource. Phase 3 starts with a probe on `Testing_Aleksander` (author's Edge, Bridge already installed) to find a fixed **GET** shape that yields the site's primary colour; the regex is frozen only after that observation (`TENANT_OBSERVED_ONCE`).
- Minimizer returns only `{ primary: '#rrggbb' }` (validated `isHex`); everything else stays in the tab.
- Studio: Theme panel "Use site colour" → `ensureContrast` / WCAG guard (`src/core/theme/contrast.ts`) → `page.accent`; adjusted values are shown as "adjusted for contrast".
- If no GET shape exists: `SITE_THEME` is **not added**; the panel offers manual hex entry only.

### 4.3 Files touched (Phase 3)
`src/core/bridge/allowlist.ts` (ops, regexes, `restPlan`), `src/core/bridge/minimized.ts` (schemas), `src/core/bridge/broker.ts` (job routing), `browser-bridge-extension/src/injected.ts` (`OPS` + two minimizers), `src/core/connectors/types.ts` (+ optional `listSitePages?`, `getSiteTheme?`), Bridge connector impl, `companion/server.ts` (no logic change expected; re-validation via shared schemas), editor files above, `docs/security/*` threat-model rows, `CLAUDE.md` §3 + data-foundation rules (two new approved ops).

## 4a. Phase 1 as implemented (2026-12-07)

Deviations from §2, all within the approved decisions:
- **Opt-in ids.** `data-sphs-editor-id` and `EDITOR_SELECT_CSS` are emitted only with `renderPage(..., { editorSelect: true })` **and** the editor target. The plain editor render stays byte-identical (the frozen `tests/fixtures/golden-v05/*.editor.html` goldens compare it).
- **Highlight without reload.** The selected outline is set by a parent → frame `sphs-highlight` message (same nonce, accepted only from `parent`), so selecting never reloads the iframe. `selectedCss` was dropped.
- **Keyboard.** `preventDefault()` applies only to pointer clicks (`event.detail > 0`) on links and `<summary>`; Enter/Space keep native behaviour (the accordion stays keyboard-testable in the preview). Scrolling uses the frame's own `window.scrollTo`, never `scrollIntoView` (which also scrolled the editor page and made the Export button miss clicks at 320 px).
- **Coalescing key.** Editors are unchanged: `App.update` computes `textEditKey(prev, next)` (`<id>:<path>` when exactly one string leaf changed) and passes `at: Date.now()`. Groups also end on `end-typing` (focus leaves the sidebar), undo/redo, load and any other action. `HistoryState` gained `saved` and `typing`; `mark-saved` after "Save project".
- **Folder name.** `src/editor/inspector/` would clash with `Inspector.tsx` on case-insensitive file systems, so the editors live in `src/editor/editors/`. `VisualEditors.tsx` and `AssetEditors.tsx` stay where they are (also used outside the Inspector). `SectionEditor` now owns the "add child" and "confirm delete" state (reset per section).
- **Tests.** `tests/v07-phase1.test.ts` (ids on every template component, none in any export, script hygiene, message filter, coalescing, dirty state, no browser storage in `src/editor`) and `e2e/select.spec.ts` (Playwright project `select`).

## 4b. Phase 2 as implemented (2026-12-07)

Deviations from §3, all within the approved scope:
- **Replace image.** `replaceAsset` also dedupes (if the new image already exists the old one is just removed), swaps metadata only when the id is unchanged, and is a no-op for an unknown id. "Replace…" and "Convert … to JPEG/PNG" live in the Images panel and re-encode through `compressImage(…, { maxDimension: 1920 })`; each is one `replace-asset` history step. The editor preview shows a placeholder for WebP, so conversion is visible immediately.
- **Split Hero.** Rendered as `<figure class="sphs-hero__media"><img class="sphs-hero__img" …></figure>` after the text column, `width`/`height` from the asset, `decoding="async"`, no `loading` attribute. `mediaDecorative: true` → `alt=""`. Unknown `layout`/`mediaSide` values fall back to stacked/end on load. `assetBudget` counts the split image as one `<img>` use. `hero-media-missing` is a warning (stacked output, byte-identical to a stacked hero); `hero-media-alt` is an error.
- **Section overlay.** `auto` uses the asset's measured luminance (> 0.6 → light, otherwise dark; no luminance → light). For `dark`, text children (headings, paragraphs, links) turn white and every block with its own surface (KPI, callout, table, link cards, accordion, timeline, figure, data blocks) sits on a page-coloured panel, so each child keeps its v0.6 colours; this CSS (`SECTION_DARK_CSS`) and the focal CSS are emitted only when used.
- **Rebind markers.** `TEMPLATE_MARKERS` also matches `(synthetic)`, `(synthetic sample data)` and `(synthetic data)`; a catalog test asserts every `(synthetic …)` caption/label in the templates is matched.
- **Tests.** `tests/v07-phase2.test.ts` (13) and `e2e/authoring.spec.ts` (Playwright project `authoring`: Split Hero built in the Inspector, desktop two-column / 320 px stacked geometry; four Section overlay/focal variants with text, KPI, callout, link cards, table, accordion and timeline children; Replace and WebP conversion with Undo/Redo; every export axe-clean with no overflow at 320/768/1024/1440 px, no script, no inline style).

## 5. Test plan

| Area | Tests |
| --- | --- |
| Editor ids | `tests/editor-select.test.ts`: every component type in editor output carries exactly one `data-sphs-editor-id`; export output of all templates contains **0** `data-sphs-editor`; `tests/data-boundary.test.ts` extended with the string. Goldens unchanged. |
| Selection | Unit: message filter (wrong source/nonce/unknown id ignored). Playwright: click hero, KPI, section child, link card (no navigation), accordion summary (no toggle) → Inspector shows that component; works in Static and Interactive Safe previews. |
| Inspector split | Exhaustive registry compile check; existing unit + e2e unchanged. |
| Undo | Reducer: 20 keystrokes within window = 1 undo step; key change / >1 s gap / blur splits; redo cleared correctly. e2e: type sentence, one Ctrl+Z restores. `beforeunload` only when dirty. `tests/zero-data-at-rest.test.ts` + a grep test: no `localStorage`/`sessionStorage`/`indexedDB` in `src/editor`. |
| Replace image | `replaceAsset` rewrites all 4 reference kinds, removes old asset, one history step; WebP conversion clears `asset-unsupported-format`. |
| Split hero / section | Render snapshots; axe 0 violations and 0 horizontal overflow at 320/768/1024/1440; Static Safe counts 0; legacy projects byte-identical. |
| Rebind labels | Marker stripped only for synthetic sources; catalog coverage test. |
| Bridge | `tests/bridge-*.test.ts`: new regexes accept exactly the plan and reject variants (`$expand`, extra `$select`, `$filter`, other GUID forms, absolute URL, `%2e`); `injected.ts` minimizer drops extra properties, folders, anything but `.aspx`/`.html` (e.g. `.htm`, `.html.js`), `..` paths, non-hex colours; strict schemas refuse unknown keys; manifest test unchanged; no UPN/`Author`/`Editor` key can survive. |
| Tenant (Phase 3) | On `Testing_Aleksander` only: `V07-T01` `SITE_PAGES` lists Site Pages; `V07-T02` libraries via `LISTS`; `V07-T03` picked link works in an uploaded page; `V07-T04` `SITE_THEME` probe/result; `V07-T05` click-to-select export uploaded and contains no editor attributes. Recorded as `TENANT_OBSERVED_ONCE`. |
| Gates | `typecheck`, `lint`, `test`, `bridge:test`, `build`, `test:e2e` per phase. |

## 6. Decisions (all approved 2026-12-07)

- **OD-1 Baseline.** Approve: commit the v0.6 closure edits on `feature/v06-visual-studio`, push it, fast-forward `feature/data-foundation` to it and push, re-point the v0.7 branch. **Approved and done** (§0).
- **OD-2 Preview sandbox.** Static previews gain `allow-scripts` for an editor-only selection script (never `allow-same-origin`). Alternative: `allow-same-origin` without scripts and parent-side listeners — rejected because it cannot be combined with Interactive Safe previews. **Approved:** `allow-scripts`, per-mount nonce, `e.source` check, project-id validation; form controls not blocked (§2.1).
- **OD-3 `SITE_THEME` endpoint.** No documented GET returns a modern site's `themePrimary`; `_api/thememanager` is POST. Recommended: probe GET shapes on `Testing_Aleksander` at Phase 3 start and add the op only if one works; otherwise ship manual hex entry and drop D-050. **Approved:** probe `/_api/web/ThemeInfo` and whether `GetThemeShadeByName` answers a GET; never use `_api/thememanager`.

## 4c. Phase 3 as implemented (2026-12-07)
- **SITE_PAGES** as §4.1, with one change of placement: instead of a `SiteLinkPicker` component in each editor, the Data tab's Edge session gets "Find page links on this site", and every link field (Link, Hero buttons, Link cards) points at one shared `<datalist id="sphs-site-links">` (`src/editor/siteLinkList.tsx`). Links are built in `src/core/sharepoint/siteLinks.ts` (percent-encoded paths, deduped, `isSafeHref`). Diagnostics record `list-site-pages` with counts only.
- **SITE_THEME dropped** (OD-3 rule): no clean GET (see `docs/testing/v0.7-tenant-validation.md`, V07-T04). D-050 is not used; the Phase 3 decisions are in D-049.
- **Tenant validation:** V07-T01/T02/T04/T05 observed once; V07-T03 partial (library-root links from inside the HTML page viewer); after the owner decisions in D-049 §3 (`.html` pages allowed, libraries linked via `/Forms/AllItems.aspx`) V07-T03 awaits a manual re-check. Results and cleanup in `docs/testing/v0.7-tenant-validation.md`.
- **Fix:** tables inside dark-overlay section panels drop the 20rem minimum width (320 px clipping), part of `SECTION_DARK_CSS` only.
