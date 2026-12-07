# v0.6 Visual & UX Studio Upgrade: architecture and implementation spec

Status: **APPROVED 2026-12-04; `TENANT_VALIDATED_ONCE` (2026-12-07)** (one tenant, one synthetic test site; not production-ready). ADRs D-039..D-046 are recorded in `DECISIONS.md`. Phases 1-4 and tenant run 1 follow-up fix `F-V06-1` (`D-046`, verified `TENANT_OBSERVED_ONCE` in Run 2 on `2026-12-07`) are complete; readiness checklist and tenant results: `docs/testing/v0.6-visual-studio-checklist.md`.

Branch: `feature/v06-visual-studio`, cut from `feature/data-foundation` at `1aaaf7e` (v0.5 `TECHNICAL_PREVIEW_VALIDATED_ONCE`, clean tree, equal to `origin/feature/data-foundation`).

Input: `docs/architecture/ux-ui-improvement.md` (owner's phase plan) and the v0.6 kick-off brief.

## 1. Goal and non-goals

Turn Studio from a clean dashboard generator into a visual page builder for SharePoint Online HTML Pages: themes, typography stacks, a curated inline SVG icon set, Hero / Link Cards / Accordion / Image components, asymmetric section layouts and a friendlier editor, **without weakening any v0.5 invariant**.

Not in scope: free CSS editing, raw HTML/SVG input, web fonts, external images, new scripts in Static Safe, new Bridge operations, any change to LiveData contracts or ZERO_DATA_AT_REST.

## 2. Track invariants (each phase must keep them green)

| Invariant | Enforced by (today) | v0.6 addition |
|---|---|---|
| Editor never leaks into exports | `tests/data-boundary.test.ts` (connector/bridge imports only), `validateHtml` `editor-runtime` check | Add an import-graph test: nothing under `src/core/export`, `src/core/theme`, `src/core/icons`, `src/core/assets` imports `src/editor` or React |
| Static Safe = zero JavaScript | `validateHtml` `script-in-static`, `scanExport().scriptCount` | Every new component is rendered and scanned in Static Safe in unit tests |
| Zero external resources | `EXTERNAL_ATTR`, `external-css`, `link-tag`, `scanExport().resourceReferenceCount === 0` (4 tests) | `scanExport` split, see §4 |
| Backward compatibility | Zod defaults, `migrateLegacyLiveKpis` | Frozen legacy project fixtures + byte-identical "classic" export golden test |
| No raw SVG/HTML from users | All text through `escapeHtml` | Icons by catalog name only; assets raster only (PNG/JPEG/WebP), re-encoded |
| URL allow-list | `HrefSchema` / `isSafeHref` / validator | Reused unchanged by Hero CTA and Link Cards |
| ZERO_DATA_AT_REST | `tests/zero-data-at-rest.test.ts` | Unchanged; extended to projects that also contain assets and themes |
| a11y + 320 px | axe in `e2e/components.spec.ts`, `bridge.spec.ts`; layout tests | New components and every theme in the axe sweep and the 320 px overflow check |
| Evidence discipline | `capabilities.ts`, research docs | New constructs registered as `LOCALLY_TESTED` + `TENANT_TEST_REQUIRED` (§8) |

## 3. Current state (read-only inspection, 2026-12-04)

- **Model** (`src/core/project.ts`): `ProjectSchema` `schemaVersion: 1`; `page = { title, lang, accent (#rrggbb, default #0f6cbd), exportProfile, liveSources, dataSources, components }`. Leaf types: heading, text, callout (info/warning/success), link, stamp, kpi, table, liveKpi, timeline, dataTable, dataKpi, dataCards, dataChart. `section` holds up to 50 leaf children (no nested sections). Layouts: stack, container, columns-2, columns-3, grid; plus gap, maxWidth, align, background (none/surface/subtle/accent), border, padding enums.
- **Renderer** (`src/core/export/render.ts`): one inline `<style>`; base `CSS` uses custom properties `--accent --ink --muted --line --surface`, many hard-coded hex values (`#0a4f8f` links, `#005a9e` focus, `#faf9f8`, `#eff6fc`, tone colors). CSS blocks are appended only when used (`LIVE_CSS`, `DATA_CSS`, `LAYOUT_CSS`, `TIMELINE_CSS`). Font stack is system (`"Segoe UI",system-ui,-apple-system,Arial,sans-serif`).
- **Charts** (`renderChart.ts`): four fixed palettes (`default`, `ocean`, `earth`, `high-contrast`), per-component `palette` option.
- **Validator** (`src/core/validate.ts`): `validateHtml` errors on external `src/srcset/poster/data/action` with `//`, `<link>`, `@import`, external `url(`, `javascript:`, inline handlers, unexpected scripts, CSP mismatch, size over 10 MB. `scanExport` counts **every** `src=` attribute and **every** CSS `url(` as a resource reference, including `data:`.
- **Editor**: React 19, `App.tsx` with StartExperience, Outline (Add buttons), Inspector (806 lines), Preview (sandboxed `srcdoc` iframe, viewport 320/768/1024), ExportReadinessPanel. Plain CSS (`styles.css`, 99 lines).
- **Templates**: 8 entries in `templates/catalog.ts` + `baseline.ts`, synthetic data only.

### Baseline gates at `1aaaf7e` (run 2026-12-04 on the owner's machine, Playwright with `PW_CHROMIUM_PATH` = Edge)

| Gate | Result |
|---|---|
| `npm run typecheck` | pass |
| `npm run lint` | pass (0 problems) |
| `npm test` | 43 files, **616 passed** |
| `npm run bridge:test` | 7 files, **78 passed** |
| `npm run build` | pass; known warning: `exceljs` chunk 929 kB (TP-016), main 259 kB |
| `npm run test:e2e` | **57 passed** (1.1 min) |

Gap found: `tests/data-boundary.test.ts` checks connector/bridge/companion imports only; it does not yet assert that exporter modules never import `src/editor` or React. Phase 1 adds that check.

### EXPORT_CSP and `img-src data:`

`EXPORT_CSP = STATIC_CSP = "default-src 'none'; style-src 'unsafe-inline'; img-src data:"`; `INTERACTIVE_CSP` adds only `script-src 'unsafe-inline'`. Pinned by `tests/livedata-export.test.ts` and `tests/tenant.test.ts`; justified in `docs/security/csp.md`; D-012 left `img-src data:` as **reserved/unused** with an open review item.

Conclusion: **no CSP change is needed for v0.6.** `img-src data:` already allows base64 images in `<img>` and CSS `url(data:…)`. Inline `<svg>` markup is not a resource load and is not governed by `img-src`. Gradients need no CSP. The open D-012 item is resolved by use (D-043), not by changing the string. What **does** need a deliberate update is `scanExport` and the four tests that assert `resourceReferenceCount === 0`, because a data URI would be counted as a resource (§4).

## 4. Schema additions (Zod, all additive, `schemaVersion` stays `1`)

Projects without the new keys parse to the current behaviour. Unknown icon names or missing assets never fail parsing; they become validation issues (so a project is never lost on load).

```ts
// src/core/theme/schema.ts
// as implemented in Phase 1
export const THEME_PRESETS = ['classic', 'fluent-light', 'slate', 'teal', 'warm', 'contrast'] as const;
export const FONT_STACKS = ['segoe', 'system', 'humanist', 'geometric', 'serif'] as const; // system fonts only, 0 KB
export const ThemeSchema = z.object({          // unknown values fall back (.catch) instead of failing the load
  preset: z.enum(THEME_PRESETS).catch('classic').default('classic'),
  font: z.enum(FONT_STACKS).optional().catch(undefined),         // undefined = preset default
  headingFont: z.enum(FONT_STACKS).optional().catch(undefined),  // undefined = body font
  radius: z.enum(['none', 'small', 'medium', 'large']).optional().catch(undefined),
  surfaceStyle: z.enum(['flat', 'outlined', 'elevated']).optional().catch(undefined),
  density: z.enum(['compact', 'comfortable', 'spacious']).optional().catch(undefined),
  chartPalette: z.enum(CHART_PALETTES).optional().catch(undefined), // default for charts without their own palette
});
// page.accent stays the single brand colour (no duplicate field).
page.theme: ThemeSchema.optional()   // absent (every pre-v0.6 project) => classic, byte-identical to v0.5
// emptyProject() and v0.6 templates set { preset: 'fluent-light' } (NEW_PROJECT_THEME);
// the SharePoint Compatibility Baseline template keeps no theme (classic).

// src/core/assets/schema.ts
export const ASSET_MIME = ['image/png', 'image/jpeg', 'image/webp'] as const; // no SVG, no GIF
export const AssetSchema = z.object({
  id: z.string().regex(/^a_[0-9a-f]{16}$/),            // a_ + first 16 hex of SHA-256 of the bytes (dedup key)
  mime: z.enum(ASSET_MIME),
  width: z.number().int().min(1).max(4096),
  height: z.number().int().min(1).max(4096),
  // caps are measured on the ENCODED base64 string (= UTF-8 bytes in the HTML), owner decision 2026-12-04
  base64: z.string().max(MAX_ASSET_ENCODED_BYTES).regex(/^[A-Za-z0-9+/]+={0,2}$/),  // 1 MB hard, warning > 300 KB
  label: text(200).default(''),                          // editor name only, never exported
  luminance: z.number().min(0).max(1).optional(),        // average luminance for the overlay choice
});
page.assets: z.array(AssetSchema).max(40).default([])   // total 5 MB encoded hard, warning > 2.5 MB (validateProject)

// section (extended enums only)
SECTION_LAYOUTS += 'columns-2-1', 'columns-1-2'
SECTION_BACKGROUNDS += 'gradient', 'image'
section.backgroundAssetId: z.string().max(20).optional()      // when background === 'image'
section.overlay: z.enum(['auto', 'dark', 'light']).default('auto')

// shared
const IconName = z.string().regex(/^[a-z0-9-]{1,40}$/);       // must exist in ICON_CATALOG (validated, not parsed)

// new leaf components
hero:      { title text(300), level 1|2 (default 1), eyebrow text(100)='', subtitle text(600)='',
             cta: [{ text(100), href: HrefSchema }].max(2) default [],
             background: 'accent'|'gradient'|'surface'|'image' = 'gradient', assetId?, icon?: IconName,
             align: 'left'|'center' = 'left' }
linkCards: { title text(200)='', columns 'auto'|2|3|4 = 'auto',
             items: [{ title text(150), description text(400)='', href: HrefSchema, icon?: IconName }].min(1).max(12) }
accordion: { title text(200)='', items: [{ summary text(200), body text(4000), open: boolean=false }].min(1).max(20) }
image:     { assetId, alt text(400), decorative boolean=false, caption text(300)='',
             aspect: 'auto'|'16:9'|'4:3'|'1:1'|'3:1' = 'auto', fit: 'cover'|'contain' = 'cover',
             maxWidth: 'narrow'|'medium'|'full' = 'full' }

// extended existing components (optional fields, defaults keep old output)
kpi:     icon?: IconName, badge: text(40)='', progress?: number 0..100, trend?: 'up'|'down'|'flat'
callout: tone += 'error' | 'neutral', icon?: IconName | 'auto', title: text(150)=''
```

Validation rules (new codes): `image-alt` (error: non-decorative image without alt), `asset-missing` (error), `asset-too-large` (error over 1 MB encoded / warning over 300 KB), `asset-total-budget` (error over 5 MB encoded / warning over 2.5 MB), `asset-unused` (warning, asset pruned on export of the project file is **not** automatic), `icon-unknown` (error), `hero-h1` (hero level 1 counts in `no-h1`/`multi-h1`), `accordion-empty` (error), `link-cards-empty-title` (error), `theme-contrast-adjusted` (warning when the guard changed a derived colour; implemented in Phase 1).

## 5. Module map

```
src/core/
  theme/
    schema.ts        ThemeSchema, presets, enums                     (Phase 1)
    presets.ts       token tables per preset (plain hex only)         (Phase 1)
    tokens.ts        resolveTheme(page) -> ThemeTokens; derives hover/soft/on-accent colours in TS (no color-mix())
    contrast.ts      WCAG relative luminance, ratio, ensureContrast() (Phase 1)
    css.ts           themeCss(tokens) -> ":root{...}" + font/radius/density rules
  icons/
    catalog.ts       ICON_CATALOG: name -> { paths: string[], keywords } (60-100 icons, 24x24)  (Phase 2)
    render.ts        renderIcon(name, { label? }) -> fixed <svg> template; path data re-checked by regex
    LICENSE-NOTE     origin of path data (see D-041)
  assets/
    schema.ts        AssetSchema, limits                              (Phase 3)
    budget.ts        exportBudget(project, html) -> per-asset / total / text bytes
    dataUri.ts       toDataUri(asset) with mime + base64 re-validation
  export/
    render.ts        uses theme css + new component renderers (existing file)
    renderVisual.ts  hero, linkCards, accordion, image, kpi/callout extras   (Phase 2/3)
  project.ts         schema wiring, newComponent() for new types
  validate.ts        new issue codes; scanExport split (Phase 3)
  exportReadiness.ts size budget breakdown (Phase 3)
  templates/         refreshed templates + section presets (Phase 4)

src/editor/
  ThemePanel.tsx        preset swatches, font, radius, density, live contrast report      (Phase 1 basic, Phase 4 polish)
  IconPicker.tsx        searchable grid, keyboard listbox pattern                          (Phase 2)
  Inspector.tsx         fields for new components (split into per-component files as it grows)
  AssetsPanel.tsx       upload, list, usage, delete, budget bar                            (Phase 3)
  imageCompress.ts      Canvas/createImageBitmap resize + encode WebP/JPEG; editor only    (Phase 3)
  SectionPresets.tsx    insert pre-built sections                                          (Phase 4)
  canvasFocus           layout mode in App.tsx/styles.css (hide side panels, wider preview) (Phase 4)
```

The compressor lives in `src/editor` because it needs DOM/Canvas; `src/core/assets` stays pure (schema, budget, data URI) so the exporter never imports browser APIs.

## 6. Key design decisions

1. **Theme = tokens computed in TS, emitted as plain CSS custom properties.** Presets define neutrals, surfaces, heading weight, radius and density scales; `page.accent` stays the brand colour for every preset. Derived colours (link, focus ring, soft accent background, on-accent text) are computed in `src/core/theme/tokens.ts` and written as hex, so the export depends on custom properties (already used in v0.5) but **not** on `color-mix()`, `oklch()` or `@layer`.
2. **Contrast guard in core.** `ensureContrast()` darkens/lightens a derived colour until text pairs reach 4.5:1 (3:1 for large text and UI borders). The guard runs in the renderer, so an author can never export a failing pair from a preset + accent combination; the inspector shows when it adjusted something. Chart palette `theme` is derived from the accent and checked for 3:1 against the surface.
3. **`classic` reproduces v0.5 byte-for-byte.** All hard-coded hex values in `CSS`/`LAYOUT_CSS`/`TIMELINE_CSS`/`DATA_CSS` move to tokens whose `classic` values equal today's literals. A golden test renders every v0.5 template and the legacy fixtures and compares with snapshots captured at `1aaaf7e`. Any v0.6 visual change is opt-in.
4. **Icons are data, not markup.** Projects store only a name. `renderIcon` emits a fixed template `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" ... aria-hidden="true" focusable="false"><path d="…"/></svg>`; path data comes only from the catalog and is re-checked against `/^[MmLlHhVvCcSsQqTtAaZz0-9.,\s-]+$/`. Meaningful icons get a visually hidden text label, decorative ones stay `aria-hidden`. No `<use>`, no `xlink:href`, no `<style>` inside SVG, no IDs.
5. **Accordion = native `<details>/<summary>`** (TP-008): zero JS, keyboard support from the browser, `prefers-reduced-motion` respected (no animation at all by default). Tabs (TP-009) stay deferred: they need script or the CSS-only radio hack, which is not accessible enough.
6. **Images are re-encoded raster data URIs (updated by D-046 / F-V06-1).** Upload accepts PNG/JPEG/WebP only, decodes with `createImageBitmap`, resizes to max 1920 px on the long edge (hero/section background) / 1280 px (content), checks resized `ImageData` for transparency (`alpha < 255`), and re-encodes as PNG if transparent or JPEG (quality 0.82 down to 0.6) otherwise — never WebP, because SharePoint Online's Site Assets extraction pipeline does not support WebP. Re-encoding strips EXIF/GPS metadata and any payload hidden in the original file. SVG upload is refused. Existing draft project JSONs with `image/webp` still load safely and trigger `asset-unsupported-format` in `validateProject`. Pages with embedded images omit Studio's `<meta>` CSP tag so SharePoint can serve the extracted Site Assets URLs (platform CSP stays active); zero-image pages keep `EXPORT_CSP` unchanged.
7. **Budget is per usage, not per asset.** `page.assets` deduplicates storage in the project, but a static HTML file cannot reference one data URI twice from `<img>` without script, so each usage is counted in the export budget. Section/hero image backgrounds use one CSS class per asset (`.sphs-bg-a_xxx{background-image:url(data:…)}`), so repeated backgrounds are emitted once. Limits, all in encoded (base64 / UTF-8) bytes: 1 MB hard per asset (warning over 300 KB), 5 MB hard for all embedded assets (warning over 2.5 MB), hard error when the final HTML is over 10 MB (already enforced), warning over 8 MB. `image/svg+xml` data URIs stay disallowed everywhere. Export Readiness shows text/CSS/runtime/each image and the SharePoint Site Assets & CSP notice.
8. **Image backgrounds always get an overlay.** `overlay: auto` chooses a dark (rgba black 0.55) or light scrim from the image's average luminance, computed once at upload time and stored on the asset as an optional `luminance: number 0..1` field (no pixel data), and the text colour is chosen so contrast against the scrim's worst case passes 4.5:1. A solid `background-color` fallback is always set, so text stays readable if the image is stripped.
9. **`scanExport` split.** `resourceReferenceCount` becomes "external or non-data references" (still asserted `0`); `embeddedImageCount`, `embeddedImageBytes`, and `cspMetaPresent` report data URIs and CSP meta presence. `validateHtml` adds `data-uri-type` (error unless `data:image/(png|jpeg);base64,`), so `data:image/webp`, `data:text/html`, `data:image/svg+xml` and non-base64 forms are rejected everywhere, and enforces `<meta>` CSP presence on zero-image exports and absence on image-bearing exports.
10. **Gradients** use `linear-gradient()` with two token colours only, no `url()`.

## 7. Implementation phases

Each phase: own commits on `feature/v06-visual-studio`, all gates green (`typecheck`, `lint`, `test`, `bridge:test`, `build`, `test:e2e`), report, stop for review of the UI before the next phase.

### Phase 1: Theme engine and typography (no new components) — IMPLEMENTED, LOCALLY_TESTED

Delivered: `src/core/theme/{schema,presets,tokens,contrast,css}.ts`; all colour/radius/spacing/font literals in the export CSS became `__TOKEN__` placeholders whose classic values are the v0.5 literals; non-classic rules are appended last (`themeExtraCss`) and only name classes the page uses; chart components without a palette follow the theme palette (classic leaves them untouched, so the List runtime bundle is unchanged); `theme-contrast-adjusted` warning; `ThemePanel.tsx` (preset radio cards with swatches, body/heading font, corners, surfaces, spacing, chart colours, live contrast report; choosing a preset moves an untouched accent to the preset's suggested accent). Tests: `tests/theme-golden.test.ts` (10 frozen fixtures captured at `1aaaf7e`, export + editor preview byte-identical), `tests/theme.test.ts` (WCAG maths, schema fallbacks, hostile values, 6 presets x 10 accents contrast matrix, Static Safe scan per preset, chart palette sync, core/editor import boundary), `e2e/theme.spec.ts` (editor flow, axe on the Theme panel at 320 px, axe WCAG 2.1 AA + 320/1024 px overflow for 6 presets x 7 templates).

Original plan:
- `src/core/theme/*`, `page.theme` with default `classic`; refactor hard-coded colours into tokens; 6 presets; 5 system font stacks; radius/surface/density; chart palette `theme`.
- Editor: basic Theme panel (preset select with swatches, font, radius, density, surface) and contrast notes.
- Tests: `theme.test.ts` (schema defaults, legacy projects parse to `classic`, every preset x 6 sample accents passes contrast pairs, `ensureContrast` maths against known WCAG pairs), `theme-golden.test.ts` (classic byte-identical for all templates + legacy fixtures), CSS contains no `url(`, `@import`, `color-mix`, `@font-face`; e2e: theme switch updates preview, axe run per preset on the demo template, 320 px overflow per preset.

### Phase 2: icons, layouts and new components — IMPLEMENTED, LOCALLY_TESTED

Delivered: 80 Lucide icons (lucide-static 1.87.0) generated by `scripts/make-icons.ts` into `src/core/icons/lucide.generated.ts` (allow-listed geometry: path, circle, ellipse, rect, line; `fill` only `currentColor`), `renderIcon` with Lucide's stroke attributes, ISC + Feather MIT text in `THIRD_PARTY_NOTICES.md` and an attribution comment in exports that contain icons; `columns-2-1` / `columns-1-2`; `hero` (CTA 1 primary filled, CTA 2 secondary outlined), `linkCards` (external links get a visually hidden "(external site)"), `accordion` (`<details>/<summary>`); KPI icon/badge/trend/progress (21 width classes, no style attributes, visible text for trend and progress) and callout title/icon/error/neutral tones. Every new field is optional, so legacy objects parse without new keys; malformed icons/trends/progress are dropped on load; a well-formed unknown icon is the `icon-unknown` error. New CSS blocks (`src/core/export/renderVisual.ts`) are added only when used, so the v0.5 golden exports stay byte-identical.

Phase 1 review fixes (non-classic themes only): accent strips are `box-shadow: inset 4px 0 0` over a uniform 1px border (no tapered hooks on rounded corners), KPI cards have no strip; Fluent Light and Slate drop the h1 rule and use a tinted page canvas with white elevated cards; Warm pairs serif headings with a humanist sans-serif body. Status colours (warning/success/danger) are now guarded at 4.5:1 because KPI trends use them as text.

Tests: `tests/visual-components.test.ts` (catalog integrity, SVG template, schema compatibility and limits, XSS in every new field, URL allow-list incl. defense in depth, heading rules, legacy KPI markup unchanged, CSS only when used, Static Safe scan of the showcase in 6 themes, review fixes), `e2e/visual.spec.ts` (authoring flow with icon picker and href validation, keyboard accordion in the preview, axe on the Inspector, axe + overflow at 320/768/1280 px for the showcase in 6 themes, export working with JavaScript disabled).

Original plan:
- `src/core/icons` (60-100 icons), `columns-2-1` / `columns-1-2`, `hero`, `linkCards`, `accordion`, kpi icon/badge/progress/trend, callout title/icon/new tones. Outline Add buttons, Inspector forms, IconPicker.
- Tests: icon catalog integrity (every path matches the regex, no forbidden tokens, unique names, licence note present), XSS suite (malicious titles/summaries/hrefs/icon names in every new component; `javascript:`, `data:`, `//host`, `"><svg onload>`), Static Safe scan of every component (`scriptCount 0`, `inlineHandlerCount 0`), heading validation with hero, `<details>` keyboard open/close in e2e, axe on all new components, 320 px overflow for the 2:1 layouts and link card grid, schema round-trip.

### Phase 3: asset store and images — IMPLEMENTED, LOCALLY_TESTED

Delivered: `src/core/assets/schema.ts` (`page.assets` optional, max 40; id `a_` + 16 hex of SHA-256 of the encoded bytes; PNG/JPEG/WebP only, file signature must match the declared type; limits in encoded bytes: 1 MiB hard / 300 KiB warning per asset, 5 MiB hard / 2.5 MiB warning for everything a page embeds, 8 MiB HTML warning under the 10 MiB limit), `src/core/export/renderImage.ts` (`image` component as `<figure>` + `<img>` with width/height, alt or decorative `alt=""`, aspect and fit classes; Hero and Section image backgrounds as one `.sphs-bg-<id>` class per asset; per-usage budget), `src/editor/imageCompress.ts` (createImageBitmap + canvas, max 1280 px for images and 1920 px for backgrounds, WebP 0.82/0.72/0.6 with JPEG or PNG fallback, down-scaling until the encoded size is at most 300 KiB, EXIF and appended data dropped by re-encoding, 32x32 average luminance), `AssetEditors.tsx` (upload/choose, image editor, overlay select, Images panel with usage and removal of unused images), Export Readiness size breakdown (text/markup vs embedded images, per image, "each image component embeds its own copy", backgrounds once, unused images not exported).

Scrims: Hero uses a dark scrim (rgba(0,0,0,.55), white text, worst case #737373 = 4.7:1) unless the image luminance is above 0.6 (light scrim) or the author chooses; Sections always use the light scrim (rgba(255,255,255,.9), worst case #e6e6e6) so child components keep their own colours; links and secondary text inside a light scrim use variants guarded at 4.5:1 against #e6e6e6. Both have a solid background-colour fallback.

Validator: `scanExport` reports `embeddedImageCount`/`embeddedImageBytes` separately, so `resourceReferenceCount` still means "external or non-image references" and stays 0; `data-uri-type` rejects every `data:` URI in attributes or CSS that is not base64 PNG/JPEG/WebP (SVG, HTML, non-base64); `image-source` rejects any `<img>` not embedded by Studio; `inline-handler` now inspects attribute names only (escaped alt text mentioning "onerror=" is not a handler; `"onerror=` and `/onload=` without whitespace are now caught). CSP unchanged.

Phase 2 review fixes (non-classic only): accent strips are a straight `::before` clipped by the rounded corners (`position:relative; overflow:hidden`), KPI cards in 2/3-column and grid sections stretch to one height, 2:1 and 1:2 sections align children to the start.

Tests: `tests/assets.test.ts` (schema, signatures, limits, image and background rendering, scrim choice, CSS emitted once, budget per usage, warnings and errors, validator and scanExport), `e2e/assets.spec.ts` (real compressor: WebP, max 1280 px, aspect kept, EXIF marker gone, smaller than the upload and under 300 KiB; Hero background with the same asset; Images panel and size breakdown; exported file with JavaScript disabled: 0 network requests, 0 CSP messages, images decoded; axe and no overflow at 320 and 1280 px; SVG and non-image uploads refused; axe on the image Inspector).

Original plan:
- `page.assets`, `src/core/assets`, `src/editor/imageCompress.ts`, AssetsPanel, `image` component, section/hero image and gradient backgrounds with overlay, `scanExport` split, `data-uri-type` rule, Export Readiness budget breakdown.
- Tests: schema limits (oversize, bad base64, SVG mime refused), dedup by hash, budget maths (per usage, CSS background emitted once), validator accepts only `data:image/(png|jpeg|webp);base64`, `<img>` without alt blocked unless decorative, export of a project at 9.9 MB / 10.1 MB, `zero-data-at-rest` and `data-boundary` with assets present, compressor tested in Playwright (real Canvas): output mime, max dimension, EXIF removed, size reduction; e2e upload > image > export > hash/size match.

### Phase 4: editor UX, templates, audit — IMPLEMENTED, LOCALLY_TESTED

Delivered: grouped top bar (Project, History, Templates, View with Canvas Focus, Export); left sidebar as WAI-ARIA tabs (Page = section presets + outline + inspector, Theme incl. accent, Images, Data, All = every panel stacked; `?panel=` opens a tab); Canvas Focus hides both side columns and gives the preview the full width (works with the 320/768/1024/1440 px switcher); refreshed editor styles (cards, shadows, compact add-component grid, one-column theme selects); natural image usage text; six section presets in `src/core/templates/presets.ts` (hero uses h2 when the page already has an h1); all v0.6 templates refreshed with themes, icons, Hero, Link Cards, Accordion and 2:1 sections, plus the new Team / Department Hub; the Compatibility Baseline is identical to v0.5 and stays classic; `V06_LOCAL_CAPABILITIES` in the capability panel; large projects (more than 512 KB of images) render, validate and compute readiness from a copy that settles 300 ms after typing (measured: about 7 ms per keystroke with about 4.7 MB of images, about 4 ms on an empty project; before the change about 125 ms).

Tests: `tests/phase4.test.ts`, `e2e/editor.spec.ts`; existing e2e specs open `?panel=all` so their stacked-panel flows are unchanged.

Original plan:
- Theme panel polish (visual swatches, preview chips), Section Presets library (hero band, KPI row, link card hub, FAQ accordion, image + text 2:1), Canvas Focus mode, refreshed templates using the new components, editor visual refresh in `styles.css`.
- Update `capabilities.ts`, `docs/research/sharepoint-html-pages.md`, `docs/testing/real-tenant-baseline.md` with the v0.6 tenant checklist, CHANGELOG, IMPLEMENTATION_STATUS, release checklist `docs/testing/v0.6-visual-studio-checklist.md`.
- Tests: templates export-valid in both profiles, axe over editor (Theme panel, Icon picker, Assets panel, presets dialog) and every template export, keyboard-only path for the new panels, 320/768/1024/1440 sweep, adversarial security pass, performance check that a 5 MB-asset project keeps editor typing responsive.

## 8. Evidence classification (`TENANT_VALIDATED_ONCE`, 2026-12-07)

| Construct | Status | Tenant item & evidence |
|---|---|---|
| CSS custom properties with theme tokens | `TENANT_OBSERVED_ONCE` | **PASS** (V06-T01, Run 1, 2026-12-04) |
| System font stacks other than Segoe UI | `TENANT_OBSERVED_ONCE` | **PASS** (V06-T02, Run 1, 2026-12-04) |
| Inline `<svg>` icons | `TENANT_OBSERVED_ONCE` | **PASS** (V06-T03, Run 1, 2026-12-04) |
| `<details>/<summary>` | `TENANT_OBSERVED_ONCE` | **PASS** in view mode / **PARTIAL** in edit mode (V06-T04, Run 1, 2026-12-04) |
| CSS grid `2fr 1fr`, `aspect-ratio`, `object-fit`, `linear-gradient` | `TENANT_OBSERVED_ONCE` | **PASS** (V06-T05, Run 1, 2026-12-04) |
| `<img src="data:image/jpeg\|png;base64">` (no Studio `<meta>` CSP) | `TENANT_OBSERVED_ONCE` | **PASS** after `F-V06-1` / D-046 fix (V06-T06, Run 2, 2026-12-07, 75 KB retest artifact) |
| CSS `background-image:url(data:…)` (no Studio `<meta>` CSP) | `TENANT_OBSERVED_ONCE` | **PASS** after `F-V06-1` / D-046 fix (V06-T07, Run 2, 2026-12-07, dark/light Hero + Section JPEG + scrims) |
| HTML size close to 10 MB with images | `PARTIAL` (`TENANT_OBSERVED_ONCE`) | **PARTIAL** (V06-T08: 9.52 MB upload accepted in Run 1, 2026-12-04; JPEG/PNG render re-verified at ~75 KB in Run 2, 2026-12-07) |

## 9. ADRs

Recorded in `DECISIONS.md` as D-039..D-046 (2026-12-04).

## 10. Owner decisions (2026-12-04)

1. **Icons:** curated Lucide subset (about 60-80 icons) stored as static, allow-listed path definitions in `src/core`; no runtime icon library in exports; Lucide ISC licence attribution added to `THIRD_PARTY_NOTICES.md` together with the icons (Phase 2).
2. **Image limits (encoded bytes):** per asset 1 MB hard, warning over 300 KB; all embedded assets 5 MB hard, warning over 2.5 MB; `image/svg+xml` data URIs strictly disallowed.
3. **Default theme:** projects without `theme` stay `classic` (exact v0.5 look); new projects and upgraded v0.6 templates use `fluent-light`; the SharePoint Compatibility Baseline template is not affected.
