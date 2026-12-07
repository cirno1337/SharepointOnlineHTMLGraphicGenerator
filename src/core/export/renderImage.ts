import { dataUri, DATA_IMAGE_URI, type Asset } from '../assets/schema';
import { flattenComponents, type Component, type Project } from '../project';
import { escapeHtml } from './escape';

/**
 * Embedded images (v0.6 Phase 3, D-043/D-044, D-046): the `image` component and image backgrounds for Hero and Section.
 * Every exported image is a re-encoded PNG/JPEG data URI from `page.assets`; nothing else can become an image source.
 * A background image is emitted once per asset as a CSS class (`.sphs-bg-<id>`); each <img> usage embeds its bytes.
 */

type Image = Extract<Component, { type: 'image' }>;
type Hero = Extract<Component, { type: 'hero' }>;

export type AssetMap = ReadonlyMap<string, Asset>;

export function assetMap(project: Project): AssetMap {
  return new Map((project.page.assets ?? []).map((a) => [a.id, a]));
}

type Section = Extract<Component, { type: 'section' }>;

/** Defense in depth: only an allow-listed raster data URI is ever emitted. */
function safeUri(a: Asset | undefined): string | null {
  if (!a) return null;
  const uri = dataUri(a);
  return DATA_IMAGE_URI.test(uri) ? uri : null;
}
/** The data URI of an asset if it may be exported (PNG/JPEG), otherwise null. */
export const safeImageUri = safeUri;

/** auto: dark scrim (white text) unless the image is measured as light. */
function autoScrim(assetId: string | undefined, assets: AssetMap): 'dark' | 'light' {
  const lum = assetId ? assets.get(assetId)?.luminance : undefined;
  return lum !== undefined && lum > 0.6 ? 'light' : 'dark';
}

/** Hero: an absent overlay means auto (v0.6). */
export function heroScrim(c: Hero, assets: AssetMap): 'dark' | 'light' {
  if (c.overlay === 'dark' || c.overlay === 'light') return c.overlay;
  return autoScrim(c.assetId, assets);
}

/** Section: an absent overlay means light (v0.6 output, every child keeps its colours); auto follows the image (v0.7). */
export function sectionScrim(c: Section, assets: AssetMap): 'dark' | 'light' {
  if (c.overlay === 'dark' || c.overlay === 'auto') return c.overlay === 'dark' ? 'dark' : autoScrim(c.backgroundAssetId, assets);
  return 'light';
}

/**
 * Class names for a hero or section image background, or null when the asset is missing (validation reports it).
 * A focal point other than center adds `sphs-imgbg--f-top|bottom` (v0.7); center adds nothing (v0.6 output).
 */
export function imageBackgroundClasses(assetId: string | undefined, scrim: 'dark' | 'light', assets: AssetMap, focal?: 'top' | 'center' | 'bottom'): string | null {
  if (!assetId || !safeUri(assets.get(assetId))) return null;
  const f = focal === 'top' || focal === 'bottom' ? ` sphs-imgbg--f-${focal}` : '';
  return `sphs-imgbg sphs-imgbg--${scrim} sphs-bg-${assetId}${f}`;
}

/** A split hero that will render its image (layout split + exportable asset). */
export function heroSplitMedia(c: Hero, assets: AssetMap): Asset | null {
  if (c.layout !== 'split' || !c.mediaAssetId) return null;
  const a = assets.get(c.mediaAssetId);
  return a && safeUri(a) ? a : null;
}

/**
 * v0.7 image-background extras, emitted only when used (older pages stay byte-identical): focal points, and readable
 * content on a dark section scrim. On a dark section, headings, paragraphs, links and the export stamp turn white;
 * every other block keeps the page colours, and blocks without their own background get a page-coloured panel.
 */
export const IMAGE_FOCAL_CSS = `
.sphs-imgbg--f-top{background-position:center top}.sphs-imgbg--f-bottom{background-position:center bottom}
`.trim();
export const SECTION_DARK_CSS = `
.sphs-section.sphs-imgbg--dark{--muted:#e6e6e6}
.sphs-section.sphs-imgbg--dark>p a{color:#fff;text-decoration:underline}
.sphs-section.sphs-imgbg--dark>:not(h1):not(h2):not(h3):not(p):not(.sphs-stamp){color:__INK__;--muted:__MUTED__}
.sphs-section.sphs-imgbg--dark>:is(.sphs-scroll,.sphs-timeline,.sphs-accordion,.sphs-linkcards,.sphs-figure,figure,[data-sphs-data],[data-sphs-list-live]){background:__BG__;border-radius:__R__;padding:.75rem}
.sphs-section.sphs-imgbg--dark>* table{min-width:0}
@media (max-width:40rem){.sphs-section.sphs-imgbg--dark>:is(.sphs-scroll,.sphs-timeline,.sphs-accordion,.sphs-linkcards,.sphs-figure,figure,[data-sphs-data],[data-sphs-list-live]){padding:.5rem}}
`.trim();

export function imageBackgroundExtraCss(project: Project): string {
  const assets = assetMap(project);
  const all = flattenComponents(project.page.components);
  const sections = all.filter((c): c is Section => c.type === 'section' && c.background === 'image' && imageBackgroundClasses(c.backgroundAssetId, 'light', assets) !== null);
  const focal = sections.some((c) => c.focal === 'top' || c.focal === 'bottom');
  const dark = sections.some((c) => sectionScrim(c, assets) === 'dark');
  return [focal ? IMAGE_FOCAL_CSS : '', dark ? SECTION_DARK_CSS : ''].filter(Boolean).join('\n');
}

const ASPECT_CLASS: Record<Image['aspect'], string> = { auto: '', '16:9': ' sphs-img--r-16-9', '4:3': ' sphs-img--r-4-3', '1:1': ' sphs-img--r-1-1', '3:1': ' sphs-img--r-3-1' };

export function renderImage(c: Image, assets: AssetMap, editor: boolean): string {
  const a = assets.get(c.assetId);
  const uri = safeUri(a);
  if (!a || !uri) {
    return editor ? '<div class="sphs-section-empty" data-sphs-editor-only="1"><strong>Image</strong><span>Choose or upload an image in the inspector.</span></div>' : '';
  }
  const alt = c.decorative ? '' : c.alt;
  const cls = `sphs-img sphs-img--${c.fit === 'contain' ? 'contain' : 'cover'}${ASPECT_CLASS[c.aspect] ?? ''}`;
  const caption = !c.decorative && c.caption && c.caption.trim() ? `<figcaption>${escapeHtml(c.caption)}</figcaption>` : '';
  return (
    `<figure class="sphs-figure sphs-figure--mw-${c.maxWidth}">` +
    `<img class="${cls}" src="${uri}" alt="${escapeHtml(alt)}" width="${a.width}" height="${a.height}" decoding="async">` +
    `${caption}</figure>`
  );
}

/** Background assets used on the page (each emitted once). */
export function backgroundAssetIds(project: Project): string[] {
  const ids = new Set<string>();
  for (const c of flattenComponents(project.page.components)) {
    if (c.type === 'hero' && c.background === 'image' && c.assetId) ids.add(c.assetId);
    if (c.type === 'section' && c.background === 'image' && c.backgroundAssetId) ids.add(c.backgroundAssetId);
  }
  return [...ids];
}

export function backgroundCss(project: Project, assets: AssetMap): string {
  return backgroundAssetIds(project)
    .flatMap((id) => {
      const uri = safeUri(assets.get(id));
      return uri ? [`.sphs-bg-${id}{background-image:url("${uri}")}`] : [];
    })
    .join('\n');
}

export interface AssetBudgetEntry {
  id: string;
  label: string;
  mime: Asset['mime'];
  width: number;
  height: number;
  /** Encoded bytes of one data URI. */
  uriBytes: number;
  imageUses: number;
  background: boolean;
  /** What this asset adds to the exported HTML. */
  embeddedBytes: number;
}

export interface AssetBudget {
  entries: AssetBudgetEntry[];
  unused: AssetBudgetEntry[];
  embeddedBytes: number;
  storedBytes: number;
}

/** Per-usage budget: each <img> embeds its bytes again; a CSS background is emitted once. */
export function assetBudget(project: Project): AssetBudget {
  const assets = project.page.assets ?? [];
  const uses = new Map<string, number>();
  for (const c of flattenComponents(project.page.components)) {
    const id = c.type === 'image' ? c.assetId : c.type === 'hero' && c.layout === 'split' ? c.mediaAssetId : undefined;
    if (id) uses.set(id, (uses.get(id) ?? 0) + 1);
  }
  const bg = new Set(backgroundAssetIds(project));
  const all = assets.map((a): AssetBudgetEntry => {
    const uriBytes = dataUri(a).length;
    const imageUses = uses.get(a.id) ?? 0;
    const background = bg.has(a.id);
    return { id: a.id, label: a.label || a.id, mime: a.mime, width: a.width, height: a.height, uriBytes, imageUses, background, embeddedBytes: uriBytes * imageUses + (background ? uriBytes : 0) };
  });
  const entries = all.filter((e) => e.embeddedBytes > 0);
  return {
    entries,
    unused: all.filter((e) => e.embeddedBytes === 0),
    embeddedBytes: entries.reduce((n, e) => n + e.embeddedBytes, 0),
    storedBytes: all.reduce((n, e) => n + e.uriBytes, 0),
  };
}

export const IMAGE_CSS = `
.sphs-figure{margin:0;display:flex;flex-direction:column;gap:.4rem;min-width:0;width:100%}
.sphs-figure--mw-narrow{max-width:28rem}.sphs-figure--mw-medium{max-width:42rem}.sphs-figure--mw-full{max-width:100%}
.sphs-img{display:block;width:100%;max-width:100%;height:auto;border-radius:__RL__}
.sphs-img--r-16-9{aspect-ratio:16/9}.sphs-img--r-4-3{aspect-ratio:4/3}.sphs-img--r-1-1{aspect-ratio:1/1}.sphs-img--r-3-1{aspect-ratio:3/1}
.sphs-img--cover{object-fit:cover}.sphs-img--contain{object-fit:contain;background:__SURFACE__}
.sphs-figure figcaption{color:__MUTED__;font-size:.9rem;overflow-wrap:anywhere}
`.trim();

/**
 * Image backgrounds always carry a scrim and a solid fallback colour. Worst cases (text over a pure white or black
 * pixel): white text on the dark scrim composites to #737373 or darker (>= 4.7:1); text on the light scrim composites to
 * #e6e6e6 or lighter, and links and secondary text there use variants guarded at 4.5:1 against #e6e6e6.
 */
export const IMAGE_BG_CSS = `
.sphs-imgbg{position:relative;isolation:isolate;background-size:cover;background-position:center;background-repeat:no-repeat}
.sphs-imgbg::after{content:"";position:absolute;inset:0;z-index:-1;border-radius:inherit}
.sphs-imgbg--dark{background-color:#2b2b2b;color:#fff}.sphs-imgbg--dark::after{background:rgba(0,0,0,.55)}
.sphs-imgbg--light{background-color:__BG__;color:__INK__}.sphs-imgbg--light::after{background:rgba(255,255,255,.9)}
.sphs-imgbg--dark .sphs-btn--primary{background:#fff;border-color:#fff;color:__LINK__}
.sphs-imgbg--dark .sphs-btn--secondary{background:transparent;border-color:#fff;color:#fff}
.sphs-imgbg--dark .sphs-btn:focus-visible{outline-color:#fff}
.sphs-imgbg--light{--muted:__MUTED_SCRIM__}
.sphs-imgbg--light a:not(.sphs-btn):not(.sphs-linkcard){color:__LINK_SCRIM__}
.sphs-imgbg--light .sphs-btn--primary{background:__LINK_SCRIM__;border-color:__LINK_SCRIM__;color:#fff}
.sphs-imgbg--light .sphs-btn--secondary{background:__BG__;border-color:__LINK_SCRIM__;color:__LINK_SCRIM__}
`.trim();

