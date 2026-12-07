import { flattenComponents, isSafeHref, type Component, type Project } from '../project';
import { STUDIO_BUILD } from '../version';
import { snapshotProvider } from '../providers';
import { FRESHNESS_HINT } from '../livedata/constants';
import type { LiveSelector } from '../livedata/selector';
import { compileManifest, type CompiledManifest, safeJsonForScript } from '../livedata/manifest';
import { RUNTIME_SOURCE } from '../livedata/runtime';
import type { DataContext } from '../data/viewModel';
import { isDataComponent } from '../data/binding';
import { compileListManifestEntry, type ListManifestEntry } from '../livedata/list/provider';
import { LIST_RUNTIME_SOURCE } from '../livedata/list/runtime';
import { escapeHtml, formatCell } from './escape';
import { DATA_CSS, renderDataComponent, unapprovedLiveFields } from './renderData';
import { resolveTheme } from '../theme/tokens';
import { applyTokens, themeExtraCss } from '../theme/css';
import type { ChartPalette } from '../data/binding';
import { assetMap, backgroundAssetIds, backgroundCss, IMAGE_BG_CSS, IMAGE_CSS, imageBackgroundClasses, imageBackgroundExtraCss, renderImage, sectionScrim, type AssetMap } from './renderImage';
import { isRichCallout, isRichKpi, renderAccordion, renderHero, renderLinkCards, renderRichCallout, renderRichKpi, visualCss, visualUse } from './renderVisual';

/**
 * Content-Security-Policy delivered via <meta http-equiv>. Every directive is justified in
 * docs/security/csp.md. Changing this string is a security decision: update that document,
 * DECISIONS.md and the pinned test in tests/tenant.test.ts together.
 */
export const EXPORT_CSP = "default-src 'none'; style-src 'unsafe-inline'; img-src data:";
/** Static Safe profile: no script of any kind. Identical to the original policy. */
export const STATIC_CSP = EXPORT_CSP;
/**
 * Interactive Safe profile (experimental). The only change from Static Safe is `script-src 'unsafe-inline'`,
 * the smallest change found to let the LiveData runtime run in one tenant (lab LD-04: Studio's static policy
 * blocked the inline script; adding this directive fixed it). `unsafe-inline` allows ANY inline script in the
 * document, so the export validator requires the only executable script to be Studio's own runtime. Not
 * claimed to work in other tenants. No connect-src, frame-src, external script/style or unsafe-eval.
 */
export const INTERACTIVE_CSP = "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data:";

/** Attribution for embedded icon geometry (Lucide ISC; Feather-derived icons MIT). Emitted only when a page has icons. */
export const ICON_NOTICE = '<!-- Icons: Lucide (ISC License, https://lucide.dev/license); some icons derived from Feather (MIT). -->';

/** Values only known at export time. The editor preview renders without them. */
export interface RenderContext {
  exportedAt: string; // ISO 8601 UTC
  studioBuild: string;
}

export function exportContext(now: Date = new Date()): RenderContext {
  return { exportedAt: now.toISOString(), studioBuild: STUDIO_BUILD };
}

const CSS = `
:root{--accent:__ACCENT__;--ink:__INK__;--muted:__MUTED__;--line:__LINE__;--surface:__SURFACE__}
*{box-sizing:border-box}
body{margin:0;font-family:__FONT__;color:var(--ink);background:__BG__;line-height:1.5}
main{max-width:64rem;margin:0 auto;padding:__MAIN_PAD__;display:flex;flex-direction:column;gap:__MAIN_GAP__}
h1,h2,h3{margin:0;line-height:1.25}
h1{font-size:2rem;border-bottom:4px solid var(--accent);padding-bottom:.5rem}
h2{font-size:1.5rem}h3{font-size:1.2rem}
p{margin:0;max-width:70ch;white-space:pre-line}
.sphs-kpi{display:inline-flex;flex-direction:column;gap:.25rem;align-self:flex-start;min-width:12rem;padding:1rem 1.25rem;border:1px solid var(--line);border-left:6px solid var(--accent);border-radius:__R__;background:var(--surface)}
.sphs-kpi__label{color:var(--muted);font-size:.95rem}
.sphs-kpi__value{font-size:2.25rem;line-height:1.1}
.sphs-callout{padding:.9rem 1.1rem;border:1px solid var(--line);border-left:6px solid var(--accent);border-radius:__R__;background:var(--surface);white-space:pre-line}
.sphs-callout--warning{border-left-color:__WARNING__}
.sphs-callout--success{border-left-color:__SUCCESS__}
.sphs-scroll{overflow-x:auto}
.sphs-scroll:focus-visible,a:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
table{border-collapse:collapse;width:100%;min-width:20rem}
caption{text-align:left;font-weight:600;padding:.5rem 0}
th,td{border:1px solid var(--line);padding:.5rem .75rem;text-align:left;vertical-align:top}
thead th{background:var(--surface)}
p,td,th,caption,.sphs-callout,.sphs-kpi__label,.sphs-kpi__value,.sphs-stamp dd,a{overflow-wrap:anywhere}
.sphs-kpi__value{min-width:0}
a{color:__LINK__}
.sphs-stamp{margin:0;padding-top:1rem;border-top:1px solid var(--line);color:var(--muted);font-size:.85rem}
.sphs-stamp div{display:flex;gap:.5rem;flex-wrap:wrap}
.sphs-stamp dt{font-weight:600}.sphs-stamp dd{margin:0}
`.trim();

/** Only added to Interactive Safe exports that contain a Live KPI, so Static Safe output is unchanged. */
const LIVE_CSS = `
.sphs-live{gap:.4rem}
.sphs-live__badge{align-self:flex-start;padding:.1rem .5rem;border:1px solid __WARNING__;border-radius:999px;font-size:.8rem;font-weight:600}
.sphs-live__meta,.sphs-live__hint,.sphs-live__diag,.sphs-live__refresh-status,.sphs-live__threshold{color:var(--muted);font-size:.85rem}
.sphs-live__message{font-size:.95rem}
.sphs-live[data-sphs-state="error"] .sphs-live__message{font-weight:600}
.sphs-live--warning{border-left-color:__WARNING__}
.sphs-live--critical{border-left-color:__DANGER__}
.sphs-live__threshold{font-weight:600}
.sphs-live__refresh{align-self:flex-start;padding:.35rem .8rem;border:1px solid var(--accent);border-radius:__R__;background:__BG__;color:__LINK__;font:inherit;cursor:pointer}
.sphs-live__refresh:disabled{opacity:.6;cursor:default}
.sphs-live__refresh:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
.sphs-live [hidden]{display:none}
.sphs-live__diag,.sphs-live__hint,.sphs-live__meta,.sphs-live__message,.sphs-live__refresh-status{overflow-wrap:anywhere}
`.trim();

const LAYOUT_CSS = `
.sphs-section{display:grid;grid-template-columns:minmax(0,1fr);width:100%;max-width:100%;min-width:0;border-radius:__RL__}
.sphs-section>*{min-width:0}
.sphs-section--container,.sphs-section--stack{grid-template-columns:minmax(0,1fr)}
.sphs-section--columns-2{grid-template-columns:repeat(2,minmax(0,1fr))}
.sphs-section--columns-3{grid-template-columns:repeat(3,minmax(0,1fr))}
.sphs-section--grid{grid-template-columns:repeat(auto-fit,minmax(min(100%,15rem),1fr))}
.sphs-section--gap-compact{gap:.75rem}.sphs-section--gap-normal{gap:1.25rem}.sphs-section--gap-spacious{gap:2rem}
.sphs-section--pad-none{padding:0}.sphs-section--pad-compact{padding:.75rem}.sphs-section--pad-normal{padding:1.25rem}.sphs-section--pad-spacious{padding:1.75rem}
.sphs-section--mw-narrow{max-width:42rem;margin-inline:auto}.sphs-section--mw-medium{max-width:64rem;margin-inline:auto}.sphs-section--mw-wide{max-width:80rem;margin-inline:auto}.sphs-section--mw-full{max-width:100%}
.sphs-section--align-center{text-align:center;justify-items:center}
.sphs-section--align-center .sphs-kpi{align-self:center}
.sphs-section--bg-surface{background:var(--surface)}.sphs-section--bg-subtle{background:__SUBTLE__}.sphs-section--bg-accent{background:__ACCENT_SOFT__}
.sphs-section--border-subtle{border:1px solid var(--line)}.sphs-section--border-accent{border:1px solid var(--line);border-top:4px solid var(--accent)}
.sphs-section .sphs-kpi{min-width:min(12rem,100%);width:100%}
@media (max-width:56rem){.sphs-section--columns-3{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media (max-width:44rem){.sphs-section--columns-2,.sphs-section--columns-3{grid-template-columns:minmax(0,1fr)}}
`.trim();

const EDITOR_SECTION_CSS = `
.sphs-section-empty{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:.75rem;padding:1rem;border:2px dashed var(--line);border-radius:__R__;background:__SUBTLE__;color:var(--muted)}
.sphs-section-empty__btn{display:inline-block;padding:.25rem .65rem;border:1px solid var(--accent);border-radius:__R__;color:var(--accent);font-size:.9rem;font-weight:600;background:__BG__}
`.trim();

/**
 * Editor preview only (v0.7, D-047): hover affordance for click-to-select. Never part of an export; the outline of
 * the selected block is added by the editor itself.
 */
export const EDITOR_SELECT_CSS = `
[data-sphs-editor-id]{cursor:pointer}
[data-sphs-editor-id]:hover:not(:has([data-sphs-editor-id]:hover)){outline:2px dashed var(--accent);outline-offset:2px}
`.trim();

/** Ids that may appear in a data-sphs-editor-id attribute (component ids are generated; anything else is skipped). */
export const EDITOR_ID_RE = /^[A-Za-z0-9_-]{1,64}$/;

/**
 * Adds `data-sphs-editor-id` to the first start tag of a component's HTML (editor preview only). Leaves the HTML
 * unchanged when it is empty, does not start with an element, or the id is not a plain generated id.
 */
export function withEditorId(html: string, id: string): string {
  if (!EDITOR_ID_RE.test(id)) return html;
  const m = /^(\s*<[A-Za-z][A-Za-z0-9-]*)(?=[\s>/])/.exec(html);
  if (!m) return html;
  return `${m[1]} data-sphs-editor-id="${id}"${html.slice(m[0].length)}`;
}

const TIMELINE_CSS = `
.sphs-timeline{display:flex;flex-direction:column;gap:.75rem;min-width:0}
.sphs-timeline__title{font-size:1.1rem;font-weight:600}
.sphs-timeline__list{list-style:none;margin:0;padding:0 0 0 1.25rem;border-left:3px solid var(--line);display:flex;flex-direction:column;gap:1rem}
.sphs-timeline__step{position:relative;padding:.75rem 1rem;border:1px solid var(--line);border-radius:__R__;background:__BG__}
.sphs-timeline__head{display:flex;flex-wrap:wrap;gap:.4rem .75rem;align-items:baseline;justify-content:space-between}
.sphs-timeline__badge{display:inline-block;padding:.05rem .5rem;border:1px solid currentColor;border-radius:999px;font-size:.8rem;font-weight:600}
.sphs-timeline__step--complete{border-left:5px solid __SUCCESS__}
.sphs-timeline__step--in-progress{border-left:5px solid var(--accent)}
.sphs-timeline__step--blocked{border-left:5px solid __DANGER__}
.sphs-timeline__date{color:var(--muted);font-size:.85rem}
.sphs-timeline__desc{margin-top:.35rem;color:var(--ink)}
`.trim();

interface RenderOptions {
  interactive: boolean;
  manifest: CompiledManifest | null;
  /** data source id -> index of its list entry in the combined manifest */
  listIndex: Map<string, number>;
  dataSources: Project['page']['dataSources'];
  data: DataContext | undefined;
  lang: string;
  /** Theme chart palette for charts that do not choose one ('default' leaves components untouched). */
  chartPalette: ChartPalette;
  assets: AssetMap;
  /** v0.7 click-to-select: editor preview only, never an export. */
  editorSelect: boolean;
}

function domId(id: string): string {
  return `sphs-${id.replace(/[^A-Za-z0-9_-]/g, '_')}`;
}

/** Selector data attributes. A removed positional selector is emitted as "unsupported" (validation blocks that export). */
function selectorAttrs(sel: LiveSelector): string[] {
  if (sel.type !== 'label-adjacent') return ['data-sphs-selector="unsupported"'];
  return [
    'data-sphs-selector="label-adjacent"',
    `data-sphs-label="${escapeHtml(sel.label).replace(/\r/g, '&#13;')}"`,
    `data-sphs-match-col="${sel.matchColumn}"`,
    `data-sphs-value-offset="${sel.valueOffset}"`,
    `data-sphs-case="${sel.caseSensitive ? 1 : 0}"`,
    `data-sphs-trim="${sel.trim ? 1 : 0}"`,
    `data-sphs-allow-empty="${sel.allowEmptyValue ? 1 : 0}"`,
  ];
}

function renderLiveKpi(c: Extract<Component, { type: 'liveKpi' }>, opts: RenderOptions): string {
  const label = escapeHtml(c.label);
  if (!opts.interactive) {
    // Static Safe cannot run the runtime: show an honest placeholder (validation also blocks export).
    return `<div class="sphs-kpi"><span class="sphs-kpi__label">${label}</span><strong class="sphs-kpi__value">—</strong><span>Live data requires the Interactive Safe profile.</span></div>`;
  }
  const index = opts.manifest?.indexBySourceId.get(c.sourceId);
  const attrs: string[] = [
    'data-sphs-live="kpi"',
    `data-sphs-source="${index === undefined ? -1 : index}"`,
    `data-sphs-sheet="${escapeHtml(c.worksheet)}"`,
    ...selectorAttrs(c.selector),
    `data-sphs-format="${c.numberFormat}"`,
    `data-sphs-show-loaded="${c.showLoadedAt ? 1 : 0}"`,
    `data-sphs-show-refresh="${c.showRefresh ? 1 : 0}"`,
  ];
  if (c.prefix) attrs.push(`data-sphs-prefix="${escapeHtml(c.prefix)}"`);
  if (c.suffix) attrs.push(`data-sphs-suffix="${escapeHtml(c.suffix)}"`);
  if (c.emptyText) attrs.push(`data-sphs-empty-text="${escapeHtml(c.emptyText)}"`);
  if (c.errorText) attrs.push(`data-sphs-error-text="${escapeHtml(c.errorText)}"`);
  if (c.warnAt !== undefined) attrs.push(`data-sphs-warn="${c.warnAt}"`);
  if (c.criticalAt !== undefined) attrs.push(`data-sphs-critical="${c.criticalAt}"`);
  if (c.fallback) {
    attrs.push(`data-sphs-fallback-value="${escapeHtml(c.fallback.value)}"`);
    if (c.fallback.importedAt) attrs.push(`data-sphs-fallback-at="${escapeHtml(c.fallback.importedAt)}"`);
  }
  const lid = domId(c.id);
  return (
    `<section class="sphs-kpi sphs-live" role="group" ${attrs.join(' ')} aria-labelledby="${lid}-label">` +
    `<span class="sphs-kpi__label" id="${lid}-label">${label}</span>` +
    `<strong class="sphs-kpi__value">—</strong>` +
    `<span class="sphs-live__badge" hidden></span>` +
    `<span class="sphs-live__threshold" hidden></span>` +
    `<span class="sphs-live__meta" hidden></span>` +
    `<span class="sphs-live__message" role="status">Loading live data…</span>` +
    `<span class="sphs-live__diag" hidden></span>` +
    `<button type="button" class="sphs-live__refresh" hidden>Refresh data</button>` +
    `<span class="sphs-live__refresh-status" role="status" aria-live="polite"></span>` +
    `<small class="sphs-live__hint">${escapeHtml(FRESHNESS_HINT)}</small>` +
    `</section>`
  );
}

function kpiValue(c: Extract<Component, { type: 'kpi' }>): string {
  if (c.binding) {
    const r = snapshotProvider.resolve(c.binding);
    if (r.ok && r.value.kind === 'scalar') return formatCell(r.value.value);
  }
  return c.value;
}

function tableData(c: Extract<Component, { type: 'table' }>) {
  if (c.binding) {
    const r = snapshotProvider.resolve(c.binding);
    if (r.ok && r.value.kind === 'table') return { columns: r.value.columns, rows: r.value.rows };
  }
  return { columns: c.columns, rows: c.rows };
}

function renderComponent(c: Component, ctx: RenderContext | undefined, opts: RenderOptions): string {
  const html = renderComponentHtml(c, ctx, opts);
  return opts.editorSelect ? withEditorId(html, c.id) : html;
}

function renderComponentHtml(c: Component, ctx: RenderContext | undefined, opts: RenderOptions): string {
  if (isDataComponent(c)) {
    const themed = c.type === 'dataChart' && !c.chart.palette && opts.chartPalette !== 'default' ? { ...c, chart: { ...c.chart, palette: opts.chartPalette } } : c;
    return renderDataComponent(themed, opts.dataSources, opts.data, opts.lang, { interactive: opts.interactive, listIndex: opts.listIndex });
  }
  switch (c.type) {
    case 'liveKpi':
      return renderLiveKpi(c, opts);
    case 'heading':
      return `<h${c.level}>${escapeHtml(c.text)}</h${c.level}>`;
    case 'text':
      return `<p>${escapeHtml(c.text)}</p>`;
    case 'callout':
      if (isRichCallout(c)) return renderRichCallout(c);
      return `<aside class="sphs-callout sphs-callout--${c.tone}" role="note"><p>${escapeHtml(c.text)}</p></aside>`;
    case 'link':
      // Defense in depth: the schema already rejects unsafe hrefs; never emit one as a link.
      return isSafeHref(c.href)
        ? `<p><a href="${escapeHtml(c.href)}" rel="noopener noreferrer">${escapeHtml(c.text)}</a></p>`
        : `<p>${escapeHtml(c.text)}</p>`;
    case 'stamp': {
      const when = ctx ? `<time datetime="${escapeHtml(ctx.exportedAt)}">${escapeHtml(ctx.exportedAt)}</time>` : '(set at export time)';
      const build = ctx ? escapeHtml(ctx.studioBuild) : '(set at export time)';
      return `<dl class="sphs-stamp"><div><dt>Exported:</dt><dd>${when}</dd></div><div><dt>Studio build:</dt><dd>${build}</dd></div></dl>`;
    }
    case 'hero':
      return renderHero(c, opts.assets);
    case 'image':
      return renderImage(c, opts.assets, opts.data?.target === 'editor');
    case 'linkCards':
      return renderLinkCards(c);
    case 'accordion':
      return renderAccordion(c);
    case 'kpi':
      if (isRichKpi(c)) return renderRichKpi(c, c.prefix + kpiValue(c) + c.suffix);
      return `<div class="sphs-kpi"><span class="sphs-kpi__label">${escapeHtml(c.label)}</span><strong class="sphs-kpi__value">${escapeHtml(c.prefix + kpiValue(c) + c.suffix)}</strong></div>`;
    case 'table': {
      const { columns, rows } = tableData(c);
      const head = columns.map((h) => `<th scope="col">${escapeHtml(h)}</th>`).join('');
      const body = rows
        .map((r) => `<tr>${columns.map((_, i) => `<td>${escapeHtml(formatCell(r[i] ?? null))}</td>`).join('')}</tr>`)
        .join('');
      return `<div class="sphs-scroll" role="region" aria-label="${escapeHtml(c.caption || 'Data table')}" tabindex="0"><table><caption>${escapeHtml(c.caption)}</caption><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table></div>`;
    }
    case 'timeline': {
      const statusLabel = { pending: 'Pending', 'in-progress': 'In progress', complete: 'Complete', blocked: 'Blocked' } as const;
      const items = c.steps
        .map((s, i) => {
          const st = Object.prototype.hasOwnProperty.call(statusLabel, s.status) ? s.status : 'pending';
          return (
            `<li class="sphs-timeline__step sphs-timeline__step--${st}">` +
            `<div class="sphs-timeline__head"><strong>${i + 1}. ${escapeHtml(s.title)}</strong><span class="sphs-timeline__badge">${statusLabel[st]}</span></div>` +
            (s.date ? `<div class="sphs-timeline__date">${escapeHtml(s.date)}</div>` : '') +
            (s.description ? `<p class="sphs-timeline__desc">${escapeHtml(s.description)}</p>` : '') +
            `</li>`
          );
        })
        .join('');
      const tid = domId(c.id);
      return `<section class="sphs-timeline" aria-labelledby="${tid}-cap"><div class="sphs-timeline__title" id="${tid}-cap">${escapeHtml(c.caption)}</div><ol class="sphs-timeline__list">${items}</ol></section>`;
    }
    case 'section': {
      const cls = [
        'sphs-section',
        `sphs-section--${c.layout}`,
        `sphs-section--gap-${c.gap}`,
        `sphs-section--pad-${c.padding}`,
        `sphs-section--mw-${c.maxWidth}`,
        `sphs-section--align-${c.align}`,
        `sphs-section--bg-${c.background}`,
        `sphs-section--border-${c.border}`,
        ...(c.background === 'image' ? [imageBackgroundClasses(c.backgroundAssetId, sectionScrim(c, opts.assets), opts.assets, c.focal) ?? ''] : []),
      ].filter(Boolean).join(' ');
      const aria = c.title.trim() ? ` aria-label="${escapeHtml(c.title.trim())}"` : '';
      const inner =
        c.children.length === 0 && opts.data?.target === 'editor'
          ? '<div class="sphs-section-empty" data-sphs-editor-only="1"><strong>Empty section</strong><span class="sphs-section-empty__btn">Add component</span></div>'
          : c.children.map((ch) => renderComponent(ch, ctx, opts)).join('\n');
      return `<section class="${escapeHtml(cls)}"${aria}>\n${inner}\n</section>`;
    }
  }
}

/**
 * Render a project to a single self-contained HTML document.
 * - zero scripts, zero network references, zero editor state
 * - all user and workbook text is HTML-escaped
 */
export interface RenderPageOptions {
  /** VITE_EXPERIMENTAL_LIST_LIVE: without it no List LiveData manifest entry or runtime is emitted (audit M2). */
  listLive?: boolean;
  /**
   * v0.7 click-to-select (D-047): adds data-sphs-editor-id and the hover CSS. Honoured only for the editor target, so an
   * export can never carry it; off by default so the frozen editor goldens stay byte-identical.
   */
  editorSelect?: boolean;
}

export function renderPage(project: Project, ctx?: RenderContext, data?: DataContext, renderOpts: RenderPageOptions = {}): string {
  const { page } = project;
  const theme = resolveTheme(page.theme, page.accent);
  const lang = /^[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,8})*$/.test(page.lang) ? page.lang : 'en';
  const interactive = page.exportProfile === 'interactive-safe';
  const all = flattenComponents(page.components);
  const liveIds = new Set(all.flatMap((c) => (c.type === 'liveKpi' ? [c.sourceId] : [])));
  const hasLive = liveIds.size > 0 || all.some((c) => c.type === 'liveKpi');
  const manifest = interactive && hasLive ? compileManifest(page.liveSources, liveIds) : null;
  // EXPERIMENTAL List LiveData: one minimum manifest entry per used list source, appended after the Excel entries
  const listEntries: ListManifestEntry[] = [];
  const listIndex = new Map<string, number>();
  if (interactive && renderOpts.listLive === true && !(data && data.target === 'editor')) {
    for (const c of all) {
      if (!isDataComponent(c) || c.binding.mode !== 'live' || listIndex.has(c.binding.dataSourceId)) continue;
      const src = page.dataSources.find((d) => d.id === c.binding.dataSourceId);
      const e = src && unapprovedLiveFields(c, src).length === 0 ? compileListManifestEntry(src) : null;
      if (!e) continue;
      listIndex.set(c.binding.dataSourceId, (manifest?.entries.length ?? 0) + listEntries.length);
      listEntries.push(e);
    }
  }
  const hasListLive = listEntries.length > 0;
  const opts: RenderOptions = { interactive, manifest, listIndex, dataSources: page.dataSources, data, lang, chartPalette: theme.tokens.chartPalette, assets: assetMap(project), editorSelect: data?.target === 'editor' && renderOpts.editorSelect === true };
  const body = page.components.map((c) => renderComponent(c, ctx, opts)).join('\n');
  const hasSections = all.some((c) => c.type === 'section');
  const hasTimelines = all.some((c) => c.type === 'timeline');
  const visual = visualUse(all, opts.assets);
  const hasIcons = all.some((c) => 'icon' in c && c.icon !== undefined) || all.some((c) => c.type === 'linkCards');
  const extra = themeExtraCss(theme, { data: all.some(isDataComponent), sections: hasSections, timelines: hasTimelines, live: interactive && (hasLive || hasListLive), linkCards: visual.linkCards, accordion: visual.accordion, calloutTones: visual.callout });
  const bgCss = backgroundAssetIds(project).length > 0 ? backgroundCss(project, opts.assets) : '';
  const hasEmbeddedImages = bgCss.length > 0 || body.includes('src="data:image/');
  const vcss = [visualCss(visual, hasIcons), all.some((c) => c.type === 'image') ? IMAGE_CSS : '', bgCss ? [IMAGE_BG_CSS, bgCss, imageBackgroundExtraCss(project)].filter(Boolean).join('\n') : ''].filter(Boolean).join('\n');
  const cssTemplate =
    CSS +
    (interactive && (hasLive || hasListLive) ? `\n${LIVE_CSS}` : '') +
    (all.some(isDataComponent) ? `\n${DATA_CSS}` : '') +
    (hasSections ? `\n${LAYOUT_CSS}` : '') +
    (hasSections && data?.target === 'editor' ? `\n${EDITOR_SECTION_CSS}` : '') +
    (opts.editorSelect ? `\n${EDITOR_SELECT_CSS}` : '') +
    (hasTimelines ? `\n${TIMELINE_CSS}` : '') +
    (vcss ? `\n${vcss}` : '') +
    (extra ? `\n${extra}` : '');
  const css = applyTokens(cssTemplate, theme.tokens);
  let manifestTag = manifest?.scriptTag ?? '';
  if (hasListLive) {
    const all = [...(manifest?.entries.map((e) => ({ spItemUrl: e.spItemUrl, fileName: e.fileName })) ?? []), ...listEntries.map((e) => ({ kind: e.kind, spItemUrl: e.spItemUrl, webUrl: e.webUrl, listId: e.listId }))];
    manifestTag = `<script type="application/json" class="ka-livedata-manifest">${safeJsonForScript(all)}</script>`;
  }
  const runtimes = [interactive && hasLive ? `<script>\n${RUNTIME_SOURCE}\n</script>` : '', hasListLive ? `<script>\n${LIST_RUNTIME_SOURCE}\n</script>` : ''].filter(Boolean);
  const scripts = runtimes.length > 0 ? `\n${manifestTag}\n${runtimes.join('\n')}` : '';
  const cspMeta = hasEmbeddedImages ? '' : `\n<meta http-equiv="Content-Security-Policy" content="${interactive ? INTERACTIVE_CSP : STATIC_CSP}">`;
  return `<!doctype html>
<html lang="${escapeHtml(lang)}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">${cspMeta}
<meta name="generator" content="SharePoint HTML Studio">${body.includes('<svg class="sphs-icon') ? `\n${ICON_NOTICE}` : ''}
<title>${escapeHtml(page.title)}</title>
<style>
${css}
</style>
</head>
<body>
<main>
${body}
</main>${scripts}
</body>
</html>
`;
}
