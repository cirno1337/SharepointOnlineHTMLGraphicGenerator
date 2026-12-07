import { renderIcon } from '../icons/catalog';
import { isSafeHref, linkKind, type Component } from '../project';
import { escapeHtml } from './escape';
import { heroScrim, heroSplitMedia, imageBackgroundClasses, safeImageUri, type AssetMap } from './renderImage';

/**
 * v0.6 Phase 2 page-building components: Hero, Link Cards, Accordion and the optional KPI/Callout extras. All are
 * script-free (Static Safe), escape every text, emit links only through the URL allow-list and icons only from the
 * curated catalog. CSS blocks are added to an export only when the page uses them, so older pages stay unchanged.
 */

type Hero = Extract<Component, { type: 'hero' }>;
type LinkCards = Extract<Component, { type: 'linkCards' }>;
type Accordion = Extract<Component, { type: 'accordion' }>;
type Kpi = Extract<Component, { type: 'kpi' }>;
type Callout = Extract<Component, { type: 'callout' }>;

const domId = (id: string) => `sphs-${id.replace(/[^A-Za-z0-9_-]/g, '_')}`;
const nonEmpty = (s: string | undefined): s is string => typeof s === 'string' && s.trim().length > 0;

export function renderHero(c: Hero, assets: AssetMap = new Map()): string {
  const id = domId(c.id);
  const level = c.level === 2 ? 2 : 1;
  const imageClasses = c.background === 'image' ? imageBackgroundClasses(c.assetId, heroScrim(c, assets), assets) : null;
  // a missing image falls back to the gradient (validation reports hero-image-missing)
  const bg = imageClasses ? `image ${imageClasses}` : c.background === 'accent' || c.background === 'surface' ? c.background : 'gradient';
  const align = c.align === 'center' ? 'center' : 'left';
  const icon = renderIcon(c.icon);
  // v0.7 split layout: an <img> beside the text; without a usable image the hero stays stacked (validation warns)
  const m = heroSplitMedia(c, assets);
  const uri = m ? safeImageUri(m) : null;
  const split = m && uri ? ` sphs-hero--split${c.mediaSide === 'start' ? ' sphs-hero--media-start' : ''}` : '';
  const media =
    m && uri
      ? `<figure class="sphs-hero__media"><img class="sphs-hero__img" src="${uri}" alt="${c.mediaDecorative ? '' : escapeHtml(c.mediaAlt ?? '')}" width="${m.width}" height="${m.height}" decoding="async"></figure>`
      : '';
  const ctas = c.cta
    .filter((a) => nonEmpty(a.text))
    .slice(0, 2)
    .map((a, i) => {
      const cls = `sphs-btn sphs-btn--${i === 0 ? 'primary' : 'secondary'}`;
      return isSafeHref(a.href) ? `<a class="${cls}" href="${escapeHtml(a.href)}" rel="noopener noreferrer">${escapeHtml(a.text)}</a>` : `<span class="${cls}">${escapeHtml(a.text)}</span>`;
    });
  return (
    `<section class="${escapeHtml(`sphs-hero sphs-hero--${bg} sphs-hero--${align}${split}`)}" aria-labelledby="${id}-t"><div class="sphs-hero__inner">` +
    (icon ? `<span class="sphs-hero__icon">${icon}</span>` : '') +
    (nonEmpty(c.eyebrow) ? `<p class="sphs-hero__eyebrow">${escapeHtml(c.eyebrow)}</p>` : '') +
    `<h${level} class="sphs-hero__title" id="${id}-t">${escapeHtml(c.title)}</h${level}>` +
    (nonEmpty(c.subtitle) ? `<p class="sphs-hero__subtitle">${escapeHtml(c.subtitle)}</p>` : '') +
    (ctas.length ? `<div class="sphs-hero__actions">${ctas.join('')}</div>` : '') +
    `</div>${media}</section>`
  );
}

export function renderLinkCards(c: LinkCards): string {
  const id = domId(c.id);
  const title = nonEmpty(c.title) ? `<div class="sphs-linkcards__title" id="${id}-t">${escapeHtml(c.title)}</div>` : '';
  const items = c.items
    .map((it) => {
      const icon = renderIcon(it.icon);
      const inner =
        (icon ? `<span class="sphs-linkcard__icon">${icon}</span>` : '') +
        `<span class="sphs-linkcard__title">${escapeHtml(it.title)}</span>` +
        (nonEmpty(it.description) ? `<span class="sphs-linkcard__desc">${escapeHtml(it.description)}</span>` : '');
      if (!isSafeHref(it.href)) return `<li><div class="sphs-linkcard">${inner}</div></li>`;
      const external = linkKind(it.href) === 'external';
      const go = `<span class="sphs-linkcard__go">${renderIcon(external ? 'arrow-up-right' : 'arrow-right')}${external ? '<span class="sphs-vh">(external site)</span>' : ''}</span>`;
      return `<li><a class="sphs-linkcard" href="${escapeHtml(it.href)}" rel="noopener noreferrer">${inner}${go}</a></li>`;
    })
    .join('');
  const label = title ? ` aria-labelledby="${id}-t"` : ' aria-label="Links"';
  return `<section class="sphs-linkcards"${label}>${title}<ul class="sphs-linkcards__list sphs-linkcards--c${c.columns}" role="list">${items}</ul></section>`;
}

export function renderAccordion(c: Accordion): string {
  const id = domId(c.id);
  const title = nonEmpty(c.title) ? `<div class="sphs-accordion__title" id="${id}-t">${escapeHtml(c.title)}</div>` : '';
  const items = c.items
    .map(
      (it) =>
        `<details class="sphs-accordion__item"${it.open ? ' open' : ''}><summary class="sphs-accordion__summary">${escapeHtml(it.summary)}</summary>` +
        (nonEmpty(it.body) ? `<div class="sphs-accordion__body"><p>${escapeHtml(it.body)}</p></div>` : '') +
        `</details>`,
    )
    .join('');
  return `<section class="sphs-accordion"${title ? ` aria-labelledby="${id}-t"` : ' aria-label="Questions and answers"'}>${title}${items}</section>`;
}

export function isRichKpi(c: Kpi): boolean {
  return c.icon !== undefined || nonEmpty(c.badge) || c.trend !== undefined || nonEmpty(c.trendLabel) || typeof c.progress === 'number';
}

const TREND_TEXT = { up: 'Up', down: 'Down', flat: 'No change' } as const;
const TREND_ICON = { up: 'trending-up', down: 'trending-down', flat: 'minus' } as const;

/** KPI with v0.6 extras. Meaning is never colour-only: trend and progress always carry visible text. */
export function renderRichKpi(c: Kpi, value: string): string {
  const icon = renderIcon(c.icon);
  const top = icon || nonEmpty(c.badge) ? `<span class="sphs-kpi__top">${icon ? `<span class="sphs-kpi__icon">${icon}</span>` : ''}${nonEmpty(c.badge) ? `<span class="sphs-kpi__badge">${escapeHtml(c.badge)}</span>` : ''}</span>` : '';
  let trend = '';
  if (c.trend || nonEmpty(c.trendLabel)) {
    const dir = c.trend ?? 'flat';
    const text = nonEmpty(c.trendLabel) ? c.trendLabel : TREND_TEXT[dir];
    trend = `<span class="sphs-kpi__trend sphs-kpi__trend--${dir}">${c.trend ? renderIcon(TREND_ICON[dir]) : ''}<span>${escapeHtml(text)}</span></span>`;
  }
  let progress = '';
  if (typeof c.progress === 'number' && Number.isFinite(c.progress)) {
    const p = Math.min(100, Math.max(0, c.progress));
    const step = Math.round(p / 5) * 5;
    const shown = Number.isInteger(p) ? String(p) : p.toFixed(1);
    progress = `<span class="sphs-kpi__progress"><span class="sphs-kpi__bar" aria-hidden="true"><span class="sphs-kpi__fill sphs-p-${step}"></span></span><span class="sphs-kpi__progress-text">${shown}% complete</span></span>`;
  }
  return (
    `<div class="sphs-kpi sphs-kpi--rich">${top}<span class="sphs-kpi__label">${escapeHtml(c.label)}</span>` +
    `<strong class="sphs-kpi__value">${escapeHtml(value)}</strong>${trend}${progress}</div>`
  );
}

type DataKpi = Extract<Component, { type: 'dataKpi' }>;

/** v0.8 (D-055): a data KPI with an icon, a badge or a target uses the rich KPI structure; otherwise today's markup. */
export function isRichDataKpi(c: DataKpi): boolean {
  return c.icon !== undefined || nonEmpty(c.badge) || c.target !== undefined;
}

/** The icon and badge row of a rich KPI ('' when it has neither). Configuration only, never data. */
export function kpiTopHtml(iconName: string | undefined, badge: string | undefined): string {
  const icon = renderIcon(iconName);
  return icon || nonEmpty(badge) ? `<span class="sphs-kpi__top">${icon ? `<span class="sphs-kpi__icon">${icon}</span>` : ''}${nonEmpty(badge) ? `<span class="sphs-kpi__badge">${escapeHtml(badge)}</span>` : ''}</span>` : '';
}

/** A progress bar (decorative, hidden from assistive technology) plus its visible text. `p` is clamped to 0–100. */
export function kpiProgressHtml(p: number, text: string): string {
  const step = Math.round(Math.min(100, Math.max(0, p)) / 5) * 5;
  return `<span class="sphs-kpi__progress"><span class="sphs-kpi__bar" aria-hidden="true"><span class="sphs-kpi__fill sphs-p-${step}"></span></span><span class="sphs-kpi__progress-text">${escapeHtml(text)}</span></span>`;
}

export function isRichCallout(c: Callout): boolean {
  return nonEmpty(c.title) || c.icon !== undefined;
}

const TONE_LABEL = { info: 'Note', warning: 'Warning', success: 'Success', error: 'Error', neutral: 'Note' } as const;

export function renderRichCallout(c: Callout): string {
  const icon = renderIcon(c.icon);
  const tone = TONE_LABEL[c.tone] ?? 'Note';
  return (
    `<aside class="sphs-callout sphs-callout--${c.tone} sphs-callout--rich" role="note">` +
    (icon ? `<span class="sphs-callout__icon">${icon}</span>` : '') +
    `<div class="sphs-callout__content">` +
    (nonEmpty(c.title) ? `<strong class="sphs-callout__title"><span class="sphs-vh">${tone}: </span>${escapeHtml(c.title)}</strong>` : `<span class="sphs-vh">${tone}: </span>`) +
    `<p>${escapeHtml(c.text)}</p></div></aside>`
  );
}

/** Which v0.6 blocks a page needs. */
export interface VisualUse {
  hero: boolean;
  /** v0.7 split hero (only when it renders its image). */
  heroSplit: boolean;
  linkCards: boolean;
  accordion: boolean;
  richKpi: boolean;
  callout: boolean;
  asymmetric: boolean;
}

export function visualUse(all: readonly Component[], assets: AssetMap = new Map()): VisualUse {
  return {
    hero: all.some((c) => c.type === 'hero'),
    heroSplit: all.some((c) => c.type === 'hero' && heroSplitMedia(c, assets) !== null),
    linkCards: all.some((c) => c.type === 'linkCards'),
    accordion: all.some((c) => c.type === 'accordion'),
    richKpi: all.some((c) => (c.type === 'kpi' && isRichKpi(c)) || (c.type === 'dataKpi' && isRichDataKpi(c))),
    callout: all.some((c) => c.type === 'callout' && (isRichCallout(c) || c.tone === 'error' || c.tone === 'neutral')),
    asymmetric: all.some((c) => c.type === 'section' && (c.layout === 'columns-2-1' || c.layout === 'columns-1-2')),
  };
}

const CORE_CSS = `
.sphs-icon{width:1.25em;height:1.25em;flex:none;vertical-align:-.2em}
.sphs-vh{position:absolute;width:1px;height:1px;margin:-1px;padding:0;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0}
`.trim();

const HERO_CSS = `
.sphs-hero{display:flex;padding:2.5rem 2rem;border-radius:__RL__;min-width:0;overflow-wrap:anywhere}
.sphs-hero__inner{display:flex;flex-direction:column;align-items:flex-start;gap:.75rem;max-width:48rem;min-width:0}
.sphs-hero--center{justify-content:center;text-align:center}.sphs-hero--center .sphs-hero__inner{align-items:center;margin-inline:auto}
.sphs-hero--gradient{background:linear-gradient(135deg,__ACCENT__,__ACCENT_END__);color:__ON_ACCENT__}
.sphs-hero--accent{background:__ACCENT__;color:__ON_ACCENT__}
.sphs-hero--surface{background:__ACCENT_SOFT__;color:__INK__;border:1px solid __LINE__}
.sphs-hero .sphs-hero__title{margin:0;border:0;padding:0;font-size:2.4rem;line-height:1.15;color:inherit}
.sphs-hero__eyebrow{font-size:.85rem;font-weight:600;letter-spacing:.06em;text-transform:uppercase}
.sphs-hero__subtitle{font-size:1.15rem;max-width:40rem}
.sphs-hero__icon .sphs-icon{width:2.5rem;height:2.5rem}
.sphs-hero__actions{display:flex;flex-wrap:wrap;gap:.75rem;margin-top:.5rem;max-width:100%}
.sphs-btn{display:inline-flex;align-items:center;gap:.4rem;padding:.6rem 1.2rem;border:2px solid transparent;border-radius:__R__;font-weight:600;text-decoration:none;max-width:100%;overflow-wrap:anywhere}
a.sphs-btn:hover{text-decoration:underline}
.sphs-btn:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
.sphs-hero--gradient .sphs-btn--primary,.sphs-hero--accent .sphs-btn--primary{background:__ON_ACCENT__;border-color:__ON_ACCENT__;color:__ACCENT__}
.sphs-hero--gradient .sphs-btn--secondary,.sphs-hero--accent .sphs-btn--secondary{background:transparent;border-color:__ON_ACCENT__;color:__ON_ACCENT__}
.sphs-hero--gradient .sphs-btn:focus-visible,.sphs-hero--accent .sphs-btn:focus-visible{outline-color:__ON_ACCENT__}
.sphs-hero--surface .sphs-btn--primary{background:__LINK__;border-color:__LINK__;color:#fff}
.sphs-hero--surface .sphs-btn--secondary{background:__BG__;border-color:__LINK__;color:__LINK__}
@media (max-width:40rem){.sphs-hero{padding:1.5rem 1.1rem}.sphs-hero .sphs-hero__title{font-size:1.75rem}}
`.trim();

const LINKCARDS_CSS = `
.sphs-linkcards{display:flex;flex-direction:column;gap:.75rem;min-width:0}
.sphs-linkcards__title{font-size:1.1rem;font-weight:600}
.sphs-linkcards__list{list-style:none;margin:0;padding:0;display:grid;gap:1rem;grid-template-columns:repeat(auto-fill,minmax(min(100%,14rem),1fr))}
.sphs-linkcards--c2{grid-template-columns:repeat(2,minmax(0,1fr))}.sphs-linkcards--c3{grid-template-columns:repeat(3,minmax(0,1fr))}.sphs-linkcards--c4{grid-template-columns:repeat(4,minmax(0,1fr))}
@media (max-width:56rem){.sphs-linkcards--c3,.sphs-linkcards--c4{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media (max-width:40rem){.sphs-linkcards--c2,.sphs-linkcards--c3,.sphs-linkcards--c4{grid-template-columns:minmax(0,1fr)}}
.sphs-linkcards__list>li{min-width:0}
.sphs-linkcard{display:flex;flex-direction:column;align-items:flex-start;gap:.4rem;height:100%;padding:1rem 1.1rem;border:1px solid __LINE__;border-radius:__RL__;background:__BG__;color:__INK__;text-decoration:none;overflow-wrap:anywhere}
a.sphs-linkcard:hover{border-color:__ACCENT__}
a.sphs-linkcard:hover .sphs-linkcard__title{text-decoration:underline}
a.sphs-linkcard:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
.sphs-linkcard__icon{display:inline-flex;align-items:center;justify-content:center;width:2.5rem;height:2.5rem;border-radius:__R__;background:__ACCENT_SOFT__;color:__LINK__}
.sphs-linkcard__title{font-weight:600;font-size:1.05rem;color:__LINK__}
.sphs-linkcard__desc{color:__MUTED__;font-size:.92rem}
.sphs-linkcard__go{margin-top:auto;padding-top:.25rem;color:__LINK__;display:inline-flex}
`.trim();

const ACCORDION_CSS = `
.sphs-accordion{display:flex;flex-direction:column;gap:.5rem;min-width:0}
.sphs-accordion__title{font-size:1.1rem;font-weight:600}
.sphs-accordion__item{border:1px solid __LINE__;border-radius:__R__;background:__BG__;min-width:0}
.sphs-accordion__summary{display:flex;align-items:center;justify-content:space-between;gap:.75rem;padding:.8rem 1rem;cursor:pointer;font-weight:600;list-style:none;overflow-wrap:anywhere}
.sphs-accordion__summary::-webkit-details-marker{display:none}
.sphs-accordion__summary::after{content:"";flex:none;width:.5rem;height:.5rem;margin:-.2rem .25rem 0 0;border-right:2px solid currentColor;border-bottom:2px solid currentColor;transform:rotate(45deg)}
.sphs-accordion__item[open]>.sphs-accordion__summary::after{margin-top:.25rem;transform:rotate(-135deg)}
.sphs-accordion__summary:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
.sphs-accordion__body{padding:.75rem 1rem 1rem;border-top:1px solid __LINE__}
`.trim();

const PROGRESS_STEPS = Array.from({ length: 21 }, (_, i) => `.sphs-p-${i * 5}{width:${i * 5}%}`).join('');

const KPI_CSS = `
.sphs-kpi--rich{gap:.35rem}
.sphs-kpi__top{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:.5rem}
.sphs-kpi__icon{display:inline-flex;align-items:center;justify-content:center;width:2.25rem;height:2.25rem;border-radius:__R__;background:__ACCENT_SOFT__;color:__LINK__}
.sphs-kpi__badge{padding:.05rem .55rem;border:1px solid currentColor;border-radius:999px;color:__MUTED__;font-size:.8rem;font-weight:600}
.sphs-kpi__trend{display:inline-flex;align-items:center;gap:.3rem;font-size:.9rem;font-weight:600}
.sphs-kpi__trend--up{color:__SUCCESS__}.sphs-kpi__trend--down{color:__DANGER__}.sphs-kpi__trend--flat{color:__MUTED__}
.sphs-kpi__progress{display:flex;flex-direction:column;gap:.3rem;margin-top:.25rem}
.sphs-kpi__bar{display:block;height:.5rem;border-radius:999px;background:__LINE__;overflow:hidden}
.sphs-kpi__fill{display:block;height:100%;border-radius:999px;background:__ACCENT__}
.sphs-kpi__progress-text{color:__MUTED__;font-size:.85rem}
${PROGRESS_STEPS}
`.trim();

const CALLOUT_CSS = `
.sphs-callout--error{border-left-color:__DANGER__}.sphs-callout--neutral{border-left-color:__LINE__}
.sphs-callout--rich{display:flex;align-items:flex-start;gap:.75rem}
.sphs-callout__icon{display:inline-flex;flex:none;margin-top:.1rem;color:__LINK__}
.sphs-callout--warning .sphs-callout__icon{color:__WARNING__}.sphs-callout--success .sphs-callout__icon{color:__SUCCESS__}.sphs-callout--error .sphs-callout__icon{color:__DANGER__}.sphs-callout--neutral .sphs-callout__icon{color:__MUTED__}
.sphs-callout__content{display:flex;flex-direction:column;gap:.25rem;min-width:0}
.sphs-callout__title{font-weight:600}
`.trim();

const ASYM_CSS = `
.sphs-section--columns-2-1{grid-template-columns:minmax(0,2fr) minmax(0,1fr)}
.sphs-section--columns-1-2{grid-template-columns:minmax(0,1fr) minmax(0,2fr)}
.sphs-section--columns-2-1,.sphs-section--columns-1-2{align-items:start}
@media (max-width:44rem){.sphs-section--columns-2-1,.sphs-section--columns-1-2{grid-template-columns:minmax(0,1fr)}}
`.trim();

/** v0.7 split hero: text and image side by side, one column on narrow screens. No script, no inline style. */
const HERO_SPLIT_CSS = `
.sphs-hero--split{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:2rem;align-items:center}
.sphs-hero__media{margin:0;min-width:0}
.sphs-hero__img{display:block;width:100%;max-width:100%;height:auto;max-height:24rem;object-fit:cover;border-radius:__RL__}
.sphs-hero--media-start .sphs-hero__media{order:-1}
@media (max-width:40rem){.sphs-hero--split{grid-template-columns:minmax(0,1fr);gap:1.25rem}.sphs-hero--media-start .sphs-hero__media{order:0}}
`.trim();

/** CSS templates (theme tokens) for the v0.6 blocks a page uses; '' when it uses none. */
export function visualCss(use: VisualUse, hasIcons: boolean): string {
  const blocks: string[] = [];
  if (hasIcons || use.hero || use.linkCards || use.richKpi || use.callout) blocks.push(CORE_CSS);
  if (use.hero) blocks.push(HERO_CSS);
  if (use.heroSplit) blocks.push(HERO_SPLIT_CSS);
  if (use.linkCards) blocks.push(LINKCARDS_CSS);
  if (use.accordion) blocks.push(ACCORDION_CSS);
  if (use.richKpi) blocks.push(KPI_CSS);
  if (use.callout) blocks.push(CALLOUT_CSS);
  if (use.asymmetric) blocks.push(ASYM_CSS);
  return blocks.join('\n');
}
