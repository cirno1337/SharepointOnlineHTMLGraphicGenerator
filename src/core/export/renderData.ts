import type { DataComponent } from '../data/binding';
import { LIST_FRESHNESS_HINT } from '../livedata/list/constants';
import { regionalOf, type DataSource } from '../data/types';
import { neededFields as neededFieldsOf } from '../data/bindingCore';
import { chartComponentViewModel } from '../data/chart';
import { cardsViewModel, kpiViewModel, resolveData, tableViewModel, type DataContext } from '../data/viewModel';
import { runtimeRegionalProfile } from '../livedata/list/regional';
import { escapeHtml } from './escape';
import { renderChart } from './renderChart';
import { isRichDataKpi, kpiProgressHtml, kpiTopHtml } from './renderVisual';

/**
 * HTML for data-bound components. Every value is escaped text: no innerHTML, no links from list values, no script.
 * The same function renders the editor preview (memory-only rows) and an export (confirmed snapshot rows only; a
 * design-preview component renders just a placeholder), so what Studio shows is what the page contains.
 */
export const EXPORT_DATA_CONTEXT: DataContext = { target: 'export', previews: {}, connected: [] };

function domId(id: string): string {
  return `sphs-${id.replace(/[^A-Za-z0-9_-]/g, '_')}`;
}

function stateBlock(title: string, message: string, id: string): string {
  return `<div class="sphs-data-state" role="status" data-sphs-data-state="1" id="${domId(id)}"><strong>${escapeHtml(title)}</strong><span>${escapeHtml(message)}</span></div>`;
}

export interface LiveRenderOptions {
  interactive: boolean;
  /** data source id -> manifest index of its List LiveData entry */
  listIndex: Map<string, number>;
}

/**
 * Placeholder for an EXPERIMENTAL live list component in an export: the page runtime fills it from
 * window.__LD_RESULTS__. The config carries the component and ONLY the schema of the fields it needs (no other column
 * name, no row, no identifier: the list address is in the manifest only).
 */
/** Field facts the runtime needs to type and format values; never ids, native schema or masked lookup ids (audit L1). */
function minimalField(f: DataSource['schema']['fields'][number]) {
  const md = f.metadata;
  const metadata = md ? { ...(md.decimals !== undefined ? { decimals: md.decimals } : {}), ...(md.format ? { format: md.format } : {}), ...(md.dateOnly ? { dateOnly: md.dateOnly } : {}), ...(md.choices ? { choices: md.choices } : {}) } : undefined;
  return { id: f.internalName, internalName: f.internalName, displayName: f.displayName, type: f.type, nullable: true, required: false, readOnly: true, hidden: false, multiple: f.multiple, source: { provider: 'sharepoint-list', nativeType: f.type }, system: false, confidence: 'native-schema', warnings: [], ...(metadata && Object.keys(metadata).length ? { metadata } : {}) };
}

/** The component as the runtime needs it: configuration only, never rows (ZERO_DATA_AT_REST). */
function liveConfigComponent(c: DataComponent): DataComponent {
  const binding = { ...c.binding };
  delete (binding as { snapshot?: unknown }).snapshot;
  return { ...c, binding } as DataComponent;
}

function renderListLivePlaceholder(c: DataComponent, source: DataSource, index: number, lang: string): string {
  const needed = new Set(neededFieldsOf(c));
  const fields = source.schema.fields.filter((f) => needed.has(f.internalName)).map(minimalField);
  const regional = runtimeRegionalProfile(regionalOf(source));
  const cfg = { v: 1, src: index, comp: liveConfigComponent(c), fields, sourceId: source.id, lang, ...(regional ? { regional } : {}) };
  const id = domId(c.id);
  const title = c.type === 'dataKpi' ? c.label : c.caption || 'Data';
  const kind = c.type === 'dataTable' ? 'table' : c.type === 'dataKpi' ? 'kpi' : c.type === 'dataChart' ? 'chart' : 'cards';
  const rich = c.type === 'dataKpi' && isRichDataKpi(c);
  // icon and badge are configuration: rendered statically; the progress is computed by the list runtime
  const head = c.type === 'dataKpi' ? `${rich ? kpiTopHtml(c.icon, c.badge) : ''}<span class="sphs-kpi__label" id="${id}-label">${escapeHtml(title)}</span>` : `<h2 class="sphs-list-live__title" id="${id}-label">${escapeHtml(title)}</h2>`;
  return (
    `<section class="sphs-list-live${c.type === 'dataKpi' ? ` sphs-kpi${rich ? ' sphs-kpi--rich' : ''} sphs-data-kpi` : ''}" role="group" aria-labelledby="${id}-label" data-sphs-list-live="${kind}" data-sphs-state="LOADING" data-sphs-cfg="${escapeHtml(JSON.stringify(cfg))}">` +
    head +
    `<div class="sphs-list-live__body" role="status" aria-live="polite">Loading live data…</div>` +
    `<p class="sphs-list-live__meta sphs-data-note" hidden></p>` +
    `<button type="button" class="sphs-live__refresh sphs-list-live__refresh" hidden>Refresh data</button>` +
    `<span class="sphs-list-live__refresh-status" role="status" aria-live="polite"></span>` +
    `<small class="sphs-list-live__hint sphs-data-note">${escapeHtml(LIST_FRESHNESS_HINT)}</small>` +
    `</section>`
  );
}

/** Audit H3: a live component may only use fields the author ticked for reading in the data source (default deny). */
export function unapprovedLiveFields(c: DataComponent, source: DataSource): string[] {
  return neededFieldsOf(c).filter((n) => source.fieldSettings[n]?.include !== true);
}

export function renderDataComponent(c: DataComponent, dataSources: DataSource[], ctx: DataContext | undefined, lang: string, live?: LiveRenderOptions): string {
  if (c.binding.mode === 'live' && live?.interactive && (!ctx || ctx.target !== 'editor')) {
    const source = dataSources.find((d) => d.id === c.binding.dataSourceId);
    const index = live.listIndex.get(c.binding.dataSourceId);
    if (source && unapprovedLiveFields(c, source).length > 0) return stateBlock(c.type === 'dataKpi' ? c.label : c.caption || 'Data', 'This component uses a column that is not selected for reading in the data source.', c.id);
    if (source && index !== undefined) return renderListLivePlaceholder(c, source, index, lang);
  }
  const resolved = resolveData(c, dataSources, ctx ?? EXPORT_DATA_CONTEXT);
  const title = c.type === 'dataKpi' ? c.label : c.caption || 'Data';
  if (c.type === 'dataTable') {
    const vm = tableViewModel(c, resolved, lang);
    if (vm.state !== 'ready' && vm.state !== 'empty') return stateBlock(title, vm.message, c.id);
    const id = domId(c.id);
    const cols = vm.columns;
    const head = `<thead${c.showHeader ? '' : ' class="sphs-sr-only"'}><tr>${cols.map((x) => `<th scope="col"${x.sort ? ` aria-sort="${x.sort}"` : ''}>${escapeHtml(x.header)}</th>`).join('')}</tr></thead>`;
    const body = vm.rows.length === 0 ? `<tr><td colspan="${Math.max(1, cols.length)}">${escapeHtml(c.emptyText)}</td></tr>` : vm.rows.map((r) => `<tr>${r.map((v) => `<td>${escapeHtml(v)}</td>`).join('')}</tr>`).join('');
    const cls = ['sphs-data-table', c.density === 'dense' ? 'sphs-dense' : '', c.striped ? 'sphs-striped' : ''].filter(Boolean).join(' ');
    return (
      `<div class="sphs-scroll" role="region" aria-label="${escapeHtml(`${c.caption || 'Data'} (table)`)}" tabindex="0" data-sphs-data="table">` +
      `<table class="${cls}" aria-describedby="${id}-note"><caption>${escapeHtml(c.caption)}</caption>${head}<tbody>${body}</tbody></table>` +
      `<p class="sphs-data-note" id="${id}-note">${escapeHtml(vm.note)}${vm.warnings.length ? ` ${escapeHtml(vm.warnings.join(' '))}` : ''}</p></div>`
    );
  }
  if (c.type === 'dataChart') {
    if (resolved.state !== 'ready' && resolved.state !== 'empty') return stateBlock(title, resolved.message, c.id);
    const { vm, note } = chartComponentViewModel(c, resolved, lang);
    return renderChart(vm, c.id, { showTable: c.showTable, note });
  }
  if (c.type === 'dataKpi') {
    const vm = kpiViewModel(c, resolved, lang);
    if (vm.state !== 'ready') return stateBlock(title, vm.message, c.id);
    const id = domId(c.id);
    const rich = isRichDataKpi(c);
    return (
      `<section class="sphs-kpi${rich ? ' sphs-kpi--rich' : ''} sphs-data-kpi" role="group" aria-labelledby="${id}-label" aria-describedby="${id}-desc" data-sphs-data="kpi">` +
      (rich ? kpiTopHtml(c.icon, c.badge) : '') +
      `<span class="sphs-kpi__label" id="${id}-label">${escapeHtml(vm.label)}</span>` +
      `<strong class="sphs-kpi__value">${escapeHtml(vm.value)}</strong>` +
      (vm.progress !== undefined && vm.progressText ? kpiProgressHtml(vm.progress, vm.progressText) : '') +
      `<span class="sphs-data-note" id="${id}-desc">${escapeHtml(vm.description)}</span></section>`
    );
  }
  const vm = cardsViewModel(c, resolved, lang);
  if (vm.state !== 'ready' && vm.state !== 'empty') return stateBlock(title, vm.message, c.id);
  const id = domId(c.id);
  if (vm.cards.length === 0) return `<section aria-label="${escapeHtml(`${c.caption || 'Data'} (cards)`)}" data-sphs-data="cards"><p class="sphs-data-note">${escapeHtml(c.emptyText)}</p></section>`;
  const items = vm.cards
    .map((card) => {
      const status = card.status ? `<span class="sphs-card__status">${vm.labels.status ? `<span class="sphs-sr-only">${escapeHtml(vm.labels.status)}: </span>` : ''}${escapeHtml(card.status)}</span>` : '';
      return (
        `<li class="sphs-card${c.statusAccent && card.accent >= 0 ? ` sphs-accent-${card.accent}` : ''}">` +
        `<strong class="sphs-card__title">${escapeHtml(card.title || '(no title)')}</strong>` +
        (card.subtitle ? `<span class="sphs-card__subtitle">${escapeHtml(card.subtitle)}</span>` : '') +
        (card.body ? `<span class="sphs-card__body">${escapeHtml(card.body)}</span>` : '') +
        status +
        (card.meta ? `<span class="sphs-card__meta">${vm.labels.meta ? `<span class="sphs-sr-only">${escapeHtml(vm.labels.meta)}: </span>` : ''}${escapeHtml(card.meta)}</span>` : '') +
        `</li>`
      );
    })
    .join('');
  return (
    `<section aria-label="${escapeHtml(`${c.caption || 'Data'} (cards)`)}" aria-describedby="${id}-note" data-sphs-data="cards">` +
    `<ul class="sphs-cards sphs-cards--c${c.columns}${c.density === 'compact' ? ' sphs-compact' : ''}" role="list">${items}</ul>` +
    `<p class="sphs-data-note" id="${id}-note">${escapeHtml(vm.note)}</p></section>`
  );
}

/** Added to an export only when it contains a data component, so every other export stays byte-identical. A CSS template: `__TOKEN__` placeholders are resolved by the page theme (classic = v0.5 values). */
export const DATA_CSS = `
.sphs-sr-only{position:absolute;width:1px;height:1px;margin:-1px;padding:0;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0}
.sphs-data-state{display:flex;flex-direction:column;gap:.25rem;padding:.9rem 1.1rem;border:1px dashed var(--muted);border-radius:__R__;background:var(--surface)}
.sphs-data-note{color:var(--muted);font-size:.85rem;margin-top:.4rem}
.sphs-data-table.sphs-dense th,.sphs-data-table.sphs-dense td{padding:.2rem .5rem;font-size:.9rem}
.sphs-data-table.sphs-striped tbody tr:nth-child(even){background:var(--surface)}
.sphs-data-kpi .sphs-data-note{margin-top:0}
.sphs-cards{list-style:none;margin:0;padding:0;display:grid;gap:.75rem;grid-template-columns:repeat(3,minmax(0,1fr))}
.sphs-cards--c1{grid-template-columns:minmax(0,1fr)}.sphs-cards--c2{grid-template-columns:repeat(2,minmax(0,1fr))}.sphs-cards--c4{grid-template-columns:repeat(4,minmax(0,1fr))}
@media (max-width:40rem){.sphs-cards{grid-template-columns:minmax(0,1fr)}}
.sphs-card{display:flex;flex-direction:column;gap:.3rem;padding:.9rem 1rem;border:1px solid var(--line);border-left:6px solid var(--line);border-radius:__R__;background:__BG__;overflow-wrap:anywhere}
.sphs-compact .sphs-card{padding:.5rem .7rem;gap:.15rem}
.sphs-card__title{font-size:1.05rem}
.sphs-card__subtitle,.sphs-card__meta{color:var(--muted);font-size:.9rem}
.sphs-card__status{align-self:flex-start;padding:.05rem .5rem;border:1px solid currentColor;border-radius:999px;font-size:.8rem;font-weight:600}
.sphs-list-live{display:flex;flex-direction:column;gap:.4rem}
.sphs-list-live__title{font-size:1.1rem;margin:0}
.sphs-list-live__fallback{padding:.3rem .6rem;border:1px dashed currentColor;border-radius:__R__;font-weight:600}
.sphs-list-live__message{font-weight:600}
.sphs-itable__controls,.sphs-itable__pager{display:flex;flex-wrap:wrap;gap:.75rem;align-items:flex-end;margin:.4rem 0;max-width:100%}
.sphs-itable__controls label{display:flex;flex-direction:column;gap:.2rem;font-size:.9rem;min-width:0;max-width:100%}
.sphs-itable__controls input,.sphs-itable__controls select,.sphs-itable__pager button{font:inherit;padding:.3rem .5rem;border:1px solid __CONTROL__;border-radius:__R__;background:__BG__;color:inherit;max-width:100%;min-width:0}
.sphs-itable__sort{font:inherit;font-weight:600;border:0;background:none;padding:0;cursor:pointer;text-align:left;color:inherit;text-decoration:underline}
.sphs-itable button:focus-visible,.sphs-itable input:focus-visible,.sphs-itable select:focus-visible{outline:3px solid __FOCUS__;outline-offset:2px}
.sphs-itable__pager button:disabled{opacity:.6;cursor:default}
.sphs-chart{margin:0;display:flex;flex-direction:column;gap:.4rem}
.sphs-chart figcaption{font-weight:600}
.sphs-chart__desc{margin:0;color:var(--muted);font-size:.9rem}
.sphs-chart svg{max-width:40rem;height:auto}
.sphs-accent-0{border-left-color:#0f6cbd}.sphs-accent-1{border-left-color:#0b6a0b}.sphs-accent-2{border-left-color:#8a5a00}.sphs-accent-3{border-left-color:#a4262c}.sphs-accent-4{border-left-color:#5c2e91}.sphs-accent-5{border-left-color:#005b70}.sphs-accent-6{border-left-color:#4a4a4a}
`.trim();
