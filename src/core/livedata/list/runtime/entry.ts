/* SharePoint HTML Studio: List LiveData runtime. EXPERIMENTAL, observed contract observed-2026-11-list-r1.
 *
 * Reads the list rows that the SharePoint HTML viewer injects into this frame (window.__LD_RESULTS__), projects them
 * at once to the fields each component declares (the host delivers every field), and renders Data Table, KPI, Cards
 * and Chart with textContent (and createElementNS for chart SVG) only. It makes NO network request, uses NO browser storage, keeps no raw result and logs
 * nothing. The only message it posts is the fixed refresh request observed on Microsoft-generated pages.
 * Undocumented: Microsoft may change or remove this behavior without notice. Built from TypeScript by
 * `npm run runtime:list` (src/core/livedata/list/runtime/entry.ts). */
import type { DataCardsComponent, DataChartComponent, DataComponent, DataKpiComponent, DataTableComponent } from '../../../data/binding';
import { chartComponentViewModel } from '../../../data/chart';
import { chartTree, type ChartNode } from '../../../export/renderChart';
import { neededFields } from '../../../data/bindingCore';
import { interactiveTableState, PAGE_SIZES, type InteractiveQuery, type PageSize } from '../../../data/interactiveTable';
import type { DataSource, RegionalProfile, StudioField } from '../../../data/types';
import { cardsViewModel, kpiViewModel, resolveData, tableViewModel, type DataContext, type Resolved } from '../../../data/viewModel';
import { LIST_FRESHNESS_HINT } from '../constants';
import { lookupListResult } from '../parse';
import { projectListLiveData, type ProjectionWarning } from '../project';
import { listStateMessage, type ListLiveState } from './states';

interface Cfg {
  v: 1;
  src: number;
  comp: DataComponent;
  fields: StudioField[];
  sourceId: string;
  lang: string;
  /** regional interpretation profile (configuration only) */
  regional?: RegionalProfile;
}

const REFRESH_TYPE = 'ka-html-viewer-refresh';
const SEARCH_DEBOUNCE_MS = 200;
const COOLDOWN_MS = 8000;

function el<K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

function readManifest(): unknown[] {
  const s = document.querySelector('script.ka-livedata-manifest');
  try {
    const v: unknown = JSON.parse(s?.textContent ?? '[]');
    return Array.isArray(v) ? v : [];
  } catch {
    return [];
  }
}

function timeText(d: Date, lang: string): string {
  try {
    return new Intl.DateTimeFormat(lang, { hour: '2-digit', minute: '2-digit' }).format(d);
  } catch {
    return d.toISOString().slice(11, 16);
  }
}

let uid = 0;
/** Search, sort and pages over the projected rows only (Interactive Safe). Re-renders the body with textContent. */
function renderInteractiveTable(c: DataTableComponent, r: Resolved, lang: string): HTMLElement {
  const opts = c.interactive ?? { search: true, sortable: true, pageSize: 25 as PageSize };
  const fields = c.binding.fields.map((n) => r.schema?.fields.find((f) => f.internalName === n)).filter((f): f is StudioField => !!f);
  const schema = r.schema as NonNullable<Resolved['schema']>;
  const initialSort = c.binding.sorts[0];
  const q: InteractiveQuery = { search: '', page: 1, pageSize: opts.pageSize, ...(initialSort ? { sort: { field: initialSort.field, direction: initialSort.direction } } : {}) };
  const id = `sphs-it-${++uid}`;
  const root = el('div', 'sphs-itable');
  const controls = el('div', 'sphs-itable__controls');
  let search: HTMLInputElement | null = null;
  let clear: HTMLButtonElement | null = null;
  if (opts.search) {
    const lab = el('label', 'sphs-itable__search');
    lab.appendChild(document.createTextNode(`Search ${c.caption || 'table'}`));
    search = el('input');
    search.type = 'search';
    search.maxLength = 200;
    search.setAttribute('aria-controls', `${id}-table`);
    lab.appendChild(search);
    controls.appendChild(lab);
    clear = el('button', 'sphs-itable__clear', 'Clear search');
    clear.type = 'button';
    clear.disabled = true;
    controls.appendChild(clear);
  }
  const sizeLab = el('label', 'sphs-itable__size');
  sizeLab.appendChild(document.createTextNode('Rows per page'));
  const size = el('select');
  for (const n of PAGE_SIZES) {
    const o = el('option', undefined, String(n));
    o.value = String(n);
    if (n === q.pageSize) o.selected = true;
    size.appendChild(o);
  }
  sizeLab.appendChild(size);
  controls.appendChild(sizeLab);
  root.appendChild(controls);
  const wrap = el('div', 'sphs-scroll');
  wrap.setAttribute('role', 'region');
  wrap.setAttribute('aria-label', `${c.caption || 'Data'} (table)`);
  wrap.tabIndex = 0;
  const table = el('table', ['sphs-data-table', c.density === 'dense' ? 'sphs-dense' : '', c.striped ? 'sphs-striped' : ''].filter(Boolean).join(' '));
  table.id = `${id}-table`;
  table.appendChild(el('caption', undefined, c.caption));
  const thead = el('thead');
  const hr = el('tr');
  thead.appendChild(hr);
  table.appendChild(thead);
  const tb = el('tbody');
  table.appendChild(tb);
  wrap.appendChild(table);
  root.appendChild(wrap);
  const pager = el('div', 'sphs-itable__pager');
  pager.setAttribute('role', 'group');
  pager.setAttribute('aria-label', `${c.caption || 'Table'} pages`);
  const first = el('button', undefined, 'First page');
  first.type = 'button';
  const prev = el('button', undefined, 'Previous page');
  prev.type = 'button';
  const next = el('button', undefined, 'Next page');
  next.type = 'button';
  const last = el('button', undefined, 'Last page');
  last.type = 'button';
  const status = el('p', 'sphs-data-note');
  status.setAttribute('role', 'status');
  status.setAttribute('aria-live', 'polite');
  pager.appendChild(first);
  pager.appendChild(prev);
  pager.appendChild(next);
  pager.appendChild(last);
  root.appendChild(pager);
  root.appendChild(status);
  const cache = new WeakMap<object, string[]>() as WeakMap<Resolved['records'][number], string[]>;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let lastPage = 1;
  const draw = () => {
    const st = interactiveTableState(r.records, fields, schema, q, lang, cache);
    q.page = st.page;
    hr.textContent = '';
    for (const col of st.columns) {
      const th = el('th');
      th.scope = 'col';
      if (col.sort) th.setAttribute('aria-sort', col.sort);
      if (opts.sortable) {
        const btn = el('button', 'sphs-itable__sort', col.header);
        btn.type = 'button';
        btn.addEventListener('click', () => {
          q.sort = { field: col.name, direction: q.sort?.field === col.name && q.sort.direction === 'asc' ? 'desc' : 'asc' };
          q.page = 1;
          draw();
          (hr.querySelectorAll('button')[st.columns.findIndex((x) => x.name === col.name)] as HTMLButtonElement | undefined)?.focus();
        });
        th.appendChild(btn);
      } else th.textContent = col.header;
      hr.appendChild(th);
    }
    tb.textContent = '';
    if (st.rows.length === 0) {
      const tr = el('tr');
      const td = el('td', undefined, st.matched === 0 && q.search ? 'No rows match the search.' : c.emptyText);
      td.colSpan = Math.max(1, st.columns.length);
      tr.appendChild(td);
      tb.appendChild(tr);
    }
    for (const row of st.rows) {
      const tr = el('tr');
      for (const v of row) tr.appendChild(el('td', undefined, v));
      tb.appendChild(tr);
    }
    prev.disabled = first.disabled = st.page <= 1;
    next.disabled = last.disabled = st.page >= st.pageCount;
    lastPage = st.pageCount;
    if (clear) clear.disabled = q.search === '';
    const sorted = q.sort ? st.columns.find((x) => x.name === q.sort?.field) : undefined;
    status.textContent = `LiveData: ${st.status}${sorted && q.sort ? ` Sorted by ${sorted.header}, ${q.sort.direction === 'asc' ? 'ascending' : 'descending'}.` : ''}`;
  };
  search?.addEventListener('input', () => {
    q.search = search?.value ?? '';
    q.page = 1;
    if (timer) clearTimeout(timer);
    timer = setTimeout(draw, SEARCH_DEBOUNCE_MS);
  });
  size.addEventListener('change', () => {
    const n = Number(size.value);
    q.pageSize = (PAGE_SIZES as readonly number[]).includes(n) ? (n as PageSize) : 25;
    q.page = 1;
    draw();
  });
  clear?.addEventListener('click', () => {
    if (search) search.value = '';
    q.search = '';
    q.page = 1;
    if (timer) clearTimeout(timer);
    draw();
    search?.focus();
  });
  first.addEventListener('click', () => {
    q.page = 1;
    draw();
  });
  last.addEventListener('click', () => {
    q.page = lastPage;
    draw();
  });
  prev.addEventListener('click', () => {
    q.page -= 1;
    draw();
  });
  next.addEventListener('click', () => {
    q.page += 1;
    draw();
  });
  draw();
  return root;
}

function renderTable(c: DataTableComponent, r: Resolved, lang: string): HTMLElement {
  if (c.interactive && r.origin === 'live' && r.schema) return renderInteractiveTable(c, r, lang);
  const vm = tableViewModel(c, r, lang);
  const wrap = el('div', 'sphs-scroll');
  wrap.setAttribute('role', 'region');
  wrap.setAttribute('aria-label', `${c.caption || 'Data'} (table)`);
  wrap.tabIndex = 0;
  const table = el('table', ['sphs-data-table', c.density === 'dense' ? 'sphs-dense' : '', c.striped ? 'sphs-striped' : ''].filter(Boolean).join(' '));
  table.appendChild(el('caption', undefined, c.caption));
  const thead = el('thead');
  if (!c.showHeader) thead.className = 'sphs-sr-only';
  const hr = el('tr');
  for (const col of vm.columns) {
    const th = el('th', undefined, col.header);
    th.scope = 'col';
    if (col.sort) th.setAttribute('aria-sort', col.sort);
    hr.appendChild(th);
  }
  thead.appendChild(hr);
  table.appendChild(thead);
  const tb = el('tbody');
  if (vm.rows.length === 0) {
    const tr = el('tr');
    const td = el('td', undefined, c.emptyText);
    td.colSpan = Math.max(1, vm.columns.length);
    tr.appendChild(td);
    tb.appendChild(tr);
  }
  for (const row of vm.rows) {
    const tr = el('tr');
    for (const v of row) tr.appendChild(el('td', undefined, v));
    tb.appendChild(tr);
  }
  table.appendChild(tb);
  wrap.appendChild(table);
  wrap.appendChild(el('p', 'sphs-data-note', `${vm.note}${vm.warnings.length ? ` ${vm.warnings.join(' ')}` : ''}`));
  return wrap;
}

function renderKpi(c: DataKpiComponent, r: Resolved, lang: string): HTMLElement {
  const vm = kpiViewModel(c, r, lang);
  const box = el('div', 'sphs-data-kpi__live');
  box.appendChild(el('strong', 'sphs-kpi__value', vm.value));
  if (vm.progress !== undefined && vm.progressText) {
    // v0.8 (D-055): the same structure as the static export; the bar is decorative, the text carries the meaning
    const p = el('span', 'sphs-kpi__progress');
    const bar = el('span', 'sphs-kpi__bar');
    bar.setAttribute('aria-hidden', 'true');
    bar.appendChild(el('span', `sphs-kpi__fill sphs-p-${Math.round(Math.min(100, Math.max(0, vm.progress)) / 5) * 5}`));
    p.appendChild(bar);
    p.appendChild(el('span', 'sphs-kpi__progress-text', vm.progressText));
    box.appendChild(p);
  }
  // a block, so a short value never runs into the description (V08-T16 observation)
  box.appendChild(el('div', 'sphs-data-note', vm.description));
  return box;
}

function renderCards(c: DataCardsComponent, r: Resolved, lang: string): HTMLElement {
  const vm = cardsViewModel(c, r, lang);
  const box = el('div');
  if (vm.cards.length === 0) {
    box.appendChild(el('p', 'sphs-data-note', c.emptyText));
    return box;
  }
  const ul = el('ul', `sphs-cards sphs-cards--c${c.columns}${c.density === 'compact' ? ' sphs-compact' : ''}`);
  ul.setAttribute('role', 'list');
  for (const card of vm.cards) {
    const li = el('li', `sphs-card${c.statusAccent && card.accent >= 0 ? ` sphs-accent-${card.accent}` : ''}`);
    li.appendChild(el('strong', 'sphs-card__title', card.title || '(no title)'));
    if (card.subtitle) li.appendChild(el('span', 'sphs-card__subtitle', card.subtitle));
    if (card.body) li.appendChild(el('span', 'sphs-card__body', card.body));
    if (card.status) {
      const s = el('span', 'sphs-card__status');
      if (vm.labels.status) s.appendChild(el('span', 'sphs-sr-only', `${vm.labels.status}: `));
      s.appendChild(document.createTextNode(card.status));
      li.appendChild(s);
    }
    if (card.meta) {
      const m = el('span', 'sphs-card__meta');
      if (vm.labels.meta) m.appendChild(el('span', 'sphs-sr-only', `${vm.labels.meta}: `));
      m.appendChild(document.createTextNode(card.meta));
      li.appendChild(m);
    }
    ul.appendChild(li);
  }
  box.appendChild(ul);
  box.appendChild(el('p', 'sphs-data-note', vm.note));
  return box;
}

const SVG_NS = 'http://www.w3.org/2000/svg';
/** The chart element tree as DOM: createElement(NS), setAttribute and text nodes only (never markup). */
function chartDom(node: ChartNode | string, svg: boolean): Node {
  if (typeof node === 'string') return document.createTextNode(node);
  const inSvg = svg || node.t === 'svg';
  const e = inSvg ? document.createElementNS(SVG_NS, node.t) : document.createElement(node.t);
  for (const [k, v] of Object.entries(node.a ?? {})) e.setAttribute(k, v);
  for (const ch of node.c ?? []) e.appendChild(chartDom(ch, inSvg));
  return e;
}

function renderChartLive(c: DataChartComponent, r: Resolved, lang: string): HTMLElement {
  const { vm, note } = chartComponentViewModel(c, r, lang);
  const box = el('div', 'sphs-list-live__chart');
  box.appendChild(chartDom(chartTree(vm, c.id, { showTable: c.showTable, note }), false));
  return box;
}

function renderResolved(c: DataComponent, r: Resolved, lang: string): HTMLElement | null {
  if (r.state !== 'ready' && r.state !== 'empty') return null;
  if (c.type === 'dataTable') return renderTable(c, r, lang);
  if (c.type === 'dataKpi') return r.state === 'ready' ? renderKpi(c, r, lang) : null;
  if (c.type === 'dataChart') return renderChartLive(c, r, lang);
  return renderCards(c, r, lang);
}

function warningText(ws: ProjectionWarning[]): string {
  const out: string[] = [];
  if (ws.some((w) => w.code === 'uncoerced-number' || w.code === 'uncoerced-date' || w.code === 'uncoerced-boolean' || w.code === 'unverified-type' || w.code === 'ambiguous-multi')) out.push('Some values could not be read in their column type and are shown as text.');
  if (ws.some((w) => w.code === 'civil-datetime')) out.push('Date-times are shown as SharePoint delivered them; their time zone is not verified.');
  if (ws.some((w) => w.code === 'rows-over-500' || w.code === 'rows-over-2000' || w.code === 'payload-near-limit' || w.code === 'projection-capped')) out.push('This list is large; SharePoint may not deliver every row.');
  return out.join(' ');
}

function setState(section: HTMLElement, state: ListLiveState): void {
  section.setAttribute('data-sphs-state', state);
}

export function renderSection(section: HTMLElement, manifest: unknown[], results: unknown, now: Date): ListLiveState {
  const body = section.querySelector<HTMLElement>('.sphs-list-live__body');
  const meta = section.querySelector<HTMLElement>('.sphs-list-live__meta');
  if (!body || !meta) return 'ERROR_WITHOUT_FALLBACK';
  let cfg: Cfg;
  try {
    cfg = JSON.parse(section.getAttribute('data-sphs-cfg') ?? '') as Cfg;
  } catch {
    body.textContent = listStateMessage('MALFORMED_DATA');
    setState(section, 'ERROR_WITHOUT_FALLBACK');
    return 'ERROR_WITHOUT_FALLBACK';
  }
  const lang = typeof cfg.lang === 'string' ? cfg.lang : 'en';
  const entry = manifest[cfg.src] as { kind?: unknown; spItemUrl?: unknown } | undefined;
  const schema = { id: cfg.sourceId, displayName: '', sourceKind: 'sharepoint-list' as const, fields: Array.isArray(cfg.fields) ? cfg.fields : [], refreshedAt: '' };
  const source = { id: cfg.sourceId, schema, live: { kind: 'sharepoint-list-livedata' } } as unknown as DataSource;
  let state: ListLiveState = 'LIVE';
  let failure: ListLiveState | null = null;
  let warnings: ProjectionWarning[] = [];
  let ctx: DataContext | null = null;
  if (!entry || entry.kind !== 'list' || typeof entry.spItemUrl !== 'string') failure = 'ERROR_WITHOUT_FALLBACK';
  else {
    const found = lookupListResult(results, entry.spItemUrl);
    if (!found.ok) failure = 'NO_PREFETCH';
    else {
      const p = projectListLiveData(found.raw, neededFields(cfg.comp), schema, cfg.regional && typeof cfg.regional === 'object' ? cfg.regional : undefined);
      if (!p.ok) {
        failure = p.code === 'host-error' ? (/denied|forbidden|unauthori[sz]ed|401|403|access/i.test(p.hostErrorCode ?? '') ? 'HOST_ACCESS_DENIED' : 'HOST_ERROR') : p.code === 'unsupported-format' ? 'UNSUPPORTED_FORMAT' : p.code === 'payload-too-large' || p.code === 'too-many-rows' || p.code === 'too-many-headers' ? 'PAYLOAD_TOO_LARGE' : p.code === 'missing-content' || p.code === 'no-headers' ? 'NOT_DELIVERED' : 'MALFORMED_DATA';
      } else {
        warnings = p.value.warnings;
        if (warnings.some((w) => w.code === 'field-missing')) failure = 'FIELD_MISSING';
        // audit M6: zero delivered rows is ambiguous (an empty list or a viewer without access): never shown as "empty"
        else if (p.value.deliveredRows === 0) failure = 'NO_ROWS_DELIVERED';
        else ctx = { target: 'export', previews: {}, connected: [], live: { [cfg.sourceId]: { records: p.value.records, deliveredRows: p.value.deliveredRows, loadedAt: now.toISOString() } } };
      }
    }
  }
  body.textContent = '';
  if (ctx) {
    const r = resolveData(cfg.comp, [source], ctx);
    const node = renderResolved(cfg.comp, r, lang);
    if (!node && !(r.state === 'ready' || r.state === 'empty')) {
      body.appendChild(el('p', 'sphs-list-live__message', r.message || listStateMessage('ERROR_WITHOUT_FALLBACK')));
      setState(section, r.state === 'missing-field' ? 'FIELD_MISSING' : 'ERROR_WITHOUT_FALLBACK');
      return r.state === 'missing-field' ? 'FIELD_MISSING' : 'ERROR_WITHOUT_FALLBACK';
    }
    if (node) body.appendChild(node);
    else body.textContent = r.message || listStateMessage('ERROR_WITHOUT_FALLBACK');
    const w = warningText(warnings);
    if (w) state = 'TYPE_WARNING';
    meta.textContent = `Loaded from SharePoint at ${timeText(now, lang)}.${w ? ` ${w}` : ''}`;
    meta.hidden = false;
    setState(section, state);
    return state;
  }
  // failure: a message only. A live export carries no rows, so there is no data fallback (ZERO_DATA_AT_REST).
  const message = listStateMessage(failure ?? 'ERROR_WITHOUT_FALLBACK');
  body.appendChild(el('p', 'sphs-list-live__message', message));
  setState(section, failure ?? 'ERROR_WITHOUT_FALLBACK');
  return failure ?? 'ERROR_WITHOUT_FALLBACK';
}

let lastRefresh = 0;
function wireRefresh(section: HTMLElement): void {
  const btn = section.querySelector<HTMLButtonElement>('.sphs-list-live__refresh');
  const status = section.querySelector<HTMLElement>('.sphs-list-live__refresh-status');
  if (!btn) return;
  btn.hidden = false;
  btn.addEventListener('click', () => {
    const t = Date.now();
    if (t - lastRefresh < COOLDOWN_MS) {
      if (status) status.textContent = 'Please wait a few seconds before refreshing again.';
      return;
    }
    lastRefresh = t;
    btn.disabled = true;
    if (status) status.textContent = 'Refreshing…';
    window.parent.postMessage({ type: REFRESH_TYPE }, '*');
    setTimeout(() => {
      btn.disabled = false;
    }, COOLDOWN_MS);
  });
}

export function start(): void {
  const sections = Array.from(document.querySelectorAll<HTMLElement>('[data-sphs-list-live]'));
  if (sections.length === 0) return;
  const manifest = readManifest();
  const results = (window as unknown as { __LD_RESULTS__?: unknown }).__LD_RESULTS__;
  const now = new Date();
  for (const s of sections) {
    try {
      renderSection(s, manifest, results, now);
    } catch {
      const body = s.querySelector<HTMLElement>('.sphs-list-live__body');
      if (body) body.textContent = listStateMessage('ERROR_WITHOUT_FALLBACK');
      setState(s, 'ERROR_WITHOUT_FALLBACK');
    }
    wireRefresh(s);
    const hint = s.querySelector<HTMLElement>('.sphs-list-live__hint');
    if (hint) hint.textContent = LIST_FRESHNESS_HINT;
  }
  // defence in depth (audit H1): drop the list results Studio consumed. The host may still hold its own copy.
  if (results && typeof results === 'object') {
    for (const e of manifest) {
      const k = (e as { kind?: unknown; spItemUrl?: unknown } | null)?.kind === 'list' ? (e as { spItemUrl?: unknown }).spItemUrl : undefined;
      if (typeof k === 'string') {
        try {
          delete (results as Record<string, unknown>)[k];
        } catch {
          /* frozen by the host: nothing more Studio can do */
        }
      }
    }
  }
}

if (typeof document !== 'undefined') {
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();
}
