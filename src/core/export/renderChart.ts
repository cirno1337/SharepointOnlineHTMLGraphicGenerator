import type { ChartPalette } from '../data/binding';
import type { ChartViewModel } from '../data/chart';
import { escapeHtml } from './escape';

/**
 * Static, script-free chart: inline SVG (role="img" with title and description) plus a visible data table, so the
 * chart is never the only carrier of the numbers and colour is never the only distinction (every bar, point and
 * segment is labelled with its group and value). No external resource, no CDN, no Chart.js.
 *
 * The chart is built once as a neutral element tree (`chartTree`). An export serializes it to escaped HTML
 * (`renderChart`); the List LiveData runtime turns the same tree into DOM nodes with createElement(NS) and text nodes
 * only, so a live chart and a snapshot chart can never differ and no list value is ever parsed as markup.
 */
export interface ChartNode {
  t: string;
  a?: Record<string, string>;
  c?: (ChartNode | string)[];
}

const PALETTES: Record<ChartPalette, readonly string[]> = {
  default: ['#0f6cbd', '#0b6a0b', '#8a5a00', '#a4262c', '#5c2e91', '#005b70', '#4a4a4a', '#c239b3', '#3a7d00', '#b54800', '#2b579a', '#7a7574'],
  ocean: ['#004578', '#0078d4', '#005b70', '#038387', '#4f6bed', '#2b579a', '#107c10', '#5c2e91', '#3b3a39', '#004e8c', '#008272', '#605e5c'],
  earth: ['#8a5a00', '#b54800', '#0b6a0b', '#7a7574', '#a4262c', '#4a4a4a', '#3a7d00', '#605e5c', '#986f0b', '#8e562e', '#498205', '#323130'],
  'high-contrast': ['#000000', '#004578', '#a4262c', '#0b6a0b', '#5c2e91', '#8a5a00', '#005b70', '#323130', '#4f6bed', '#b54800', '#2b579a', '#605e5c'],
};
const W = 640;
const H = 320;
const PAD = { l: 48, r: 16, t: 24, b: 64 };
type OkVm = Extract<ChartViewModel, { ok: true }>;

const n = (t: string, a?: Record<string, string>, c?: (ChartNode | string)[]): ChartNode => ({ t, ...(a ? { a } : {}), ...(c ? { c } : {}) });
const f1 = (v: number) => v.toFixed(1);

function trunc(s: string, max = 18): string {
  return s.length > max ? `${s.slice(0, max - 1)}…` : s;
}

function label(x: number, y: number, text: string, size = 12): ChartNode {
  return n('text', { x: f1(x), y: f1(y), 'text-anchor': 'middle', 'font-size': String(size) }, [text]);
}

function bar(vm: OkVm, colors: readonly string[]): ChartNode[] {
  const max = Math.max(1, ...vm.points.map((p) => p.value));
  const min = Math.min(0, ...vm.points.map((p) => p.value));
  const iw = W - PAD.l - PAD.r;
  const ih = H - PAD.t - PAD.b;
  const bw = iw / Math.max(1, vm.points.length);
  const y = (v: number) => PAD.t + ih - ((v - min) / (max - min || 1)) * ih;
  const zero = y(0);
  const out: ChartNode[] = [n('line', { x1: String(PAD.l), y1: f1(zero), x2: String(W - PAD.r), y2: f1(zero), stroke: '#616161' })];
  vm.points.forEach((p, i) => {
    const x = PAD.l + i * bw + bw * 0.15;
    const top = Math.min(y(p.value), zero);
    const h = Math.abs(zero - y(p.value));
    const cx = x + bw * 0.35;
    out.push(n('rect', { x: f1(x), y: f1(top), width: f1(bw * 0.7), height: f1(Math.max(h, 1)), fill: colors[i % colors.length] as string }));
    out.push(label(cx, top - 4, p.text));
    out.push(label(cx, H - PAD.b + 16, trunc(p.label)));
  });
  return out;
}

function line(vm: OkVm, colors: readonly string[]): ChartNode[] {
  const max = Math.max(1, ...vm.points.map((p) => p.value));
  const min = Math.min(0, ...vm.points.map((p) => p.value));
  const iw = W - PAD.l - PAD.r;
  const ih = H - PAD.t - PAD.b;
  const step = vm.points.length > 1 ? iw / (vm.points.length - 1) : 0;
  const xy = vm.points.map((p, i) => [PAD.l + (vm.points.length > 1 ? i * step : iw / 2), PAD.t + ih - ((p.value - min) / (max - min || 1)) * ih] as const);
  const d = xy.map(([x, yy], i) => `${i === 0 ? 'M' : 'L'}${f1(x)} ${f1(yy)}`).join(' ');
  const stroke = colors[0] ?? '#0f6cbd';
  const out: ChartNode[] = [n('path', { d, fill: 'none', stroke, 'stroke-width': '2' })];
  vm.points.forEach((p, i) => {
    const [x, yy] = xy[i] as readonly [number, number];
    out.push(n('circle', { cx: f1(x), cy: f1(yy), r: '4', fill: stroke }));
    out.push(label(x, yy - 8, p.text));
    out.push(label(x, H - PAD.b + 16, trunc(p.label)));
  });
  return out;
}

function doughnut(vm: OkVm, colors: readonly string[]): ChartNode[] {
  const total = vm.points.reduce((a, p) => a + p.value, 0) || 1;
  const cx = 160;
  const cy = H / 2;
  const r = 110;
  const ir = 62;
  let a0 = -Math.PI / 2;
  const pt = (rad: number, ang: number) => `${f1(cx + rad * Math.cos(ang))} ${f1(cy + rad * Math.sin(ang))}`;
  const out: ChartNode[] = [];
  vm.points.forEach((p, i) => {
    const a1 = a0 + (p.value / total) * Math.PI * 2;
    const large = a1 - a0 > Math.PI ? 1 : 0;
    const d = vm.points.length === 1 ? `M${pt(r, 0)} A${r} ${r} 0 1 1 ${pt(r, Math.PI)} A${r} ${r} 0 1 1 ${pt(r, 0)} M${pt(ir, 0)} A${ir} ${ir} 0 1 0 ${pt(ir, Math.PI)} A${ir} ${ir} 0 1 0 ${pt(ir, 0)}Z` : `M${pt(r, a0)} A${r} ${r} 0 ${large} 1 ${pt(r, a1)} L${pt(ir, a1)} A${ir} ${ir} 0 ${large} 0 ${pt(ir, a0)}Z`;
    a0 = a1;
    out.push(n('path', { d, fill: colors[i % colors.length] as string, stroke: '#fff', 'stroke-width': '2', 'fill-rule': 'evenodd' }));
  });
  vm.points.forEach((p, i) => {
    out.push(n('rect', { x: '310', y: String(24 + i * 22), width: '14', height: '14', fill: colors[i % colors.length] as string }));
    out.push(n('text', { x: '330', y: String(36 + i * 22), 'font-size': '13' }, [`${trunc(p.label, 28)}: ${p.text} (${Math.round((p.value / total) * 100)}%)`]));
  });
  return out;
}

/** The chart as an element tree. `id` only shapes element ids; it is a component id, never a list value. */
export function chartTree(vm: ChartViewModel, id: string, opts: { showTable?: boolean; note?: string } = {}): ChartNode {
  const safeId = `sphs-chart-${id.replace(/[^A-Za-z0-9_-]/g, '_')}`;
  if (!vm.ok) return n('div', { class: 'sphs-data-state', role: 'status' }, [n('strong', undefined, [vm.title]), n('span', undefined, [vm.message])]);
  const colors = PALETTES[vm.palette ?? 'default'] ?? PALETTES.default;
  const body = vm.points.length === 0 ? [] : vm.type === 'bar' ? bar(vm, colors) : vm.type === 'line' ? line(vm, colors) : doughnut(vm, colors);
  const desc = vm.description ? `${vm.description} ${vm.summary}` : vm.summary;
  const kids: ChartNode[] = [
    n('figcaption', { id: `${safeId}-cap` }, [vm.title]),
    ...(vm.description ? [n('p', { class: 'sphs-chart__desc' }, [vm.description])] : []),
    n('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', role: 'img', 'aria-labelledby': `${safeId}-t ${safeId}-d`, 'font-family': 'Segoe UI, sans-serif' }, [n('title', { id: `${safeId}-t` }, [vm.title]), n('desc', { id: `${safeId}-d` }, [desc]), ...body]),
    n('p', { class: 'sphs-data-note' }, [opts.note ? `${vm.summary} ${opts.note}` : vm.summary]),
  ];
  if (vm.points.length && opts.showTable !== false) {
    const rows = vm.points.map((p) => n('tr', undefined, [n('th', { scope: 'row' }, [p.label]), n('td', undefined, [p.text])]));
    kids.push(
      n('div', { class: 'sphs-scroll', role: 'region', 'aria-label': `${vm.title} (data)`, tabindex: '0' }, [
        n('table', { class: 'sphs-data-table' }, [n('caption', undefined, [`${vm.title}: data`]), n('thead', undefined, [n('tr', undefined, [n('th', { scope: 'col' }, [vm.groupLabel]), n('th', { scope: 'col' }, [vm.valueLabel])])]), n('tbody', undefined, rows)]),
      ]),
    );
  }
  return n('figure', { class: 'sphs-chart', 'aria-labelledby': `${safeId}-cap`, 'data-sphs-data': 'chart' }, kids);
}

/** Escaped HTML for an export. Every text and attribute value is escaped. */
export function chartToHtml(node: ChartNode | string): string {
  if (typeof node === 'string') return escapeHtml(node);
  const attrs = Object.entries(node.a ?? {})
    .map(([k, v]) => ` ${k}="${escapeHtml(v)}"`)
    .join('');
  return `<${node.t}${attrs}>${(node.c ?? []).map(chartToHtml).join('')}</${node.t}>`;
}

export function renderChart(vm: ChartViewModel, id: string, opts: { showTable?: boolean; note?: string } = {}): string {
  return chartToHtml(chartTree(vm, id, opts));
}
