import type { ChartViewModel } from '../data/chart';
import { escapeHtml } from './escape';

/**
 * Static, script-free chart: inline SVG (role="img" with title and description) plus a visible data table, so the
 * chart is never the only carrier of the numbers and colour is never the only distinction (every bar, point and
 * segment is labelled with its group and value). No external resource, no CDN, no Chart.js.
 */
const PALETTE = ['#0f6cbd', '#0b6a0b', '#8a5a00', '#a4262c', '#5c2e91', '#005b70', '#4a4a4a', '#c239b3', '#3a7d00', '#b54800', '#2b579a', '#7a7574'];
const W = 640;
const H = 320;
const PAD = { l: 48, r: 16, t: 16, b: 64 };

function trunc(s: string, n = 18): string {
  return s.length > n ? `${s.slice(0, n - 1)}…` : s;
}

function bar(vm: Extract<ChartViewModel, { ok: true }>): string {
  const max = Math.max(1, ...vm.points.map((p) => p.value));
  const min = Math.min(0, ...vm.points.map((p) => p.value));
  const iw = W - PAD.l - PAD.r;
  const ih = H - PAD.t - PAD.b;
  const bw = iw / Math.max(1, vm.points.length);
  const y = (v: number) => PAD.t + ih - ((v - min) / (max - min || 1)) * ih;
  const zero = y(0);
  const bars = vm.points
    .map((p, i) => {
      const x = PAD.l + i * bw + bw * 0.15;
      const top = Math.min(y(p.value), zero);
      const h = Math.abs(zero - y(p.value));
      const cx = x + bw * 0.35;
      return `<rect x="${x.toFixed(1)}" y="${top.toFixed(1)}" width="${(bw * 0.7).toFixed(1)}" height="${Math.max(h, 1).toFixed(1)}" fill="${PALETTE[i % PALETTE.length]}"/><text x="${cx.toFixed(1)}" y="${(top - 4).toFixed(1)}" text-anchor="middle" font-size="12">${escapeHtml(p.text)}</text><text x="${cx.toFixed(1)}" y="${(H - PAD.b + 16).toFixed(1)}" text-anchor="middle" font-size="12">${escapeHtml(trunc(p.label))}</text>`;
    })
    .join('');
  return `<line x1="${PAD.l}" y1="${zero.toFixed(1)}" x2="${W - PAD.r}" y2="${zero.toFixed(1)}" stroke="#616161"/>${bars}`;
}

function line(vm: Extract<ChartViewModel, { ok: true }>): string {
  const max = Math.max(1, ...vm.points.map((p) => p.value));
  const min = Math.min(0, ...vm.points.map((p) => p.value));
  const iw = W - PAD.l - PAD.r;
  const ih = H - PAD.t - PAD.b;
  const step = vm.points.length > 1 ? iw / (vm.points.length - 1) : 0;
  const xy = vm.points.map((p, i) => [PAD.l + (vm.points.length > 1 ? i * step : iw / 2), PAD.t + ih - ((p.value - min) / (max - min || 1)) * ih] as const);
  const path = xy.map(([x, yy], i) => `${i === 0 ? 'M' : 'L'}${x.toFixed(1)} ${yy.toFixed(1)}`).join(' ');
  const marks = vm.points.map((p, i) => {
    const [x, yy] = xy[i] as readonly [number, number];
    return `<circle cx="${x.toFixed(1)}" cy="${yy.toFixed(1)}" r="4" fill="#0f6cbd"/><text x="${x.toFixed(1)}" y="${(yy - 8).toFixed(1)}" text-anchor="middle" font-size="12">${escapeHtml(p.text)}</text><text x="${x.toFixed(1)}" y="${(H - PAD.b + 16).toFixed(1)}" text-anchor="middle" font-size="12">${escapeHtml(trunc(p.label))}</text>`;
  });
  return `<path d="${path}" fill="none" stroke="#0f6cbd" stroke-width="2"/>${marks.join('')}`;
}

function doughnut(vm: Extract<ChartViewModel, { ok: true }>): string {
  const total = vm.points.reduce((a, p) => a + p.value, 0) || 1;
  const cx = 160;
  const cy = H / 2;
  const r = 110;
  const ir = 62;
  let a0 = -Math.PI / 2;
  const segs = vm.points.map((p, i) => {
    const a1 = a0 + (p.value / total) * Math.PI * 2;
    const large = a1 - a0 > Math.PI ? 1 : 0;
    const pt = (rad: number, ang: number) => `${(cx + rad * Math.cos(ang)).toFixed(1)} ${(cy + rad * Math.sin(ang)).toFixed(1)}`;
    const d = vm.points.length === 1 ? `M${pt(r, 0)} A${r} ${r} 0 1 1 ${pt(r, Math.PI)} A${r} ${r} 0 1 1 ${pt(r, 0)} M${pt(ir, 0)} A${ir} ${ir} 0 1 0 ${pt(ir, Math.PI)} A${ir} ${ir} 0 1 0 ${pt(ir, 0)}Z` : `M${pt(r, a0)} A${r} ${r} 0 ${large} 1 ${pt(r, a1)} L${pt(ir, a1)} A${ir} ${ir} 0 ${large} 0 ${pt(ir, a0)}Z`;
    a0 = a1;
    return `<path d="${d}" fill="${PALETTE[i % PALETTE.length]}" stroke="#fff" stroke-width="2" fill-rule="evenodd"/>`;
  });
  const legend = vm.points.map((p, i) => `<rect x="310" y="${24 + i * 22}" width="14" height="14" fill="${PALETTE[i % PALETTE.length]}"/><text x="330" y="${36 + i * 22}" font-size="13">${escapeHtml(`${trunc(p.label, 28)}: ${p.text} (${Math.round((p.value / total) * 100)}%)`)}</text>`);
  return segs.join('') + legend.join('');
}

export function renderChart(vm: ChartViewModel, id: string): string {
  const safeId = `sphs-chart-${id.replace(/[^A-Za-z0-9_-]/g, '_')}`;
  if (!vm.ok) return `<div class="sphs-data-state" role="status"><strong>${escapeHtml(vm.title)}</strong><span>${escapeHtml(vm.message)}</span></div>`;
  const body = vm.points.length === 0 ? '' : vm.type === 'bar' ? bar(vm) : vm.type === 'line' ? line(vm) : doughnut(vm);
  const rows = vm.points.map((p) => `<tr><th scope="row">${escapeHtml(p.label)}</th><td>${escapeHtml(p.text)}</td></tr>`).join('');
  return (
    `<figure class="sphs-chart" aria-labelledby="${safeId}-cap">` +
    `<figcaption id="${safeId}-cap">${escapeHtml(vm.title)}</figcaption>` +
    `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-labelledby="${safeId}-t ${safeId}-d" font-family="Segoe UI, sans-serif"><title id="${safeId}-t">${escapeHtml(vm.title)}</title><desc id="${safeId}-d">${escapeHtml(vm.summary)}</desc>${body}</svg>` +
    `<p class="sphs-data-note">${escapeHtml(vm.summary)}</p>` +
    (vm.points.length ? `<div class="sphs-scroll" role="region" aria-label="${escapeHtml(`${vm.title} (data)`)}" tabindex="0"><table class="sphs-data-table"><caption>${escapeHtml(`${vm.title}: data`)}</caption><thead><tr><th scope="col">${escapeHtml(vm.groupLabel)}</th><th scope="col">${escapeHtml(vm.valueLabel)}</th></tr></thead><tbody>${rows}</tbody></table></div>` : '') +
    `</figure>`
  );
}
