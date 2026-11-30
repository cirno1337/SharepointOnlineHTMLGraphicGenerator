import { describe, expect, it } from 'vitest';
import { chartViewModel, MAX_CATEGORIES } from '../src/core/data/chart';
import type { StudioRecord } from '../src/core/data/types';
import { renderChart } from '../src/core/export/renderChart';
import { validateHtml } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

const schema = listSchema([field('Status', 'choice'), field('Amount', 'number'), field('Title', 'text')]);
const rec = (i: number, Status: string | null, Amount: number | null): StudioRecord => ({ id: String(i), values: { Status, Amount, Title: `Item ${i}` } });
const rows = [rec(1, 'Open', 10), rec(2, 'Open', 5), rec(3, 'Done', 2), rec(4, null, 1), rec(5, 'Waiting', null)];

function page(svg: string): string {
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:"><title>t</title></head><body><main>${svg}</main></body></html>`;
}

describe('chart foundation (static SVG, no script, no CDN)', () => {
  it('count and sum by group, blank groups counted and reported, largest first', () => {
    const c = chartViewModel(rows, schema, { type: 'bar', title: 'By status', groupBy: 'Status', agg: 'count' });
    expect(c.ok && c.points.map((p) => [p.label, p.value])).toEqual([['Open', 2], ['(blank)', 1], ['Done', 1], ['Waiting', 1]]);
    expect(c.ok && c.summary).toContain('1 row without a Status');
    const s = chartViewModel(rows, schema, { type: 'bar', title: 'Amount', groupBy: 'Status', agg: 'sum', valueField: 'Amount' });
    expect(s.ok && s.points.map((p) => [p.label, p.value])).toEqual([['Open', 15], ['Done', 2], ['(blank)', 1]]);
  });

  it('average/min/max need a number column; doughnut refuses negatives; unknown grouping is a message', () => {
    expect(chartViewModel(rows, schema, { type: 'bar', title: 'x', groupBy: 'Status', agg: 'sum', valueField: 'Title' })).toMatchObject({ ok: false });
    expect(chartViewModel(rows, schema, { type: 'bar', title: 'x', groupBy: 'Nope', agg: 'count' })).toMatchObject({ ok: false });
    expect(chartViewModel([rec(1, 'A', -3)], schema, { type: 'doughnut', title: 'x', groupBy: 'Status', agg: 'sum', valueField: 'Amount' })).toMatchObject({ ok: false });
    const avg = chartViewModel(rows, schema, { type: 'line', title: 'x', groupBy: 'Status', agg: 'average', valueField: 'Amount' });
    expect(avg.ok && avg.points.find((p) => p.label === 'Open')?.value).toBe(7.5);
  });

  it('categories are bounded; the rest is combined as Other for count and sum', () => {
    const many = Array.from({ length: 40 }, (_, i) => rec(i, `S${String(i).padStart(2, '0')}`, 1));
    const c = chartViewModel(many, schema, { type: 'bar', title: 'x', groupBy: 'Status', agg: 'count' });
    expect(c.ok && c.points).toHaveLength(MAX_CATEGORIES);
    expect(c.ok && c.points.at(-1)).toMatchObject({ label: 'Other', value: 40 - (MAX_CATEGORIES - 1) });
    expect(c.ok && c.summary).toContain('combined as Other');
  });

  it('renders an accessible SVG with title, description, labelled values and a data table; hostile labels stay text', () => {
    for (const type of ['bar', 'line', 'doughnut'] as const) {
      const vm = chartViewModel([...rows, rec(9, '<img src=x onerror=alert(1)>', 3)], schema, { type, title: 'Status <b>chart</b>', groupBy: 'Status', agg: 'count' });
      const html = renderChart(vm, 'c1');
      expect(html).toContain('role="img"');
      expect(html).toMatch(/<title id="sphs-chart-c1-t">Status &lt;b&gt;chart&lt;\/b&gt;<\/title>/);
      expect(html).toContain('<desc id="sphs-chart-c1-d">');
      expect(html).toContain('<th scope="row">Open</th><td>2</td>');
      expect(html).not.toMatch(/<img|<script|https?:\/\//);
      expect(html).toContain('&lt;img src=x onerror=alert(1)&gt;');
      expect(validateHtml(page(html), { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    }
    expect(renderChart(chartViewModel([], schema, { type: 'bar', title: 'Empty', groupBy: 'Status', agg: 'count' }), 'e')).toContain('No data to chart.');
  });

  it('supports custom maxCategories, palette, and accessible description (TP-003)', () => {
    const many = Array.from({ length: 15 }, (_, i) => rec(i, `Cat${i}`, i + 1));
    const vm = chartViewModel(many, schema, {
      type: 'bar',
      title: 'Top categories',
      description: 'Distribution across top 5 groups.',
      groupBy: 'Status',
      agg: 'count',
      maxCategories: 5,
      palette: 'ocean',
    });
    expect(vm.ok).toBe(true);
    if (!vm.ok) return;
    expect(vm.points).toHaveLength(5);
    expect(vm.points.at(-1)?.label).toBe('Other');
    const html = renderChart(vm, 'c2');
    expect(html).toContain('Distribution across top 5 groups.');
    expect(html).toContain('#004578'); // ocean palette first color
  });
});
