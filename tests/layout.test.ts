import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import type { DataKpiComponent } from '../src/core/data/binding';
import { renderPage } from '../src/core/export/render';
import { emptyProject, flattenComponents, newComponent, parseProject, projectAtRest, type Project } from '../src/core/project';
import { buildBaselineProject } from '../src/core/templates/baseline';
import { validateHtml, validateProject } from '../src/core/validate';

const sha = (s: string) => createHash('sha256').update(s, 'utf8').digest('hex');

describe('Responsive layout system (TP-007) and Timeline', () => {
  it('preserves baseline template export byte-identity', () => {
    const p = buildBaselineProject();
    for (const c of p.page.components) if (c.type === 'link' && c.id === 'b-link-same') c.href = '/sites/example-site/SitePages/Home.aspx';
    const html = renderPage(p, { exportedAt: '2026-01-02T03:04:05.000Z', studioBuild: '0.2.0+golden' });
    expect(new TextEncoder().encode(html).length).toBe(6441); // D-051: 6556 minus the removed CSP meta line (115 bytes)
    expect(sha(html)).toBe('6b77e8aa21c861dd41207f561606063918e84ec65bdff32b8ecb9995ecc91d7d');
  });

  it('supports section layouts (stack, container, 2-column, 3-column, grid) with responsive stacking and deterministic export', () => {
    const p = emptyProject();
    p.page.components.push({
      id: 'sec1',
      type: 'section',
      title: 'Summary metrics',
      layout: 'columns-3',
      gap: 'normal',
      maxWidth: 'wide',
      align: 'center',
      background: 'surface',
      border: 'accent',
      padding: 'normal',
      children: [
        { id: 'k1', type: 'kpi', label: 'Open', value: '12', prefix: '', suffix: '' },
        { id: 'k2', type: 'kpi', label: 'In progress', value: '5', prefix: '', suffix: '' },
        { id: 'k3', type: 'kpi', label: 'Done', value: '48', prefix: '', suffix: '' },
      ],
    });

    const parsed = parseProject(JSON.parse(JSON.stringify(p)));
    expect(parsed.ok).toBe(true);

    const html1 = renderPage(p);
    const html2 = renderPage(p);
    expect(html1).toBe(html2);
    expect(html1).toContain('sphs-section--columns-3');
    expect(html1).toContain('sphs-section--mw-wide');
    expect(html1).toContain('sphs-section--bg-surface');
    expect(html1).toContain('sphs-section--border-accent');
    expect(html1).toContain('aria-label="Summary metrics"');
    expect(html1).toContain('@media (max-width:44rem)');
    // Accessible order preserved: Open -> In progress -> Done
    expect(html1.indexOf('Open')).toBeLessThan(html1.indexOf('In progress'));
    expect(html1.indexOf('In progress')).toBeLessThan(html1.indexOf('Done'));
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateHtml(html1, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
  });

  it('flattens nested components and enforces ZERO_DATA_AT_REST inside sections', () => {
    const liveKpi: DataKpiComponent = {
      id: 'dk1',
      type: 'dataKpi',
      label: 'Count',
      calc: { fn: 'count' },
      prefix: '',
      suffix: '',
      emptyText: 'None',
      binding: {
        dataSourceId: 'ds1',
        fields: [],
        filters: [],
        sorts: [],
        mode: 'live',
        snapshot: {
          takenAt: '2026-11-30T00:00:00Z',
          confirmedAt: '2026-11-30T00:00:00Z',
          fields: ['Title'],
          rows: [{ id: '1', values: { Title: 'SECRET_NESTED_ROW' } }],
          partial: false,
          filtersKey: '[]',
        },
      },
    };
    const p: Project = {
      ...emptyProject(),
      page: {
        ...emptyProject().page,
        components: [
          {
            id: 'sec',
            type: 'section',
            title: 'Metrics',
            layout: 'columns-2',
            gap: 'normal',
            maxWidth: 'medium',
            align: 'left',
            background: 'none',
            border: 'subtle',
            padding: 'normal',
            children: [liveKpi],
          },
        ],
      },
    };
    expect(flattenComponents(p.page.components).map((c) => c.id)).toEqual(['sec', 'dk1']);
    const clean = projectAtRest(p);
    expect(JSON.stringify(clean)).not.toContain('SECRET_NESTED_ROW');
  });

  it('renders semantic ordered timeline with text status (never color-only)', () => {
    const p = emptyProject();
    const tl = newComponent('timeline');
    p.page.components.push(tl);
    const html = renderPage(p);
    expect(html).toContain('<ol class="sphs-timeline__list">');
    expect(html).toContain('Complete');
    expect(html).toContain('In progress');
    expect(validateProject(p).filter((i) => i.severity === 'error')).toEqual([]);
    expect(validateHtml(html, { profile: 'static-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
  });
});
