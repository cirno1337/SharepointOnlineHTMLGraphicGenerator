import { describe, expect, it } from 'vitest';
import { applyBatchSnapshotPlan, applySourceLiveMode, prepareBatchSnapshotPlan } from '../src/core/data/rebind';
import { createDataSource, includedFields } from '../src/core/data/source';
import { computeExportReadiness, groupExportIssues } from '../src/core/exportReadiness';
import { renderPage } from '../src/core/export/render';
import { emptyProject, flattenComponents, type Project } from '../src/core/project';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { buildTemplateProject } from '../src/core/templates/catalog';
import { validateProject } from '../src/core/validate';
import { isDataComponent, type DataComponent } from '../src/core/data/binding';
import { fixtureItems, fixtureNativeSchema } from './dataFixtures';

function buildMultiComponentPreviewProject(): { project: Project; source: ReturnType<typeof createDataSource> } {
  const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'edge session' });
  const source = createDataSource({
    id: 'ds-tickety',
    schema,
    connector: 'browser-bridge',
    profileAlias: 'edge session',
    siteAlias: 'con***.sharepoint.com/sites/Projects',
    listTitle: 'Tickety',
    listServerRelativeUrl: '/sites/Projects/Lists/Issues',
    listId: fixtureNativeSchema().list.Id,
  });
  source.live = {
    kind: 'sharepoint-list-livedata',
    webUrl: 'https://contoso.sharepoint.com/sites/Projects',
    listId: fixtureNativeSchema().list.Id,
    acknowledgedExperimental: true,
  };

  const base = buildTemplateProject('sharepoint-list-dashboard');
  const comps = base.page.components.map((c) => {
    if (c.type === 'section') {
      return {
        ...c,
        children: c.children.map((ch) =>
          isDataComponent(ch)
            ? {
                ...ch,
                binding: {
                  ...ch.binding,
                  dataSourceId: source.id,
                  mode: 'design-preview' as const,
                  fields: ch.binding.fields.map((f) => (f === 'Phase' || f === 'Owner' ? 'Status' : f)),
                },
                ...(ch.type === 'dataChart' ? { chart: { ...ch.chart, groupBy: 'Status' } } : {}),
              }
            : ch,
        ),
      };
    }
    return isDataComponent(c)
      ? {
          ...c,
          binding: {
            ...c.binding,
            dataSourceId: source.id,
            mode: 'design-preview' as const,
            fields: c.binding.fields.map((f) => (f === 'Phase' || f === 'Owner' ? 'Status' : f)),
          },
          ...(c.type === 'dataChart' ? { chart: { ...c.chart, groupBy: 'Status' } } : {}),
        }
      : c;
  });

  const project: Project = {
    ...base,
    page: { ...base.page, dataSources: [source], components: comps },
  };
  return { project, source };
}

describe('Grouped Export Readiness blockers and source-level mode workflows', () => {
  it('groups repeated data-preview-not-exportable errors for one source while keeping warnings and single errors distinct', () => {
    const { project } = buildMultiComponentPreviewProject();
    const issues = validateProject(project);
    const html = renderPage(project);
    const readiness = computeExportReadiness(project, html, issues);

    const previewGroup = readiness.groupedIssues.find((g) => g.code === 'data-preview-not-exportable');
    expect(previewGroup).toBeDefined();
    expect(previewGroup?.componentIds).toHaveLength(4);
    expect(previewGroup?.headline).toContain('4 components use Preview-only data from “Tickety”');
    expect(previewGroup?.actionHint).toBe('data-mode');
    expect(previewGroup?.severity).toBe('error');

    // Never merges errors and warnings together
    const grouped = groupExportIssues(
      [
        { severity: 'error', code: 'x', message: 'err', componentId: 'sld-k1' },
        { severity: 'warning', code: 'x', message: 'warn', componentId: 'sld-k1' },
      ],
      project,
    );
    expect(grouped).toHaveLength(2);
    expect(grouped[0]?.severity).toBe('error');
    expect(grouped[1]?.severity).toBe('warning');
  });

  it('prepares and applies batch snapshots only after explicit plan commit', () => {
    const { project, source } = buildMultiComponentPreviewProject();
    const normalized = normalizeItems(fixtureItems(10), source.schema, includedFields(source), 10);
    const sample = { fields: includedFields(source), rows: normalized.records, partial: normalized.partial, at: '2026-11-30T12:00:00Z' };

    const plan = prepareBatchSnapshotPlan(project.page.components, source, sample);
    expect(plan.items).toHaveLength(4);
    expect(plan.skipped).toHaveLength(0);

    const updated = applyBatchSnapshotPlan(project.page.components, plan);
    const dataComps = flattenComponents(updated).filter(isDataComponent);
    expect(dataComps.every((c) => c.binding.mode === 'snapshot' && c.binding.snapshot && c.binding.snapshot.rows.length > 0)).toBe(true);
  });

  it('applies Live mode only to compatible components and skips unapproved hidden/system fields with zero snapshot rows', () => {
    const { project, source } = buildMultiComponentPreviewProject();
    const baseComps = [...project.page.components];
    // Add an incompatible component referencing a hidden/unapproved field
    baseComps.push({
      id: 'bad-hidden-tbl',
      type: 'dataTable',
      caption: 'Hidden col table',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 10,
      emptyText: 'None',
      binding: { dataSourceId: source.id, fields: ['SecretHidden'], filters: [], sorts: [], mode: 'design-preview' },
    });

    const res = applySourceLiveMode(baseComps, source);
    expect(res.appliedCount).toBe(4);
    expect(res.skipped).toHaveLength(1);
    expect(res.skipped[0]?.componentId).toBe('bad-hidden-tbl');
    const updatedHidden = flattenComponents(res.nextComponents).find((c) => c.id === 'bad-hidden-tbl');
    expect(updatedHidden?.type === 'dataTable' ? updatedHidden.binding.mode : '').toBe('design-preview');

    // Switched components have zero snapshot rows
    const liveOnes = flattenComponents(res.nextComponents).filter(
      (c): c is DataComponent => isDataComponent(c) && c.binding.mode === 'live',
    );
    expect(liveOnes).toHaveLength(4);
    for (const l of liveOnes) expect(l.binding.snapshot).toBeUndefined();

    // Unflagged project keeps export blocked if components are in live mode; in flagged build ONLY the skipped hidden-field component remains blocked
    const liveProj = { ...project, page: { ...project.page, exportProfile: 'interactive-safe' as const, components: res.nextComponents } };
    expect(validateProject(liveProj, { listLiveEnabled: false }).some((i) => i.code === 'data-live-disabled')).toBe(true);
    const flaggedErrors = validateProject(liveProj, { listLiveEnabled: true }).filter((i) => i.severity === 'error');
    expect(flaggedErrors.map((e) => e.componentId)).toEqual(['bad-hidden-tbl']);
    expect(flaggedErrors[0]?.code).toBe('data-field-missing');
  });

  it('keeps single empty-page error verbatim without false grouping', () => {
    const p = emptyProject();
    const ep = { ...p, page: { ...p.page, components: [] } };
    const issues = validateProject(ep);
    const readiness = computeExportReadiness(ep, renderPage(ep), issues);
    expect(readiness.groupedIssues.length).toBe(issues.length);
    expect(readiness.groupedIssues[0]?.headline).toBe(issues[0]?.message);
  });
});
