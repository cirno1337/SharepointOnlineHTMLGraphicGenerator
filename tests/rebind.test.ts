import { describe, expect, it } from 'vitest';
import { applySourceRebind, findRebindableSources, planSourceRebind, selectableTargetFields } from '../src/core/data/rebind';
import { createDataSource, includedFields } from '../src/core/data/source';
import { resolveData } from '../src/core/data/viewModel';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { flattenComponents } from '../src/core/project';
import { buildTemplateProject } from '../src/core/templates/catalog';
import { isDataComponent } from '../src/core/data/binding';
import { validateProject } from '../src/core/validate';
import { fixtureItems, fixtureNativeSchema } from './dataFixtures';

function buildFixtureTargetSource() {
  const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'edge session' });
  return createDataSource({
    id: 'ds-real-issues',
    schema,
    connector: 'browser-bridge',
    profileAlias: 'edge session',
    siteAlias: 'con***.sharepoint.com/sites/Projects',
    listTitle: 'Issues',
    listServerRelativeUrl: '/sites/Projects/Lists/Issues',
    listId: fixtureNativeSchema().list.Id,
  });
}

describe('BUG-P0-03 Source Rebind workflow', () => {
  it('detects synthetic template sources including components nested inside Sections', () => {
    const project = buildTemplateProject('sharepoint-list-dashboard');
    const refs = findRebindableSources(project);
    expect(refs).toHaveLength(1);
    expect(refs[0]!.id).toBe('ds-demo-delivery');
    expect(refs[0]!.isTemplatePlaceholder).toBe(true);
    expect(refs[0]!.componentIds.length).toBeGreaterThanOrEqual(4);
  });

  it('plans matched, missing, and incompatible fields without ever auto-approving hidden or system fields', () => {
    const base = buildTemplateProject('technical-preview-demo');
    const target = buildFixtureTargetSource();
    const project = {
      ...base,
      page: { ...base.page, dataSources: [...base.page.dataSources, target] },
    };

    const plan = planSourceRebind(project, 'ds-demo-delivery', target);
    expect(plan.affectedComponentIds.length).toBeGreaterThanOrEqual(4);

    const byField = new Map(plan.entries.map((e) => [e.sourceField, e]));
    expect(byField.get('Title')?.status).toBe('matched');
    expect(byField.get('Status')?.status).toBe('matched');
    expect(byField.get('Budget')?.status).toBe('matched');
    expect(byField.get('DueDate')?.status).toBe('matched');
    expect(byField.get('Notes')?.status).toBe('matched');
    expect(byField.get('Phase')?.status).toBe('missing');
    expect(byField.get('Owner')?.status).toBe('missing');

    // Hidden and system target fields must never appear in selectableTargetFields or auto-approval
    const selectableNames = new Set(selectableTargetFields(target).map((f) => f.internalName));
    expect(selectableNames.has('SecretHidden')).toBe(false);
    expect(selectableNames.has('FileSystemObjectType')).toBe(false);

    // Override Budget (used in SUM calc) with Title (text) -> explicitly flagged incompatible, never matched
    const badPlan = planSourceRebind(project, 'ds-demo-delivery', target, { Budget: 'Title' });
    const budgetEntry = badPlan.entries.find((e) => e.sourceField === 'Budget');
    expect(budgetEntry?.status).toBe('incompatible');
    expect(budgetEntry?.mappedTo).toBeNull();
    expect(badPlan.incompatibleCount).toBe(1);

    // Even forcing a hidden field name via override does not select or approve it
    const hiddenOverride = planSourceRebind(project, 'ds-demo-delivery', target, { Owner: 'SecretHidden' });
    const ownerEntry = hiddenOverride.entries.find((e) => e.sourceField === 'Owner');
    expect(ownerEntry?.mappedTo).toBeNull();
    expect(target.fieldSettings.SecretHidden?.include).toBe(false);
  });

  it('rebinds top-level and section children, strips synthetic snapshot rows, preserves target permissions, and rehydrates from preview', () => {
    const base = buildTemplateProject('technical-preview-demo');
    const target = buildFixtureTargetSource();
    const project = {
      ...base,
      page: { ...base.page, dataSources: [...base.page.dataSources, target] },
    };

    // Map missing Phase -> Status and Owner -> Author
    const plan = planSourceRebind(project, 'ds-demo-delivery', target, { Phase: 'Status', Owner: 'Author' });
    expect(plan.missingCount).toBe(0);
    expect(plan.incompatibleCount).toBe(0);

    const rebound = applySourceRebind(project, plan, { removeFromSource: true });
    expect(rebound.page.dataSources.map((d) => d.id)).toEqual([target.id]);

    const dataComps = flattenComponents(rebound.page.components).filter(isDataComponent);
    expect(dataComps.length).toBeGreaterThanOrEqual(7);
    for (const c of dataComps) {
      expect(c.binding.dataSourceId).toBe(target.id);
      expect(c.binding.mode).toBe('design-preview');
      expect(c.binding.snapshot).toBeUndefined();
    }

    // Rehydrate with preview sample rows from target
    const normalized = normalizeItems(fixtureItems(10), target.schema, includedFields(target), 10);
    const resolved = resolveData(rebound.page.components[1]!.type === 'section' ? rebound.page.components[1]!.children[0]! as never : dataComps[0]!, [target], {
      target: 'editor',
      previews: { [target.id]: { fields: Object.keys(target.fieldSettings), rows: normalized.records, partial: normalized.partial, at: '2026-11-30T12:00:00Z' } },
      connected: [target.id],
    });
    expect(resolved.state).toBe('ready');
    expect(resolved.records).toHaveLength(10);

    // Export readiness detects missing filter/mode blockers instead of silent failure
    const exportIssues = validateProject(rebound);
    expect(exportIssues.some((i) => i.code === 'data-preview-not-exportable')).toBe(true);
    expect(exportIssues.some((i) => i.code === 'data-source-missing')).toBe(false);
  });
});
