import { flattenComponents, mapComponents, type Component, type Project } from '../project';
import { isCalcValid, isChartValid, isDataComponent, neededFields, validFilterOps, type DataComponent, type Snapshot } from './binding';
import { buildSnapshot, snapshotSummary } from './snapshot';
import { resolveData, type PreviewSample } from './viewModel';
import type { DataSource, StudioField } from './types';

export interface RebindSourceRef {
  id: string;
  displayName: string;
  kind: 'existing' | 'missing';
  isTemplatePlaceholder: boolean;
  componentIds: string[];
}

export type FieldMappingStatus = 'matched' | 'missing' | 'incompatible';

export interface FieldMappingEntry {
  sourceField: string;
  status: FieldMappingStatus;
  mappedTo: string | null;
  reason: string;
  usedByComponentIds: string[];
  targetApproved: boolean;
}

export interface RebindPlan {
  fromSourceId: string;
  toSourceId: string;
  affectedComponentIds: string[];
  affectedLabels: string[];
  entries: FieldMappingEntry[];
  matchedCount: number;
  missingCount: number;
  incompatibleCount: number;
  unapprovedMatchedFields: string[];
}

function componentLabel(c: DataComponent): string {
  switch (c.type) {
    case 'dataTable':
      return `Data table: ${c.caption || c.id}`;
    case 'dataKpi':
      return `Data KPI: ${c.label || c.id}`;
    case 'dataCards':
      return `Data cards: ${c.caption || c.id}`;
    case 'dataChart':
      return `Data chart: ${c.caption || c.id}`;
  }
}

/**
 * Template markers that describe the synthetic demo data (v0.5 P0 backlog, D-048). They are removed from a component's
 * caption or label when it is rebound away from a synthetic placeholder source, so "(synthetic snapshot)" never
 * survives on real data. Captions the author wrote without a marker are left alone.
 */
export const TEMPLATE_MARKERS: readonly RegExp[] = [/\s*\(synthetic(?: snapshot| sample data| data)?\)\s*$/i];

export function stripTemplateMarkers(text: string): string {
  let out = text;
  for (const m of TEMPLATE_MARKERS) out = out.replace(m, '');
  return out === text ? text : out.trimEnd();
}

function withoutTemplateMarkers(c: DataComponent): DataComponent {
  switch (c.type) {
    case 'dataTable':
    case 'dataCards':
    case 'dataChart': {
      const caption = stripTemplateMarkers(c.caption);
      return caption === c.caption ? c : { ...c, caption };
    }
    case 'dataKpi': {
      const label = stripTemplateMarkers(c.label);
      return label === c.label ? c : { ...c, label };
    }
  }
}

function isSyntheticPlaceholder(ds: DataSource | undefined): boolean {
  if (!ds) return false;
  return ds.id.startsWith('ds-demo-') || (ds.connection.connector === 'schema-import' && ds.connection.profileAlias === 'synthetic-demo');
}

/** Lists every source id currently referenced by at least one data component (excluding `excludeSourceId`). */
export function findRebindableSources(project: Project, excludeSourceId?: string): RebindSourceRef[] {
  const bySource = new Map<string, string[]>();
  for (const c of flattenComponents(project.page.components)) {
    if (!isDataComponent(c)) continue;
    const id = c.binding.dataSourceId;
    if (!id || id === excludeSourceId) continue;
    const list = bySource.get(id);
    if (list) list.push(c.id);
    else bySource.set(id, [c.id]);
  }
  const out: RebindSourceRef[] = [];
  for (const [id, componentIds] of bySource) {
    const existing = project.page.dataSources.find((d) => d.id === id);
    out.push({
      id,
      displayName: existing?.displayName ?? `Missing source (${id})`,
      kind: existing ? 'existing' : 'missing',
      isTemplatePlaceholder: !existing || isSyntheticPlaceholder(existing),
      componentIds,
    });
  }
  return out;
}

/** Allowed selectable fields on a target data source (never hidden or SharePoint system fields). */
export function selectableTargetFields(toSource: DataSource): StudioField[] {
  return toSource.schema.fields.filter((f) => !f.hidden && !f.system);
}

function findAutoMatch(sourceField: string, targetFields: readonly StudioField[]): StudioField | null {
  const exact = targetFields.find((f) => f.internalName === sourceField);
  if (exact) return exact;
  const lower = sourceField.toLowerCase();
  const byInternal = targetFields.filter((f) => f.internalName.toLowerCase() === lower);
  if (byInternal.length === 1) return byInternal[0] ?? null;
  const byDisplay = targetFields.filter((f) => f.displayName.toLowerCase() === lower);
  if (byDisplay.length === 1) return byDisplay[0] ?? null;
  return null;
}

function checkFieldCompatibility(sourceField: string, target: StudioField, components: readonly DataComponent[], resolveField: (name: string) => StudioField | undefined): string | null {
  for (const c of components) {
    if (c.type === 'dataKpi' && c.calc.field === sourceField && !isCalcValid(c.calc.fn, target)) {
      return `Incompatible for KPI calculation “${c.calc.fn}”: “${target.displayName}” is ${target.type}.`;
    }
    if (c.type === 'dataChart') {
      if (c.chart.groupBy === sourceField && !isChartValid('count', target, undefined)) {
        return `Incompatible for chart grouping: “${target.displayName}” is ${target.type}.`;
      }
      if (c.chart.agg !== 'count' && c.chart.valueField === sourceField) {
        const groupField = resolveField(c.chart.groupBy);
        if (target.type !== 'number' && target.type !== 'currency' && target.type !== 'counter') {
          return `Incompatible for chart value “${c.chart.agg}”: “${target.displayName}” is ${target.type}.`;
        }
        if (groupField && !isChartValid(c.chart.agg, groupField, target)) {
          return `Incompatible for chart value “${c.chart.agg}”: “${target.displayName}” is ${target.type}.`;
        }
      }
    }
    for (const flt of c.binding.filters) {
      if (flt.field === sourceField && !validFilterOps(target.type).includes(flt.op)) {
        return `Incompatible for filter “${flt.op}”: “${target.displayName}” is ${target.type}.`;
      }
    }
  }
  return null;
}

/**
 * Plans rebinding all data components referencing `fromSourceId` onto `toSource`.
 * - Hidden and system fields are never auto-matched or auto-approved.
 * - Incompatible target fields are never silently remapped.
 * - Optional `overrides` maps source internalName -> chosen target internalName (or ''/null to leave unmapped).
 */
export function planSourceRebind(
  project: Project,
  fromSourceId: string,
  toSource: DataSource,
  overrides: Record<string, string | null | undefined> = {},
): RebindPlan {
  const affected = flattenComponents(project.page.components).filter(
    (c): c is DataComponent => isDataComponent(c) && c.binding.dataSourceId === fromSourceId,
  );
  const selectable = selectableTargetFields(toSource);
  const byName = new Map(selectable.map((f) => [f.internalName, f]));
  const hiddenByName = new Map(toSource.schema.fields.filter((f) => f.hidden || f.system).map((f) => [f.internalName, f]));

  const fieldsMap = new Map<string, DataComponent[]>();
  for (const c of affected) {
    for (const f of neededFields(c)) {
      const arr = fieldsMap.get(f);
      if (arr) arr.push(c);
      else fieldsMap.set(f, [c]);
    }
  }

  // First determine preliminary candidate target per source field so chart value/group checks have context.
  const preliminaryTarget = new Map<string, StudioField | null>();
  for (const sourceField of fieldsMap.keys()) {
    const hasOverride = Object.prototype.hasOwnProperty.call(overrides, sourceField);
    if (hasOverride) {
      const ov = overrides[sourceField];
      preliminaryTarget.set(sourceField, ov ? (byName.get(ov) ?? null) : null);
    } else {
      preliminaryTarget.set(sourceField, findAutoMatch(sourceField, selectable));
    }
  }

  const resolveField = (name: string) => preliminaryTarget.get(name) ?? undefined;
  const entries: FieldMappingEntry[] = [];
  const unapprovedMatchedFields: string[] = [];

  for (const [sourceField, users] of fieldsMap) {
    const hasOverride = Object.prototype.hasOwnProperty.call(overrides, sourceField);
    const ovValue = hasOverride ? overrides[sourceField] : undefined;
    const target = preliminaryTarget.get(sourceField) ?? null;

    if (!target) {
      const hiddenHit = hiddenByName.get(ovValue || sourceField);
      entries.push({
        sourceField,
        status: 'missing',
        mappedTo: null,
        reason: hiddenHit
          ? `“${hiddenHit.displayName}” is hidden/system and is never auto-approved.`
          : hasOverride && !ovValue
            ? 'Left unmapped by choice.'
            : `No matching visible column for “${sourceField}” in “${toSource.displayName}”.`,
        usedByComponentIds: users.map((u) => u.id),
        targetApproved: false,
      });
      continue;
    }

    const compatError = checkFieldCompatibility(sourceField, target, users, resolveField);
    const targetApproved = toSource.fieldSettings[target.internalName]?.include === true;
    if (compatError) {
      entries.push({
        sourceField,
        status: 'incompatible',
        mappedTo: null,
        reason: compatError,
        usedByComponentIds: users.map((u) => u.id),
        targetApproved,
      });
      continue;
    }

    if (!targetApproved) unapprovedMatchedFields.push(target.internalName);
    entries.push({
      sourceField,
      status: 'matched',
      mappedTo: target.internalName,
      reason:
        target.internalName === sourceField
          ? `Exact match (${target.displayName}, ${target.type})`
          : `Mapped to “${target.displayName}” (${target.internalName}, ${target.type})`,
      usedByComponentIds: users.map((u) => u.id),
      targetApproved,
    });
  }

  return {
    fromSourceId,
    toSourceId: toSource.id,
    affectedComponentIds: affected.map((c) => c.id),
    affectedLabels: affected.map(componentLabel),
    entries,
    matchedCount: entries.filter((e) => e.status === 'matched').length,
    missingCount: entries.filter((e) => e.status === 'missing').length,
    incompatibleCount: entries.filter((e) => e.status === 'incompatible').length,
    unapprovedMatchedFields,
  };
}

/**
 * Applies a RebindPlan onto the project:
 * - Rebinds matching components (top-level and inside Sections) to `plan.toSourceId`.
 * - Remaps matched fields and drops unmapped optional slots while never silently remapping incompatible fields.
 * - Resets binding.mode to 'design-preview' and deletes binding.snapshot (never carries sample rows).
 * - Never modifies `toSource.fieldSettings` (hidden/system approval remains explicit).
 */
export function applySourceRebind(
  project: Project,
  plan: RebindPlan,
  options: { removeFromSource?: boolean } = {},
): Project {
  const mapBySource = new Map<string, string | null>();
  for (const e of plan.entries) {
    mapBySource.set(e.sourceField, e.status === 'matched' ? e.mappedTo : null);
  }
  const mapReq = (name: string): string => {
    const mapped = mapBySource.get(name);
    return mapped ?? name;
  };
  const mapOpt = (name: string | undefined): string | undefined => {
    if (!name) return undefined;
    const mapped = mapBySource.get(name);
    return mapped === null ? undefined : (mapped ?? name);
  };
  const mapList = (names: readonly string[]): string[] => {
    const out: string[] = [];
    const seen = new Set<string>();
    for (const n of names) {
      const m = mapBySource.get(n);
      if (m === null) continue;
      const next = m ?? n;
      if (!seen.has(next)) {
        seen.add(next);
        out.push(next);
      }
    }
    return out;
  };

  const rebindOne = (c: Component): Component => {
    if (!isDataComponent(c) || c.binding.dataSourceId !== plan.fromSourceId) return c;
    // Keep unmapped filter fields so validateData flags missing/incompatible filters instead of silently broadening results.
    const nextFilters = c.binding.filters.map((flt) => {
      const m = mapBySource.get(flt.field);
      return m ? { ...flt, field: m } : flt;
    });
    const nextSorts = c.binding.sorts.flatMap((s) => {
      const m = mapBySource.get(s.field);
      if (m === null) return [];
      return [{ ...s, field: m ?? s.field }];
    });
    const mappedFields = mapList(c.binding.fields);
    const cleanBinding = {
      dataSourceId: plan.toSourceId,
      fields: mappedFields.length > 0 || c.binding.fields.length === 0 ? mappedFields : [...c.binding.fields],
      filters: nextFilters,
      sorts: nextSorts,
      mode: 'design-preview' as const,
    };

    switch (c.type) {
      case 'dataTable':
        return { ...c, binding: cleanBinding };
      case 'dataKpi': {
        const calcField = c.calc.field ? mapOpt(c.calc.field) : undefined;
        return {
          ...c,
          calc: calcField ? { ...c.calc, field: calcField } : { fn: c.calc.fn, ...(c.calc.field ? { field: c.calc.field } : {}) },
          binding: cleanBinding,
        };
      }
      case 'dataCards':
        return {
          ...c,
          titleField: mapOpt(c.titleField),
          subtitleField: mapOpt(c.subtitleField),
          bodyField: mapOpt(c.bodyField),
          statusField: mapOpt(c.statusField),
          metaField: mapOpt(c.metaField),
          binding: cleanBinding,
        };
      case 'dataChart': {
        const valueField = c.chart.valueField ? mapOpt(c.chart.valueField) : undefined;
        return {
          ...c,
          chart: {
            ...c.chart,
            groupBy: mapReq(c.chart.groupBy),
            ...(valueField ? { valueField } : c.chart.agg !== 'count' && c.chart.valueField ? { valueField: c.chart.valueField } : {}),
          },
          binding: cleanBinding,
        };
      }
    }
  };

  const fromSynthetic = isSyntheticPlaceholder(project.page.dataSources.find((d) => d.id === plan.fromSourceId));
  const nextComponents = mapComponents(project.page.components, (c) => {
    const next = rebindOne(c);
    return fromSynthetic && next !== c && isDataComponent(next) ? withoutTemplateMarkers(next) : next;
  });
  const nextDataSources = options.removeFromSource
    ? project.page.dataSources.filter((d) => d.id !== plan.fromSourceId)
    : project.page.dataSources;

  return {
    ...project,
    page: {
      ...project.page,
      components: nextComponents,
      dataSources: nextDataSources,
    },
  };
}

export interface BatchSnapshotItem {
  componentId: string;
  label: string;
  snapshot: Snapshot;
  rows: number;
  fields: string[];
  personFields: string[];
  sensitiveFields: string[];
  partial: boolean;
}

export interface BatchSnapshotPlan {
  sourceId: string;
  items: BatchSnapshotItem[];
  skipped: { componentId: string; label: string; reason: string }[];
  maxRowsPerComponent: number;
  uniqueFields: string[];
  personFields: string[];
  sensitiveFields: string[];
  partial: boolean;
}

/**
 * Prepares per-component Snapshot payloads from a memory-only PreviewSample across all compatible
 * components using `source`. Never approves unincluded/hidden/system fields or carries skipped components.
 */
export function prepareBatchSnapshotPlan(
  components: readonly Component[],
  source: DataSource,
  sample: PreviewSample,
): BatchSnapshotPlan {
  const items: BatchSnapshotItem[] = [];
  const skipped: { componentId: string; label: string; reason: string }[] = [];
  const fieldSet = new Set<string>();
  const personSet = new Set<string>();
  const sensitiveSet = new Set<string>();
  let maxRows = 0;
  let partial = false;

  for (const c of flattenComponents(components)) {
    if (!isDataComponent(c) || c.binding.dataSourceId !== source.id) continue;
    const label = componentLabel(c);
    const probe: DataComponent = { ...c, binding: { ...c.binding, mode: 'design-preview' } };
    const r = resolveData(probe, [source], { target: 'editor', previews: { [source.id]: sample }, connected: [source.id] });
    if (r.state === 'missing-source' || r.state === 'missing-field' || r.state === 'invalid-calculation') {
      skipped.push({ componentId: c.id, label, reason: r.message });
      continue;
    }
    const unapproved = neededFields(c).filter((n) => source.fieldSettings[n]?.include !== true);
    if (unapproved.length > 0) {
      skipped.push({ componentId: c.id, label, reason: `Column “${unapproved[0]}” is not approved for inclusion.` });
      continue;
    }
    const snap = buildSnapshot(c, source, sample);
    const sum = snapshotSummary(snap, source);
    items.push({
      componentId: c.id,
      label,
      snapshot: snap,
      rows: sum.rows,
      fields: sum.fields.map((f) => f.displayName),
      personFields: sum.personFields,
      sensitiveFields: sum.sensitiveFields,
      partial: sum.partial,
    });
    if (sum.rows > maxRows) maxRows = sum.rows;
    if (sum.partial) partial = true;
    for (const f of sum.fields) fieldSet.add(f.displayName);
    for (const p of sum.personFields) personSet.add(p);
    for (const s of sum.sensitiveFields) sensitiveSet.add(s);
  }

  return {
    sourceId: source.id,
    items,
    skipped,
    maxRowsPerComponent: maxRows,
    uniqueFields: [...fieldSet],
    personFields: [...personSet],
    sensitiveFields: [...sensitiveSet],
    partial,
  };
}

/** Commits confirmed batch Snapshots after explicit user consent. */
export function applyBatchSnapshotPlan(components: readonly Component[], plan: BatchSnapshotPlan): Component[] {
  const byId = new Map(plan.items.map((item) => [item.componentId, item.snapshot]));
  return mapComponents(components, (c) => {
    if (!isDataComponent(c)) return c;
    const snap = byId.get(c.id);
    if (!snap) return c;
    return { ...c, binding: { ...c.binding, mode: 'snapshot', snapshot: snap } };
  });
}

/**
 * Applies Experimental Live SharePoint List mode ONLY to compatible components using `source`.
 * Never approves hidden/system/excluded columns and always removes any embedded snapshot rows (ZERO_DATA_AT_REST).
 */
export function applySourceLiveMode(
  components: readonly Component[],
  source: DataSource,
): { nextComponents: Component[]; appliedCount: number; skipped: { componentId: string; label: string; reason: string }[] } {
  const skipped: { componentId: string; label: string; reason: string }[] = [];
  let appliedCount = 0;

  const nextComponents = mapComponents(components, (c) => {
    if (!isDataComponent(c) || c.binding.dataSourceId !== source.id) return c;
    const label = componentLabel(c);
    const unapproved = neededFields(c).filter((n) => {
      const f = source.schema.fields.find((x) => x.internalName === n);
      return !f || f.hidden || f.system || source.fieldSettings[n]?.include !== true;
    });
    if (unapproved.length > 0) {
      skipped.push({ componentId: c.id, label, reason: `Column “${unapproved[0]}” is excluded, hidden, or system.` });
      return c;
    }
    const probe: DataComponent = { ...c, binding: { ...c.binding, mode: 'design-preview' } };
    const r = resolveData(probe, [source], { target: 'export', previews: {}, connected: [] });
    if (r.state === 'missing-source' || r.state === 'missing-field' || r.state === 'invalid-calculation') {
      skipped.push({ componentId: c.id, label, reason: r.message });
      return c;
    }
    appliedCount += 1;
    const binding = { ...c.binding, mode: 'live' as const };
    delete (binding as { snapshot?: unknown }).snapshot;
    return { ...c, binding };
  });

  return { nextComponents, appliedCount, skipped };
}
