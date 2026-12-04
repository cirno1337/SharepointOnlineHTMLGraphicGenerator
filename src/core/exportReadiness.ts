import { MAX_HTML_BYTES } from './capabilities';
import { isDataComponent } from './data/binding';
import type { DataContext } from './data/viewModel';
import { INTERACTIVE_CSP, STATIC_CSP } from './export/render';
import { unapprovedLiveFields } from './export/renderData';
import { compileListManifestEntry } from './livedata/list/provider';
import { compileManifest } from './livedata/manifest';
import { flattenComponents, type ExportProfile, type Project } from './project';
import { percentOfLimit } from './tenant/report';
import { assetBudget } from './export/renderImage';
import { CSP_OMITTED_REASON, MAX_EMBEDDED_ENCODED_BYTES } from './assets/schema';
import { scanExport, type Issue } from './validate';

export interface ReadinessSourceState {
  id: string;
  name: string;
  kind: 'sharepoint-list' | 'excel-live';
  mode: string;
  state: 'ready' | 'attention' | 'experimental';
  detail: string;
}

export interface GroupedIssue {
  key: string;
  severity: Issue['severity'];
  code: string;
  headline: string;
  actionHint?: 'data-mode' | 'data-live' | 'rebind';
  sourceId?: string;
  componentIds: string[];
  componentLabels: string[];
  messages: string[];
}

export interface ExportReadiness {
  status: 'ready' | 'ready-with-warnings' | 'blocked';
  headline: string;
  errorCount: number;
  warningCount: number;
  errors: Issue[];
  warnings: Issue[];
  groupedIssues: GroupedIssue[];
  exportProfile: ExportProfile;
  profileLabel: string;
  dataModesLabel: string;
  experimentalFeatures: string[];
  sourceStates: ReadinessSourceState[];
  htmlBytes: number;
  /** v0.6 size breakdown: what the exported HTML is made of (encoded bytes). */
  sizeBreakdown: {
    textAndMarkupBytes: number;
    embeddedImageBytes: number;
    embeddedImageCount: number;
    imageLimitBytes: number;
    images: { id: string; label: string; imageUses: number; background: boolean; bytesEach: number; totalBytes: number }[];
    unusedImageCount: number;
  };
  limitBytes: number;
  percentOfLimit: number;
  externalLinkCount: number;
  sameSiteLinkCount: number;
  scriptCount: number;
  resourceReferenceCount: number;
  accessibilityStatus: 'pass' | 'warnings' | 'errors';
  accessibilityIssues: Issue[];
  sharePointCompatibility: {
    status: 'unverified-local-pass' | 'blocked';
    summary: string;
    cspSummary: string;
  };
  dataAtRest: {
    rowsEmbeddedInHtml: number;
    rowsEmbeddedLabel: string;
    configurationValuesEmbedded: number;
    configurationValuesDetail: string;
    sourceIdentifiersEmbedded: boolean;
    sourceIdentifiersDetail: string;
    runtimeDataNotEmbedded: string;
  };
}

const A11Y_CODES = new Set([
  'no-h1',
  'multi-h1',
  'heading-skip',
  'empty-heading',
  'link-text',
  'kpi-label',
  'table-caption',
  'data-label',
  'data-duplicate-label',
  'live-label',
]);

const DATA_MODE_ACTION_CODES = new Set([
  'data-preview-not-exportable',
  'data-snapshot-missing',
  'data-live-disabled',
  'list-live-needs-interactive',
  'list-live-not-configured',
  'list-live-unacknowledged',
  'list-live-field-not-approved',
  'table-interactive-needs-live',
]);

function componentDisplayLabel(c: ReturnType<typeof flattenComponents>[number]): string {
  switch (c.type) {
    case 'dataTable':
    case 'dataCards':
    case 'dataChart':
      return `${c.type === 'dataTable' ? 'Table' : c.type === 'dataCards' ? 'Cards' : 'Chart'}: ${c.caption || c.id}`;
    case 'dataKpi':
      return `KPI: ${c.label || c.id}`;
    case 'heading':
      return `Heading: ${c.text || c.id}`;
    case 'kpi':
      return `KPI: ${c.label || c.id}`;
    case 'liveKpi':
      return `Live KPI: ${c.label || c.id}`;
    case 'table':
      return `Table: ${c.caption || c.id}`;
    case 'timeline':
      return `Timeline: ${c.caption || c.id}`;
    case 'link':
      return `Link: ${c.text || c.id}`;
    case 'callout':
      return `Callout (${c.tone})`;
    case 'text':
      return c.text.slice(0, 30) || 'Text';
    case 'section':
      return `Section: ${c.title || c.layout}`;
    case 'stamp':
      return 'Export info';
    case 'hero':
      return `Hero: ${c.title || c.id}`;
    case 'linkCards':
      return `Link cards: ${c.title || c.id}`;
    case 'accordion':
      return `Accordion: ${c.title || c.id}`;
    case 'image':
      return `Image: ${c.alt || c.caption || c.id}`;
  }
}

/**
 * Groups repeated identical validation issues by (severity, code, dataSourceId) while preserving
 * all distinct severities, underlying messages, and affected components.
 */
export function groupExportIssues(issues: readonly Issue[], project: Project): GroupedIssue[] {
  const all = flattenComponents(project.page.components);
  const byComp = new Map(all.map((c) => [c.id, c]));
  const dsById = new Map(project.page.dataSources.map((d) => [d.id, d]));

  interface Bucket {
    severity: Issue['severity'];
    code: string;
    sourceId: string | undefined;
    issues: Issue[];
    componentIds: string[];
    componentLabels: string[];
    messages: string[];
  }

  const buckets = new Map<string, Bucket>();
  for (const issue of issues) {
    const comp = issue.componentId ? byComp.get(issue.componentId) : undefined;
    const sourceId = comp && isDataComponent(comp) ? comp.binding.dataSourceId : undefined;
    const key = issue.componentId ? `${issue.severity}::${issue.code}::${sourceId ?? ''}` : `${issue.severity}::${issue.code}::page::${buckets.size}`;
    let b = buckets.get(key);
    if (!b) {
      b = { severity: issue.severity, code: issue.code, sourceId, issues: [], componentIds: [], componentLabels: [], messages: [] };
      buckets.set(key, b);
    }
    b.issues.push(issue);
    if (issue.componentId && !b.componentIds.includes(issue.componentId)) {
      b.componentIds.push(issue.componentId);
      b.componentLabels.push(comp ? componentDisplayLabel(comp) : issue.componentId);
    }
    b.messages.push(issue.message);
  }

  const out: GroupedIssue[] = [];
  for (const [key, b] of buckets) {
    const count = b.issues.length;
    const sourceName = b.sourceId ? (dsById.get(b.sourceId)?.displayName ?? b.sourceId) : undefined;
    let actionHint: GroupedIssue['actionHint'];
    if (b.code === 'data-source-missing') actionHint = 'rebind';
    else if (DATA_MODE_ACTION_CODES.has(b.code)) actionHint = b.code.startsWith('list-live') ? 'data-live' : 'data-mode';

    let headline = b.issues[0]?.message ?? '';
    if (count > 1) {
      if (b.code === 'data-preview-not-exportable' && sourceName) {
        headline = `${count} components use Preview-only data from “${sourceName}”. Choose Snapshot or Live SharePoint List before exporting.`;
      } else if (b.code === 'data-snapshot-missing' && sourceName) {
        headline = `${count} components using “${sourceName}” need a confirmed Snapshot embedded before exporting.`;
      } else if (b.code === 'data-live-disabled' && sourceName) {
        headline = `${count} components using “${sourceName}” are set to Experimental Live mode, which is disabled in this build.`;
      } else if (b.code === 'list-live-needs-interactive' && sourceName) {
        headline = `${count} Live components using “${sourceName}” require the Interactive Safe export profile.`;
      } else if (b.code === 'list-live-at-rest' && sourceName) {
        headline = `${count} Live components using “${sourceName}” read rows on view only (0 rows embedded at rest).`;
      } else if (b.code === 'data-snapshot-embedded' && sourceName) {
        headline = `${count} Snapshot components using “${sourceName}” embed confirmed rows at rest.`;
      } else if (b.code === 'data-source-missing') {
        headline = `${count} components reference a SharePoint data source that is missing from this project.`;
      } else {
        headline = `${count} components share ${b.severity} (${b.code})${sourceName ? ` on “${sourceName}”` : ''}: ${headline}`;
      }
    }

    out.push({
      key,
      severity: b.severity,
      code: b.code,
      headline,
      ...(actionHint ? { actionHint } : {}),
      ...(b.sourceId ? { sourceId: b.sourceId } : {}),
      componentIds: b.componentIds,
      componentLabels: b.componentLabels,
      messages: b.messages,
    });
  }
  return out;
}

export interface ExportReadinessOptions {
  liveEnabled?: boolean;
  listLiveEnabled?: boolean;
  dataCtx?: DataContext;
}

/**
 * Computes one authoritative export-readiness summary from the authored project, rendered HTML,
 * and validation issues. Never persists or exposes row values.
 */
export function computeExportReadiness(
  project: Project,
  html: string,
  issues: readonly Issue[],
  opts: ExportReadinessOptions = {},
): ExportReadiness {
  const errors = issues.filter((i) => i.severity === 'error');
  const warnings = issues.filter((i) => i.severity === 'warning');
  const { page } = project;
  const profile = page.exportProfile;
  const interactive = profile === 'interactive-safe';

  const allComps = flattenComponents(page.components);
  const hasLiveExcel = allComps.some((c) => c.type === 'liveKpi');
  const dataComps = allComps.filter(isDataComponent);
  const hasLiveList = dataComps.some((c) => c.binding.mode === 'live');
  const hasDesignPreview = dataComps.some((c) => c.binding.mode === 'design-preview');

  let rowsEmbeddedInHtml = 0;
  let hasSnapshot = false;
  let configValues = 0;

  for (const c of allComps) {
    if (isDataComponent(c)) {
      if (c.binding.mode === 'snapshot' && c.binding.snapshot) {
        hasSnapshot = true;
        rowsEmbeddedInHtml += c.binding.snapshot.rows.length;
      }
      if (c.binding.mode !== 'design-preview') {
        configValues += c.binding.filters.filter((f) => f.value !== undefined && f.value !== null && f.value !== '').length;
      }
    } else if (c.type === 'kpi' && c.binding) {
      hasSnapshot = true;
      rowsEmbeddedInHtml += 1;
    } else if (c.type === 'table' && c.binding && c.binding.snapshot.kind === 'table') {
      hasSnapshot = true;
      rowsEmbeddedInHtml += c.binding.snapshot.rows.length;
    } else if (c.type === 'liveKpi' && c.selector.type === 'label-adjacent' && c.selector.label.trim()) {
      configValues += 1;
    }
  }

  const modeTags: string[] = [];
  if (hasLiveList) modeTags.push('Live SharePoint List');
  if (hasLiveExcel) modeTags.push('Live Excel');
  if (hasSnapshot) modeTags.push('Snapshot');
  if (hasDesignPreview) modeTags.push('Design preview (export blocked)');
  const dataModesLabel = modeTags.length > 0 ? modeTags.join(', ') : 'Static content only';

  const experimentalFeatures: string[] = [];
  if (hasLiveExcel) {
    experimentalFeatures.push('Live Excel KPI (experimental, undocumented host contract, TENANT_OBSERVED_ONCE)');
  }
  if (hasLiveList) {
    experimentalFeatures.push('Live SharePoint List (experimental, undocumented host contract, TENANT_OBSERVED_ONCE)');
  }
  if (interactive && !hasLiveExcel && !hasLiveList) {
    experimentalFeatures.push('Interactive Safe profile (experimental inline script CSP)');
  }

  const excelLiveIds = new Set(allComps.flatMap((c) => (c.type === 'liveKpi' ? [c.sourceId] : [])));
  const excelManifest = interactive && hasLiveExcel ? compileManifest(page.liveSources, excelLiveIds) : null;
  const listManifestEntries =
    interactive && opts.listLiveEnabled
      ? page.dataSources.filter(
          (ds) =>
            dataComps.some((c) => c.binding.mode === 'live' && c.binding.dataSourceId === ds.id && unapprovedLiveFields(c, ds).length === 0) &&
            compileListManifestEntry(ds) !== null,
        )
      : [];
  const manifestCount = (excelManifest?.entries.length ?? 0) + listManifestEntries.length;

  const sourceStates: ReadinessSourceState[] = [];
  for (const ds of page.dataSources) {
    const used = dataComps.filter((c) => c.binding.dataSourceId === ds.id);
    const liveCount = used.filter((c) => c.binding.mode === 'live').length;
    const snapCount = used.filter((c) => c.binding.mode === 'snapshot').length;
    const prevCount = used.filter((c) => c.binding.mode === 'design-preview').length;
    const connected = opts.dataCtx?.connected.includes(ds.id) ?? false;
    const preview = opts.dataCtx?.previews[ds.id];
    const previewLabel = preview === 'expired' ? 'sample expired' : preview ? `${preview.rows.length} sample row(s) in memory` : 'no sample';
    let state: ReadinessSourceState['state'] = 'ready';
    if (prevCount > 0 || (snapCount > 0 && used.some((c) => c.binding.mode === 'snapshot' && !c.binding.snapshot))) state = 'attention';
    else if (liveCount > 0) state = !ds.live || !ds.live.acknowledgedExperimental ? 'attention' : 'experimental';
    const modeParts = [
      liveCount ? `${liveCount} live` : '',
      snapCount ? `${snapCount} snapshot` : '',
      prevCount ? `${prevCount} design preview` : '',
    ].filter(Boolean);
    sourceStates.push({
      id: ds.id,
      name: ds.displayName,
      kind: 'sharepoint-list',
      mode: modeParts.join(', ') || 'unused',
      state,
      detail: `${connected ? 'connected' : 'not connected'}, ${previewLabel}`,
    });
  }
  for (const ls of page.liveSources) {
    const usedCount = allComps.filter((c) => c.type === 'liveKpi' && c.sourceId === ls.id).length;
    sourceStates.push({
      id: ls.id,
      name: ls.displayName || ls.id,
      kind: 'excel-live',
      mode: `${usedCount} Live KPI(s)`,
      state: 'experimental',
      detail: opts.liveEnabled ? 'experimental Excel LiveData source' : 'experimental Excel LiveData disabled in this build',
    });
  }

  const scan = scanExport(html);
  const htmlBytes = new TextEncoder().encode(html).length;
  const a11yIssues = issues.filter((i) => A11Y_CODES.has(i.code));
  const a11yHasErrors = a11yIssues.some((i) => i.severity === 'error');
  const accessibilityStatus: ExportReadiness['accessibilityStatus'] = a11yHasErrors ? 'errors' : a11yIssues.length > 0 ? 'warnings' : 'pass';

  const status: ExportReadiness['status'] = errors.length > 0 ? 'blocked' : warnings.length > 0 ? 'ready-with-warnings' : 'ready';
  const headline =
    status === 'blocked'
      ? `Not ready to export — ${errors.length} error(s), ${warnings.length} warning(s).`
      : status === 'ready-with-warnings'
        ? `Ready to export with ${warnings.length} warning(s).`
        : 'No issues. Export is ready.';

  return {
    status,
    headline,
    errorCount: errors.length,
    warningCount: warnings.length,
    errors,
    warnings,
    groupedIssues: groupExportIssues(issues, project),
    exportProfile: profile,
    profileLabel: interactive ? 'Interactive Safe (experimental inline runtime)' : 'Static Safe (no scripts)',
    dataModesLabel,
    experimentalFeatures,
    sourceStates,
    htmlBytes,
    sizeBreakdown: (() => {
      const budget = assetBudget(project);
      return {
        textAndMarkupBytes: Math.max(0, htmlBytes - scan.embeddedImageBytes),
        embeddedImageBytes: scan.embeddedImageBytes,
        embeddedImageCount: scan.embeddedImageCount,
        imageLimitBytes: MAX_EMBEDDED_ENCODED_BYTES,
        images: budget.entries.map((e) => ({ id: e.id, label: e.label, imageUses: e.imageUses, background: e.background, bytesEach: e.uriBytes, totalBytes: e.embeddedBytes })),
        unusedImageCount: budget.unused.length,
      };
    })(),
    limitBytes: MAX_HTML_BYTES,
    percentOfLimit: percentOfLimit(htmlBytes),
    externalLinkCount: scan.externalLinkCount,
    sameSiteLinkCount: scan.sameSiteLinkCount,
    scriptCount: scan.scriptCount,
    resourceReferenceCount: scan.resourceReferenceCount,
    accessibilityStatus,
    accessibilityIssues: a11yIssues,
    sharePointCompatibility: {
      status: errors.length > 0 ? 'blocked' : 'unverified-local-pass',
      summary:
        errors.length > 0
          ? 'Blocked by local validation errors. Resolve errors before testing in SharePoint.'
          : 'Local checks pass; real SharePoint tenant upload is not verified locally.',
      cspSummary: scan.embeddedImageCount > 0 ? CSP_OMITTED_REASON : interactive ? INTERACTIVE_CSP : STATIC_CSP,
    },
    dataAtRest: {
      rowsEmbeddedInHtml,
      rowsEmbeddedLabel: `Rows embedded in HTML: ${rowsEmbeddedInHtml}`,
      configurationValuesEmbedded: configValues,
      configurationValuesDetail:
        configValues > 0
          ? `${configValues} filter or selector label value(s) embedded as configuration (not list rows).`
          : 'None',
      sourceIdentifiersEmbedded: manifestCount > 0,
      sourceIdentifiersDetail:
        manifestCount > 0
          ? `${manifestCount} SharePoint item/list identifier(s) in the LiveData manifest (no sharing links or tokens).`
          : 'None (workbook and list names stay in the project file only).',
      runtimeDataNotEmbedded: 'SharePoint LiveData and Browser Bridge preview rows are not embedded in the HTML.',
    },
  };
}
