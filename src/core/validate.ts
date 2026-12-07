import { MAX_HTML_BYTES } from './capabilities';
import { isDataComponent } from './data/binding';
import { resolveData } from './data/viewModel';
import { INTERACTIVE_CSP, STATIC_CSP } from './export/render';
import { LIVEDATA_WARNING, MAX_LIVE_SOURCES, PERMISSION_BLOCKER_NOTICE, SELECTOR_SEMANTICS_NOTICE } from './livedata/constants';
import { validateSelector } from './livedata/selector';
import { RUNTIME_SOURCE } from './livedata/runtime';
import { LIST_LIVE_AT_REST } from './livedata/list/constants';
import { SNAPSHOT_AT_REST } from './data/snapshot';
import { neededFields } from './data/bindingCore';
import { unapprovedLiveFields } from './export/renderData';
import { isValidListManifestEntry, validateListLiveSource } from './livedata/list/provider';
import { LIST_RUNTIME_SOURCE } from './livedata/list/runtime';
import { parseSpItemUrl, validateLiveSourceShape } from './livedata/source';
import { flattenComponents, LEGACY_CELL_NOTICE, type ExportProfile, type Project } from './project';
import { resolveTheme } from './theme/tokens';
import { isIconName } from './icons/catalog';
import { DATA_IMAGE_URI, formatBytes, isExportableAssetMime, MAX_EMBEDDED_ENCODED_BYTES, WARN_ASSET_ENCODED_BYTES, WARN_EMBEDDED_ENCODED_BYTES, WARN_HTML_BYTES } from './assets/schema';
import { assetBudget } from './export/renderImage';

export type Severity = 'error' | 'warning';
export interface Issue {
  severity: Severity;
  code: string;
  message: string;
  componentId?: string;
}

export interface ValidateProjectOptions {
  /** VITE_EXPERIMENTAL_EXCEL_LIVE. When false, any Live Excel component is an error. */
  liveEnabled?: boolean;
  /** VITE_EXPERIMENTAL_LIST_LIVE. When false, any live list binding is an error. */
  listLiveEnabled?: boolean;
}

/** Validate the authored project (accessibility + data integrity). */
export function validateProject(project: Project, opts: ValidateProjectOptions = {}): Issue[] {
  const issues: Issue[] = [];
  const comps = flattenComponents(project.page.components);
  if (project.page.components.length === 0) issues.push({ severity: 'error', code: 'empty-page', message: 'The page has no components.' });
  if (!project.page.title.trim()) issues.push({ severity: 'error', code: 'no-title', message: 'The page needs a title.' });

  const h1s = comps.filter((c) => (c.type === 'heading' || c.type === 'hero') && c.level === 1);
  if (h1s.length === 0) issues.push({ severity: 'warning', code: 'no-h1', message: 'Add one level-1 heading for the page.' });
  if (h1s.length > 1) issues.push({ severity: 'warning', code: 'multi-h1', message: 'Use only one level-1 heading.' });

  const themeAdjusted = resolveTheme(project.page.theme, project.page.accent).adjustments;
  if (themeAdjusted.length > 0) {
    issues.push({
      severity: 'warning',
      code: 'theme-contrast-adjusted',
      message: `The theme contrast guard changed ${themeAdjusted.map((a) => `${a.token} (${a.from} → ${a.to})`).join(', ')} to keep text at 4.5:1 and focus outlines at 3:1. Choose a darker accent to use it as is.`,
    });
  }

  let lastLevel = 0;
  for (const c of comps) {
    if (c.type === 'hero') {
      if (!c.title.trim()) issues.push({ severity: 'error', code: 'hero-title', message: 'Hero needs a title (it is the page heading).', componentId: c.id });
      if (c.cta.some((a) => !a.text.trim())) issues.push({ severity: 'error', code: 'hero-cta-text', message: 'Every hero button needs visible text.', componentId: c.id });
      if (lastLevel && c.level > lastLevel + 1) issues.push({ severity: 'warning', code: 'heading-skip', message: `Heading level jumps from h${lastLevel} to h${c.level}.`, componentId: c.id });
      lastLevel = c.level;
    }
    if (c.type === 'linkCards' && c.items.some((it) => !it.title.trim())) {
      issues.push({ severity: 'error', code: 'link-cards-title', message: 'Every link card needs a title (it is the link text).', componentId: c.id });
    }
    if (c.type === 'accordion' && c.items.some((it) => !it.summary.trim())) {
      issues.push({ severity: 'error', code: 'accordion-summary', message: 'Every accordion item needs a question or summary.', componentId: c.id });
    }
    const icons = [
      ...('icon' in c && typeof c.icon === 'string' ? [c.icon] : []),
      ...(c.type === 'linkCards' ? c.items.flatMap((it) => (it.icon ? [it.icon] : [])) : []),
    ];
    const unknown = icons.filter((n) => !isIconName(n));
    const assetIds = new Set((project.page.assets ?? []).map((a) => a.id));
    if (c.type === 'image') {
      if (!c.assetId || !assetIds.has(c.assetId)) issues.push({ severity: 'error', code: 'image-asset-missing', message: 'Choose or upload an image for this image component.', componentId: c.id });
      if (!c.decorative && !c.alt.trim()) issues.push({ severity: 'error', code: 'image-alt', message: 'Describe the image in its alternative text, or mark it as decorative.', componentId: c.id });
    }
    if (c.type === 'hero' && c.background === 'image' && (!c.assetId || !assetIds.has(c.assetId))) {
      issues.push({ severity: 'error', code: 'hero-image-missing', message: 'The hero background is set to an image, but no image is chosen.', componentId: c.id });
    }
    if (c.type === 'hero' && c.layout === 'split') {
      if (!c.mediaAssetId || !assetIds.has(c.mediaAssetId)) {
        issues.push({ severity: 'warning', code: 'hero-media-missing', message: 'The split hero has no image yet, so it is exported as a stacked hero.', componentId: c.id });
      } else if (!c.mediaDecorative && !(c.mediaAlt ?? '').trim()) {
        issues.push({ severity: 'error', code: 'hero-media-alt', message: 'Describe the hero image in its alternative text, or mark it as decorative.', componentId: c.id });
      }
    }
    if (c.type === 'section' && c.background === 'image' && (!c.backgroundAssetId || !assetIds.has(c.backgroundAssetId))) {
      issues.push({ severity: 'error', code: 'section-image-missing', message: 'The section background is set to an image, but no image is chosen.', componentId: c.id });
    }
    if (unknown.length > 0) issues.push({ severity: 'error', code: 'icon-unknown', message: `Unknown icon "${unknown[0]}". Choose an icon from the Studio icon picker.`, componentId: c.id });
    if (c.type === 'heading') {
      if (!c.text.trim()) issues.push({ severity: 'error', code: 'empty-heading', message: 'Heading is empty.', componentId: c.id });
      if (lastLevel && c.level > lastLevel + 1) {
        issues.push({ severity: 'warning', code: 'heading-skip', message: `Heading level jumps from h${lastLevel} to h${c.level}.`, componentId: c.id });
      }
      lastLevel = c.level;
    }
    if (c.type === 'link' && !c.text.trim()) {
      issues.push({ severity: 'error', code: 'link-text', message: 'Link needs visible text.', componentId: c.id });
    }
    if (c.type === 'kpi') {
      if (!c.label.trim()) issues.push({ severity: 'error', code: 'kpi-label', message: 'KPI needs a label.', componentId: c.id });
      if (c.binding && c.binding.snapshot.kind !== 'scalar') {
        issues.push({ severity: 'error', code: 'kpi-binding', message: 'KPI must bind to a single value.', componentId: c.id });
      }
    }
    if (c.type === 'table') {
      if (!c.caption.trim()) issues.push({ severity: 'warning', code: 'table-caption', message: 'Table should have a caption.', componentId: c.id });
      if (c.binding && c.binding.snapshot.kind !== 'table') {
        issues.push({ severity: 'error', code: 'table-binding', message: 'Table must bind to an Excel table.', componentId: c.id });
      }
    }
    if (c.type === 'timeline' && c.steps.some((s) => !s.title.trim())) {
      issues.push({ severity: 'error', code: 'timeline-step-title', message: 'Every timeline step needs a title.', componentId: c.id });
    }
  }
  issues.push(...validateAssets(project));
  issues.push(...validateData(project, opts));
  issues.push(...validateLive(project, opts));
  return issues;
}

/** Image budget (D-044): encoded bytes, each <img> usage counts, a CSS background once. */
function validateAssets(project: Project): Issue[] {
  const issues: Issue[] = [];
  const assets = project.page.assets ?? [];
  if (new Set(assets.map((a) => a.id)).size !== assets.length) issues.push({ severity: 'error', code: 'asset-duplicate', message: 'The project contains the same image id twice.' });
  for (const a of assets) {
    if (!isExportableAssetMime(a.mime)) {
      issues.push({
        severity: 'error',
        code: 'asset-unsupported-format',
        message: `Image "${a.label || a.id}" uses WebP, which SharePoint Online does not support in HTML pages. Re-upload this image (Studio now converts uploads to JPEG or PNG) or remove it.`,
      });
    }
  }
  const budget = assetBudget(project);
  for (const e of budget.entries) {
    if (e.uriBytes > WARN_ASSET_ENCODED_BYTES) issues.push({ severity: 'warning', code: 'asset-large', message: `Image "${e.label}" is ${formatBytes(e.uriBytes)} encoded (recommended at most ${formatBytes(WARN_ASSET_ENCODED_BYTES)}). Re-upload it smaller to keep the page fast.` });
  }
  if (budget.embeddedBytes > MAX_EMBEDDED_ENCODED_BYTES) {
    issues.push({ severity: 'error', code: 'asset-budget', message: `Embedded images total ${formatBytes(budget.embeddedBytes)} (limit ${formatBytes(MAX_EMBEDDED_ENCODED_BYTES)}). Remove or shrink images; each image component embeds its own copy.` });
  } else if (budget.embeddedBytes > WARN_EMBEDDED_ENCODED_BYTES) {
    issues.push({ severity: 'warning', code: 'asset-budget-warning', message: `Embedded images total ${formatBytes(budget.embeddedBytes)} (recommended at most ${formatBytes(WARN_EMBEDDED_ENCODED_BYTES)}).` });
  }
  if (budget.unused.length > 0) {
    issues.push({ severity: 'warning', code: 'asset-unused', message: `${budget.unused.length} uploaded image(s) are not used on the page. They stay in the project file but are not exported.` });
  }
  return issues;
}

export const DATA_PREVIEW_EXPORT_ERROR = 'This component uses SharePoint List preview data. Choose Snapshot export or configure a supported LiveData source before exporting.';
export const DATA_LIVE_DISABLED_ERROR = 'Live SharePoint List is experimental and disabled: Studio has not yet verified the runtime binding contract. Choose Snapshot export instead.';

/** Data-bound components (M5): preview rows never export; only a confirmed snapshot can. */
function validateData(project: Project, opts: ValidateProjectOptions = {}): Issue[] {
  const issues: Issue[] = [];
  const { page } = project;
  const all = flattenComponents(page.components);
  for (const c of all) {
    if (!isDataComponent(c)) continue;
    const err = (code: string, message: string) => issues.push({ severity: 'error', code, message, componentId: c.id });
    const warn = (code: string, message: string) => issues.push({ severity: 'warning', code, message, componentId: c.id });
    const label = c.type === 'dataKpi' ? c.label : c.caption;
    if (c.type === 'dataKpi' ? !c.label.trim() : !c.caption.trim()) warn('data-label', `${c.type === 'dataKpi' ? 'Data KPI needs a label.' : 'Add a caption so the component has an accessible name.'}`);
    const sameName = all.filter((o) => isDataComponent(o) && o.type === c.type && o.id !== c.id && (o.type === 'dataKpi' ? o.label : o.caption) === label).length;
    if (label.trim() && sameName > 0) warn('data-duplicate-label', 'Another component of this kind has the same title; screen reader users cannot tell them apart. Give each its own title.');
    const configValues = c.binding.filters.filter((f) => f.value !== undefined && f.value !== null && f.value !== '');
    if (configValues.length > 0 && c.binding.mode !== 'design-preview') {
      const names = (n: string) => page.dataSources.find((d) => d.id === c.binding.dataSourceId)?.schema.fields.find((f) => f.internalName === n)?.displayName ?? n;
      warn('data-config-values', `"${label || c.type}" embeds configuration values in the page (filters, not list rows): ${configValues.map((f) => `${names(f.field)} ${f.op} "${Array.isArray(f.value) ? f.value.join(', ') : String(f.value)}"`).join('; ')}.`);
    }
    if (c.type === 'dataTable' && c.interactive && c.binding.mode !== 'live') err('table-interactive-needs-live', 'Interactive tables (search, sorting, pages) need Live SharePoint List mode and the Interactive Safe runtime. Turn off "Interactive table" for snapshot tables.');
    const r = resolveData(c, page.dataSources, { target: 'export', previews: {}, connected: [] });
    if (r.state === 'missing-source') err('data-source-missing', `"${label || c.type}": ${r.message}`);
    else if (r.state === 'missing-field') err('data-field-missing', `"${label || c.type}": ${r.message}`);
    else if (r.state === 'invalid-calculation') err('data-calc-invalid', `"${label || c.type}": ${r.message}`);
    else if (r.state === 'snapshot-stale') err('data-snapshot-stale', `"${label || c.type}": ${r.message}`)
    else if (c.binding.mode === 'design-preview') err('data-preview-not-exportable', DATA_PREVIEW_EXPORT_ERROR);
    else if (c.binding.mode === 'live') {
      const src = page.dataSources.find((d) => d.id === c.binding.dataSourceId);
      if (!opts.listLiveEnabled) err('data-live-disabled', DATA_LIVE_DISABLED_ERROR);
      else if (!src) err('data-source-missing', `"${label || c.type}": the data source is missing.`);
      else {
        for (const i of validateListLiveSource(src)) (i.severity === 'error' ? err : warn)(i.code, i.message);
        if (page.exportProfile !== 'interactive-safe') err('list-live-needs-interactive', 'Live list components need the Interactive Safe export profile.');
        const unapproved = unapprovedLiveFields(c, src);
        if (unapproved.length > 0) err('list-live-field-not-approved', `"${label || c.type}": the column "${unapproved[0]}" is not selected for reading in the data source. Live components may only use selected columns.`);
        const sensitive = neededFields(c).map((n) => src.schema.fields.find((f) => f.internalName === n)).filter((f) => f && (f.system || f.hidden || f.type === 'person' || f.type === 'multi-person' || SENSITIVE_FIELD_NAME.test(f.displayName) || SENSITIVE_FIELD_NAME.test(f.internalName)));
        if (sensitive.length > 0) warn('list-live-sensitive-field', `"${label || c.type}" shows ${sensitive.map((f) => f?.displayName).join(', ')}: system, hidden, person or possibly sensitive columns. Check that every page viewer may see them.`);
        if (c.binding.snapshot) warn('list-live-snapshot-dropped', 'Live components never embed or save rows: the snapshot of this component is not saved and not exported.');
        warn('list-live-at-rest', LIST_LIVE_AT_REST);
      }
    }
    else if (!c.binding.snapshot) err('data-snapshot-missing', 'Snapshot mode needs a confirmed snapshot: open the component settings and embed one.');
    else {
      const n = c.binding.snapshot.rows.length;
      warn('data-snapshot-embedded', `Embeds ${n} SharePoint record${n === 1 ? '' : 's'} (${c.binding.snapshot.fields.length} fields) as a snapshot. ${SNAPSHOT_AT_REST} Anyone who can view the page may receive it.`);
    }
  }
  return issues;
}

function validateLive(project: Project, opts: ValidateProjectOptions): Issue[] {
  const issues: Issue[] = [];
  const { page } = project;
  const live = flattenComponents(page.components).filter((c): c is Extract<typeof c, { type: 'liveKpi' }> => c.type === 'liveKpi');
  const err = (code: string, message: string, componentId?: string) => issues.push({ severity: 'error', code, message, componentId });
  const warn = (code: string, message: string, componentId?: string) => issues.push({ severity: 'warning', code, message, componentId });

  if (page.liveSources.length > MAX_LIVE_SOURCES) err('live-too-many-sources', `At most ${MAX_LIVE_SOURCES} live sources are supported.`);
  if (live.length === 0) {
    if (page.exportProfile === 'interactive-safe') {
      warn('interactive-without-live', 'Interactive Safe is selected but the page has no Live Excel component. Use Static Safe unless you need live data.');
    }
    return issues;
  }
  if (!opts.liveEnabled) {
    err('live-disabled', 'SharePoint Live Excel is experimental and disabled in this build. Remove the Live Excel components or build with VITE_EXPERIMENTAL_EXCEL_LIVE=true.');
  }
  if (page.exportProfile !== 'interactive-safe') err('live-needs-interactive', 'Live Excel components need the Interactive Safe export profile.');
  warn('live-experimental', LIVEDATA_WARNING);
  warn('live-permissions', PERMISSION_BLOCKER_NOTICE);
  warn('live-selector-semantics', SELECTOR_SEMANTICS_NOTICE);

  const reported = new Set<string>();
  for (const c of live) {
    if (!c.label.trim()) err('live-label', 'Live KPI needs a label.', c.id);
    if (!c.worksheet.trim()) err('live-worksheet', 'Live KPI needs a worksheet name.', c.id);
    if (c.selector.type === 'deprecated-cell') {
      err('live-selector-deprecated', LEGACY_CELL_NOTICE, c.id);
    } else {
      for (const p of validateSelector(c.selector)) err(`live-selector-${p.code}`, p.message, c.id);
      if (!c.selector.caseSensitive) {
        warn('live-case-insensitive', 'Case-insensitive matching treats labels that differ only by letter case as the same label, which can make a label ambiguous.', c.id);
      }
    }
    if (!c.fallback) warn('live-no-fallback', 'No snapshot fallback is set. If live data is unavailable the KPI shows an error state instead of a value.', c.id);
    if (c.warnAt !== undefined && c.criticalAt !== undefined && c.criticalAt < c.warnAt) {
      warn('live-thresholds', 'The critical threshold is lower than the warning threshold.', c.id);
    }
    const source = page.liveSources.find((x) => x.id === c.sourceId);
    if (!source) {
      err('live-source-missing', 'Live KPI refers to a source that does not exist.', c.id);
      continue;
    }
    if (reported.has(source.id)) continue;
    reported.add(source.id);
    for (const p of validateLiveSourceShape(source)) {
      issues.push({ severity: p.severity, code: `live-source-${p.code}`, message: `${source.displayName || source.id}: ${p.message}` });
    }
  }
  return issues;
}

// Resource-loading attributes only. <a href> is navigation, handled separately below.
const EXTERNAL_ATTR = /\b(?:src|action|formaction|poster|data|srcset)\s*=\s*["']?\s*(?:https?:)?\/\//i;
const FORBIDDEN_SCRIPT_APIS: [RegExp, string][] = [
  [/\bfetch\s*\(/, 'fetch()'],
  [/\bXMLHttpRequest\b/, 'XMLHttpRequest'],
  [/\bWebSocket\b/, 'WebSocket'],
  [/\bEventSource\b/, 'EventSource'],
  [/\bsendBeacon\b/, 'sendBeacon'],
  [/\blocalStorage\b/, 'localStorage'],
  [/\bsessionStorage\b/, 'sessionStorage'],
  [/\bindexedDB\b/, 'indexedDB'],
  [/document\.cookie/, 'document.cookie'],
  [/\beval\s*\(/, 'eval()'],
  [/\bnew\s+Function\b|\bFunction\s*\(/, 'the Function constructor'],
  [/\bimportScripts\b|\bimport\s*\(/, 'dynamic import'],
  [/\bnew\s+(?:Shared)?Worker\b|serviceWorker/, 'a Worker'],
  [/\.(?:innerHTML|outerHTML)\b|insertAdjacentHTML|document\.write/, 'HTML string injection'],
  [/graph\.microsoft\.com/i, 'Microsoft Graph URL'],
  [/_api\//, 'SharePoint REST URL'],
];
const REST_ONLY = 'SharePoint REST URL';

export interface ValidateHtmlOptions {
  /** When given, the CSP and the allowed scripts are checked against this export profile. */
  profile?: ExportProfile;
}

const SENSITIVE_FIELD_NAME = /e-?mail|phone|mobile|salary|wage|\bssn\b|social|passport|\biban\b|account|password|secret|token|birth|\bdob\b|address|gender|ethnic|medical|health|national|\btax|pesel|\bnip\b|confidential|private/i;

function validateManifestBody(body: string, add: (severity: Severity, code: string, message: string) => void): { excel: number; list: number } {
  let parsed: unknown;
  try {
    parsed = JSON.parse(body);
  } catch {
    add('error', 'manifest-invalid', 'The LiveData manifest is not valid JSON.');
    return { excel: 0, list: 0 };
  }
  if (!Array.isArray(parsed) || parsed.length === 0 || parsed.length > MAX_LIVE_SOURCES) {
    add('error', 'manifest-invalid', 'The LiveData manifest must be a non-empty array of sources.');
    return { excel: 0, list: 0 };
  }
  const counts = { excel: 0, list: 0 };
  const seenList = new Set<string>();
  for (const e of parsed as unknown[]) {
    const o = e as Record<string, unknown> | null;
    const keys = o && typeof o === 'object' ? Object.keys(o).sort().join(',') : '';
    if (keys === 'kind,listId,spItemUrl,webUrl') {
      if (!isValidListManifestEntry(o)) {
        add('error', 'manifest-invalid', 'A List LiveData manifest entry must contain exactly kind "list", spItemUrl "list:<webUrl>/<listId>", webUrl and listId.');
        return counts;
      }
      if (seenList.has(String(o.spItemUrl))) {
        add('error', 'manifest-invalid', 'The LiveData manifest lists the same SharePoint list twice.');
        return counts;
      }
      seenList.add(String(o.spItemUrl));
      counts.list += 1;
      continue;
    }
    if (!o || typeof o !== 'object' || keys !== 'fileName,spItemUrl' || typeof o.spItemUrl !== 'string' || typeof o.fileName !== 'string' || !parseSpItemUrl(o.spItemUrl)) {
      add('error', 'manifest-invalid', 'Each LiveData manifest entry must contain exactly spItemUrl (observed shape) and fileName.');
      return counts;
    }
    counts.excel += 1;
  }
  return counts;
}

/** Validate final exported HTML against documented SharePoint HTML Page constraints. */
export function validateHtml(html: string, opts: ValidateHtmlOptions = {}): Issue[] {
  const issues: Issue[] = [];
  const add = (severity: Severity, code: string, message: string) => issues.push({ severity, code, message });

  const bytes = new TextEncoder().encode(html).length;
  if (bytes > MAX_HTML_BYTES) add('error', 'size', `HTML is ${(bytes / 1048576).toFixed(1)} MB; the limit is 10 MB.`);
  else if (bytes > WARN_HTML_BYTES) add('warning', 'size-warning', `HTML is ${(bytes / 1048576).toFixed(1)} MB, close to the 10 MB limit.`);
  // D-043, D-046: the only data: URIs allowed anywhere in markup or CSS are base64 PNG/JPEG images
  const outside = `${stripTextNodesAndStyle(html)}\n${(html.match(/<style[\s\S]*?<\/style>/gi) ?? []).join('\n')}`;
  for (const m of outside.matchAll(/(?:=\s*["']?|url\(\s*["']?)(data:[^"')\s>]*)/gi)) {
    if (!DATA_IMAGE_URI.test(m[1] ?? '')) {
      add('error', 'data-uri-type', `Only base64 PNG or JPEG data URIs are allowed (found "${(m[1] ?? '').slice(0, 40)}").`);
      break;
    }
  }
  for (const m of html.matchAll(/<img\b[^>]*>/gi)) {
    const src = /\ssrc\s*=\s*"([^"]*)"/i.exec(m[0])?.[1] ?? '';
    if (!DATA_IMAGE_URI.test(src)) {
      add('error', 'image-source', 'Images must be embedded by Studio (base64 PNG or JPEG).');
      break;
    }
  }

  const scripts = [...html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi)];
  let manifestCount = 0;
  let runtimeCount = 0;
  let listRuntimeCount = 0;
  let manifestKinds = { excel: 0, list: 0 };
  let manifestEntries: unknown[] = [];
  let otherCount = 0;
  for (const [, attrs = '', body = ''] of scripts) {
    if (/\bsrc\s*=/i.test(attrs)) add('error', 'external-script', 'External scripts are not supported by SharePoint HTML Pages.');
    const isManifest = /\btype\s*=\s*"application\/json"/i.test(attrs) && /\bclass\s*=\s*"ka-livedata-manifest"/i.test(attrs);
    if (isManifest) {
      // JSON data, not executable. The item URL legitimately contains "/_api/"; everything else stays forbidden.
      manifestCount += 1;
      manifestKinds = validateManifestBody(body, add);
      try {
        const v: unknown = JSON.parse(body);
        manifestEntries = Array.isArray(v) ? v : [];
      } catch {
        manifestEntries = [];
      }
    }
    for (const [re, name] of FORBIDDEN_SCRIPT_APIS) {
      if (isManifest && name === REST_ONLY) continue;
      if (re.test(body)) add('error', 'forbidden-api', `Script uses ${name}, which is blocked in SharePoint HTML Pages.`);
    }
    if (!isManifest) {
      if (body.trim() === RUNTIME_SOURCE) runtimeCount += 1;
      else if (body.trim() === LIST_RUNTIME_SOURCE) listRuntimeCount += 1;
      else otherCount += 1;
    }
  }
  if (opts.profile === 'interactive-safe') {
    if (otherCount > 0) add('error', 'unexpected-script', "Interactive Safe exports may contain only Studio's own inline runtime and the LiveData manifest.");
    if (runtimeCount > 1 || listRuntimeCount > 1 || manifestCount > 1) add('error', 'duplicate-livedata-script', 'The page contains more than one runtime or manifest.');
    if (runtimeCount + listRuntimeCount > 0 && manifestCount === 0) add('error', 'runtime-without-manifest', 'The LiveData runtime has no valid source manifest.');
    if (manifestCount === 1 && runtimeCount + listRuntimeCount === 0) add('error', 'manifest-without-runtime', 'The LiveData manifest has no runtime.');
    // audit L5: each kind of manifest entry needs its own runtime, and no runtime without entries of its kind
    if (manifestKinds.list > 0 && listRuntimeCount === 0) add('error', 'list-manifest-without-runtime', 'The manifest lists a SharePoint list but the page has no List LiveData runtime.');
    if (manifestKinds.excel > 0 && runtimeCount === 0) add('error', 'excel-manifest-without-runtime', 'The manifest lists a workbook but the page has no Excel LiveData runtime.');
    if (listRuntimeCount > 0 && manifestKinds.list === 0 && manifestCount === 1) add('error', 'list-runtime-without-entry', 'The List LiveData runtime has no list entry in the manifest.');
    if (runtimeCount > 0 && manifestKinds.excel === 0 && manifestCount === 1) add('error', 'excel-runtime-without-entry', 'The Excel LiveData runtime has no workbook entry in the manifest.');
    // audit M1: each live list placeholder must point at a list entry and carry exactly the fields its component needs
    for (const m of html.matchAll(/data-sphs-cfg="([^"]*)"/g)) {
      type Cfg = { src?: unknown; comp?: unknown; fields?: unknown };
      let cfg = null as Cfg | null;
      try {
        cfg = JSON.parse((m[1] ?? '').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')) as Cfg;
      } catch {
        cfg = null;
      }
      const entry = cfg && typeof cfg.src === 'number' ? (manifestEntries[cfg.src] as { kind?: unknown } | undefined) : undefined;
      const comp = cfg?.comp as Parameters<typeof neededFields>[0] | undefined;
      const names = Array.isArray(cfg?.fields) ? (cfg?.fields as { internalName?: unknown }[]).map((f) => f?.internalName) : null;
      let ok = !!entry && entry.kind === 'list' && !!comp && typeof comp === 'object' && !!names;
      if (ok) {
        try {
          const need = [...neededFields(comp as Parameters<typeof neededFields>[0])].sort();
          ok = JSON.stringify([...(names as unknown[])].sort()) === JSON.stringify(need);
        } catch {
          ok = false;
        }
      }
      if (!ok) {
        add('error', 'list-live-config-invalid', 'A live list component configuration does not match the manifest or its own fields.');
        break;
      }
    }
  } else if (scripts.length > 0) {
    if (opts.profile === 'static-safe') add('error', 'script-in-static', 'Static Safe exports must not contain any script.');
    else add('warning', 'inline-script', 'Page contains inline script; review manually (Studio itself exports none).');
  }
  if (opts.profile) {
    const hasEmbeddedImages = scanExport(html).embeddedImageCount > 0;
    const metaTag = /<meta\b[^>]*\bhttp-equiv\s*=\s*(?:"Content-Security-Policy"|'Content-Security-Policy'|Content-Security-Policy\b)[^>]*>/i.exec(stripTextNodesAndStyle(html));
    if (hasEmbeddedImages) {
      if (metaTag) {
        add('error', 'csp-profile', 'Pages with embedded images must omit the Content-Security-Policy meta so SharePoint Online can serve extracted Site Assets.');
      }
    } else {
      const expected = opts.profile === 'interactive-safe' ? INTERACTIVE_CSP : STATIC_CSP;
      const content = metaTag ? /\bcontent\s*=\s*"([^"]*)"/i.exec(metaTag[0])?.[1] : undefined;
      if (content !== expected) add('error', 'csp-profile', 'The Content-Security-Policy meta does not match the selected export profile.');
    }
  }

  // attribute names only: escaped author text inside a quoted value (e.g. alt text mentioning "onerror=") is not a handler
  if (/(?:\s|["'/])on[a-z]+\s*=/i.test(stripTextNodesAndStyle(html).replace(/"[^"]*"/g, '""'))) add('error', 'inline-handler', 'Inline event handler attributes are not allowed.');
  if (/javascript:/i.test(stripTextNodesAndStyle(html))) add('error', 'javascript-url', 'javascript: URLs are not allowed.');
  if (EXTERNAL_ATTR.test(stripTextNodesAndStyle(html))) add('error', 'external-resource', 'External resources are not confirmed to load in SharePoint HTML Pages.');
  for (const m of html.matchAll(/<a\b[^>]*>/gi)) {
    const href = /\shref\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(m[0]);
    const value = (href?.[1] ?? href?.[2] ?? '').replace(/&#39;/g, "'");
    if (/^https:\/\//i.test(value)) {
      add('warning', 'external-link', 'External link: the destination domain must be in the site\'s HTML Field Security allow list.');
    } else if (/^\/\//.test(value) || /^[a-z][a-z0-9+.-]*:/i.test(value)) {
      add('error', 'unsafe-link', `Link target "${value.slice(0, 40)}" is not a root-relative path or https URL.`);
    }
  }
  if (/<base\b/i.test(html)) add('error', 'base-tag', '<base> elements are not allowed.');
  if (/<link\b/i.test(html)) add('error', 'link-tag', '<link> elements are not allowed.');
  if (/url\(\s*["']?\s*(?:https?:)?\/\//i.test(html) || /@import/i.test(html)) add('error', 'external-css', 'External CSS resources are not allowed.');
  if (/<iframe\b/i.test(html)) add('warning', 'iframe', 'Nested iframes are undocumented for HTML Pages.');
  if (/<form\b/i.test(html)) add('warning', 'form', 'HTML forms are undocumented for HTML Pages; submissions to external endpoints will be blocked.');
  if (/sourceMappingURL=|\/@vite\/|__vite|data-gjs|gjs-|grapesjs|react-refresh/i.test(html)) {
    add('error', 'editor-runtime', 'Export contains editor/development runtime artifacts.');
  }
  return issues;
}

/** Remove text content between tags so that escaped user text can't trigger attribute heuristics. */
function stripTextNodesAndStyle(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script\b([^>]*)>[\s\S]*?<\/script\s*>/gi, '<script$1></script>')
    .replace(/>[^<]*</g, '><');
}

export interface ExportScan {
  scriptCount: number;
  /** Elements/attributes that would load a resource: src, srcset, poster, data, action, <link>, url(), @import. Allowed embedded images (D-043, D-046) are counted separately. */
  resourceReferenceCount: number;
  /** <img> sources and CSS url() values that are allow-listed base64 PNG/JPEG data URIs. */
  embeddedImageCount: number;
  /** Encoded bytes of those data URIs. */
  embeddedImageBytes: number;
  /** True when the exported HTML includes a Content-Security-Policy <meta> element. */
  cspMetaPresent: boolean;
  linkTagCount: number;
  inlineHandlerCount: number;
  sameSiteLinkCount: number;
  externalLinkCount: number;
}

/** Count constructs that must be zero (or known) in a static export. Independent of the severity logic above. */
export function scanExport(html: string): ExportScan {
  const body = stripTextNodesAndStyle(html);
  // CSS is scanned separately so that user *text* such as "url(" is never miscounted.
  const css = (html.match(/<style[\s\S]*?<\/style>/gi) ?? []).join('\n');
  const markup = `${body}\n${css}`;
  const anchors = [...html.matchAll(/<a\b[^>]*>/gi)].map((m) => /\shref\s*=\s*"([^"]*)"/i.exec(m[0])?.[1] ?? '');
  let embeddedImageCount = 0;
  let embeddedImageBytes = 0;
  const embedded = (uri: string) => {
    if (!DATA_IMAGE_URI.test(uri)) return false;
    embeddedImageCount += 1;
    embeddedImageBytes += uri.length;
    return true;
  };
  let attrRefs = 0;
  for (const m of body.matchAll(/\s(src|srcset|action|formaction|poster|data)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]*))/gi)) {
    const value = m[2] ?? m[3] ?? m[4] ?? '';
    if (!((m[1] ?? '').toLowerCase() === 'src' && embedded(value))) attrRefs += 1;
  }
  let urlRefs = 0;
  for (const m of markup.matchAll(/url\(\s*(?:"([^"]*)"|'([^']*)'|([^)]*))\s*\)?/gi)) {
    const value = (m[1] ?? m[2] ?? m[3] ?? '').trim();
    if (!embedded(value)) urlRefs += 1;
  }
  return {
    embeddedImageCount,
    embeddedImageBytes,
    cspMetaPresent: /<meta\b[^>]*\bhttp-equiv\s*=\s*(?:"Content-Security-Policy"|'Content-Security-Policy'|Content-Security-Policy\b)[^>]*>/i.test(body),
    scriptCount: (body.match(/<script\b/gi) ?? []).length,
    resourceReferenceCount: attrRefs + urlRefs + (markup.match(/@import/gi) ?? []).length + (body.match(/<link\b/gi) ?? []).length,
    linkTagCount: (body.match(/<link\b/gi) ?? []).length,
    inlineHandlerCount: (body.match(/\son[a-z]+\s*=/gi) ?? []).length,
    sameSiteLinkCount: anchors.filter((h) => h.startsWith('/')).length,
    externalLinkCount: anchors.filter((h) => /^https:\/\//i.test(h)).length,
  };
}
