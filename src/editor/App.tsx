import { lazy, Suspense, useCallback, useMemo, useReducer, useState } from 'react';
import { isDataComponent, type DataComponent } from '../core/data/binding';
import { resolveData, type DataContext, type PreviewSample } from '../core/data/viewModel';
import { applyRefresh, planRefresh, type RefreshPlan } from '../core/excel/refresh';
import type { WorkbookData } from '../core/excel/types';
import { exportContext, renderPage } from '../core/export/render';
import { computeExportReadiness } from '../core/exportReadiness';
import { compileManifest } from '../core/livedata/manifest';
import { buildMockResults, mockFixtureWorkbook, mockInjectionScript, type MockScenario } from '../core/livedata/mock';
import { emptyProject, findComponent, flattenComponents, LEGACY_CELL_NOTICE, parseProject, type Component, projectAtRest } from '../core/project';
import { BASELINE_TEMPLATE_NAME, buildBaselineProject } from '../core/templates/baseline';
import { buildTemplateProject, TEMPLATE_CATALOG, type TemplateId } from '../core/templates/catalog';
import { validateHtml, validateProject } from '../core/validate';
import { downloadText, safeFileName } from './download';
import { LIST_LIVE_ENABLED, LIVE_ENABLED } from './flags';
import { ExportReadinessPanel } from './ExportReadinessPanel';
import { Inspector } from './Inspector';
import { DataSourcesPanel } from './DataSourcesPanel';
import { Outline } from './Outline';
import { CapabilitiesPanel, RefreshPanel } from './Panels';
import { Preview } from './Preview';
import { StartExperience } from './StartExperience';
import { historyReducer, initHistory } from './state';
import { TenantExportPanel } from './TenantExportPanel';
import { ThemePanel } from './ThemePanel';
import { AssetsPanel } from './AssetEditors';
import { ExportProfileControl } from './ExportProfileControl';
import { WorkbookPanel, type Pick } from './WorkbookPanel';

const LiveDataPanel = lazy(() => import('./LiveDataPanel').then((m) => ({ default: m.LiveDataPanel })));

export function App() {
  const [history, dispatch] = useReducer(historyReducer, undefined, () => initHistory(emptyProject()));
  const project = history.present;
  const [selectedId, setSelectedId] = useState<string | null>(project.page.components[0]?.id ?? null);
  const [workbook, setWorkbook] = useState<WorkbookData | null>(null);
  const [pick, setPick] = useState<Pick | null>(null);
  const [plan, setPlan] = useState<{ plan: RefreshPlan; fileName: string } | null>(null);
  const [message, setMessage] = useState<{ kind: 'ok' | 'error'; text: string } | null>(null);

  const [scenario, setScenario] = useState<MockScenario>('ok');
  const [showStart, setShowStart] = useState(true);

  // Memory-only preview rows for data-bound components. Never saved, never exported; cleared when a project is loaded.
  const [previews, setPreviews] = useState<Record<string, PreviewSample | 'expired'>>({});
  const [connectedIds, setConnectedIds] = useState<string[]>([]);
  const [previewRequest, setPreviewRequest] = useState<string | null>(null);
  const [modeRequest, setModeRequest] = useState<{ sourceId?: string; tick: number } | null>(null);
  const onPreview = useCallback((sourceId: string, sample: PreviewSample | null) => {
    setPreviews((p) => {
      const next = { ...p };
      if (sample) next[sourceId] = sample;
      else delete next[sourceId];
      return next;
    });
  }, []);
  const onExpireAll = useCallback(() => setPreviews((p) => Object.fromEntries(Object.keys(p).map((k) => [k, 'expired' as const]))), []);
  const onPreviewRequestDone = useCallback(() => setPreviewRequest(null), []);
  // EXPERIMENTAL List LiveData: in Studio a live component shows a labelled MOCK preview built from the memory-only sample rows
  const dataCtx: DataContext = useMemo(() => {
    const live: NonNullable<DataContext['live']> = {};
    if (LIST_LIVE_ENABLED) {
      for (const ds of project.page.dataSources) {
        const p = previews[ds.id];
        if (ds.live && p && p !== 'expired') live[ds.id] = { records: p.rows, deliveredRows: p.rows.length, loadedAt: p.at, mock: true };
      }
    }
    return { target: 'editor', previews, connected: connectedIds, live };
  }, [previews, connectedIds, project.page.dataSources]);

  // html is what an export would contain (no preview rows): it is what gets validated. The canvas shows ditorHtml.
  const html = useMemo(() => renderPage(project, undefined, undefined, { listLive: LIST_LIVE_ENABLED }), [project]);
  const editorHtml = useMemo(() => renderPage(project, undefined, dataCtx), [project, dataCtx]);
  const allComponents = useMemo(() => flattenComponents(project.page.components), [project.page.components]);
  const dataNeeds = useMemo(() => {
    const out = new Map<string, { name: string; state: 'needs-sample' | 'needs-reconnect' | 'preview-expired'; count: number }>();
    for (const c of allComponents) {
      if (!isDataComponent(c) || c.binding.mode !== 'design-preview') continue;
      const r = resolveData(c, project.page.dataSources, dataCtx);
      if (r.state === 'needs-sample' || r.state === 'needs-reconnect' || r.state === 'preview-expired') {
        const prev = out.get(c.binding.dataSourceId);
        out.set(c.binding.dataSourceId, { name: r.source?.displayName ?? c.binding.dataSourceId, state: r.state, count: (prev?.count ?? 0) + 1 });
      }
    }
    return [...out.entries()];
  }, [allComponents, project.page.dataSources, dataCtx]);
  const issues = useMemo(
    () => [...validateProject(project, { liveEnabled: LIVE_ENABLED, listLiveEnabled: LIST_LIVE_ENABLED }), ...validateHtml(html, { profile: project.page.exportProfile })],
    [project, html],
  );
  const readiness = useMemo(
    () => computeExportReadiness(project, html, issues, { liveEnabled: LIVE_ENABLED, listLiveEnabled: LIST_LIVE_ENABLED, dataCtx }),
    [project, html, issues, dataCtx],
  );
  const interactive = project.page.exportProfile === 'interactive-safe';
  // Mock LiveData preview only: sanitized fixture or the locally imported workbook, never SharePoint.
  const mockScript = useMemo(() => {
    if (!interactive) return null;
    const used = new Set(allComponents.flatMap((c) => (c.type === 'liveKpi' ? [c.sourceId] : [])));
    const manifest = compileManifest(project.page.liveSources, used);
    return mockInjectionScript(buildMockResults(manifest.entries, workbook ?? mockFixtureWorkbook(), scenario));
  }, [interactive, allComponents, project.page.liveSources, workbook, scenario]);
  const hasErrors = issues.some((i) => i.severity === 'error');
  const selected = findComponent(project.page.components, selectedId);
  const selectedSectionId = project.page.components.find((c) => c.type === 'section' && (c.id === selectedId || c.children.some((ch) => ch.id === selectedId)))?.id;
  const hasBindings = allComponents.some((c) => (c.type === 'kpi' || c.type === 'table') && c.binding);

  function exportHtml() {
    if (hasErrors) return;
    downloadText(safeFileName(project.page.title, 'html'), 'text/html;charset=utf-8', renderPage(project, exportContext(), undefined, { listLive: LIST_LIVE_ENABLED }));
    setMessage({ kind: 'ok', text: 'Exported. Upload the file to a Site Pages library using "Upload HTML page".' });
  }

  function saveProject() {
    if (project.page.liveSources.length > 0 && !window.confirm('This project contains SharePoint workbook item URLs (tenant host and workbook identifiers). Do not commit or share the project file. Save it?')) return;
    if (project.page.dataSources.length > 0 && !window.confirm('This project contains SharePoint list schemas (site and list names, column names and choices). They may be tenant-sensitive. No sample rows are saved. Save it?')) return;
    const snapshots = allComponents.filter((c) => isDataComponent(c) && c.binding.snapshot).length;
    if (snapshots > 0 && !window.confirm(`This project contains ${snapshots} embedded snapshot(s) of SharePoint records that you confirmed for export. Do not commit or share the project file. Save it?`)) return;
    downloadText(safeFileName(project.name, 'studio.json'), 'application/json', JSON.stringify(projectAtRest(project), null, 2));
  }

  function loadBaseline() {
    if (!window.confirm(`Replace the current project with the "${BASELINE_TEMPLATE_NAME}" template? Unsaved changes will be lost.`)) return;
    const p = buildBaselineProject();
    dispatch({ type: 'load', project: p });
    setPreviews({});
    setSelectedId(p.page.components[0]?.id ?? null);
    setMessage({ kind: 'ok', text: `Loaded template "${BASELINE_TEMPLATE_NAME}". Edit the same-site link target before a tenant test.` });
  }

  function startBlankProject() {
    const p = emptyProject();
    dispatch({ type: 'load', project: p });
    setPreviews({});
    setWorkbook(null);
    setSelectedId(p.page.components[0]?.id ?? null);
    setMessage({ kind: 'ok', text: 'Started a new blank Static Safe project.' });
  }

  function loadTemplate(id: TemplateId) {
    const p = buildTemplateProject(id);
    const meta = TEMPLATE_CATALOG.find((t) => t.id === id);
    dispatch({ type: 'load', project: p });
    setPreviews({});
    setSelectedId(p.page.components[0]?.id ?? null);
    setMessage({
      kind: 'ok',
      text: `Loaded template "${meta?.name ?? p.name}". Review placeholder links and data sources before exporting.`,
    });
  }

  function focusElement(id: string) {
    const el = document.getElementById(id);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    el?.focus();
  }

  async function openProject(file: File | undefined) {
    if (!file) return;
    try {
      const r = parseProject(JSON.parse(await file.text()));
      if (!r.ok) return setMessage({ kind: 'error', text: `Invalid project file: ${r.error}` });
      dispatch({ type: 'load', project: r.project });
      setPreviews({});
      setSelectedId(r.project.page.components[0]?.id ?? null);
      setMessage(
        r.legacyComponentIds.length > 0
          ? { kind: 'error', text: `Opened ${r.project.name}. ${r.legacyComponentIds.length} Live KPI(s) used a removed cell-address selection. ${LEGACY_CELL_NOTICE}` }
          : { kind: 'ok', text: `Opened ${r.project.name}.${flattenComponents(r.project.page.components).some((c) => isDataComponent(c) && c.binding.snapshot) ? ' This project embeds snapshot(s) of SharePoint records that will be exported with the page: review them in the component settings.' : ''}` },
      );
    } catch {
      setMessage({ kind: 'error', text: 'The file is not valid JSON.' });
    }
  }

  function update(c: Component) {
    dispatch({ type: 'update', component: c });
  }

  return (
    <>
      <header className="topbar">
        <h1>SharePoint HTML Studio</h1>
        <label className="field inline">
          Project name
          <input value={project.name} onChange={(e) => dispatch({ type: 'rename', name: e.target.value })} />
        </label>
        <label className="field inline">
          Page title
          <input value={project.page.title} onChange={(e) => dispatch({ type: 'page', patch: { title: e.target.value } })} />
        </label>
        <label className="field inline">
          Accent
          <input type="color" value={project.page.accent} onChange={(e) => dispatch({ type: 'page', patch: { accent: e.target.value } })} />
        </label>
        <button type="button" onClick={saveProject}>
          Save project
        </button>
        <label className="field inline">
          Open project
          <input
            type="file"
            accept="application/json,.json"
            data-testid="open-project"
            onChange={(e) => {
              void openProject(e.target.files?.[0]);
              e.target.value = '';
            }}
          />
        </label>
        <button type="button" onClick={() => dispatch({ type: 'undo' })} disabled={history.past.length === 0}>
          Undo
        </button>
        <button type="button" onClick={() => dispatch({ type: 'redo' })} disabled={history.future.length === 0}>
          Redo
        </button>
        <button type="button" onClick={() => setShowStart((v) => !v)} aria-expanded={showStart}>
          {showStart ? 'Hide start' : 'Start / Templates'}
        </button>
        <button type="button" onClick={loadBaseline}>
          Load “{BASELINE_TEMPLATE_NAME}” template
        </button>
        <button type="button" className="primary" onClick={exportHtml} disabled={hasErrors} aria-describedby="export-hint">
          Export HTML
        </button>
        <span id="export-hint" className="muted">
          {hasErrors ? 'Fix validation errors to export.' : interactive ? 'Single self-contained file with Studio’s inline LiveData runtime (experimental).' : 'Single self-contained file, no scripts.'}
        </span>
      </header>
      <div role="status" aria-live="polite" className={message ? `banner ${message.kind}` : 'sr-only'}>
        {message?.text}
      </div>
      <main>
        <div className="start-wrap">
          <StartExperience
            open={showStart}
            onToggle={() => setShowStart(false)}
            onBlankProject={startBlankProject}
            onSelectTemplate={loadTemplate}
            onConnectList={() => focusElement('ds-url')}
            onImportWorkbook={() => focusElement('wb-import')}
            liveEnabled={LIVE_ENABLED}
            listLiveEnabled={LIST_LIVE_ENABLED}
          />
        </div>
        <div className="layout">
        <div className="col">
          <ThemePanel page={project.page} dispatch={dispatch} />
          <Outline components={project.page.components} selectedId={selectedId} onSelect={setSelectedId} dispatch={dispatch} liveEnabled={LIVE_ENABLED} />
          <Inspector
            component={selected}
            workbook={workbook}
            pick={pick}
            liveSources={project.page.liveSources}
            dataSources={project.page.dataSources}
            previews={previews}
            onChange={update}
            listLiveEnabled={LIST_LIVE_ENABLED}
            liveEnabled={LIVE_ENABLED}
            sections={project.page.components.filter((c): c is Extract<Component, { type: 'section' }> => c.type === 'section')}
            parentSection={
              selected && selected.type !== 'section'
                ? (project.page.components.find((c): c is Extract<Component, { type: 'section' }> => c.type === 'section' && c.children.some((ch) => ch.id === selected.id)) ?? null)
                : null
            }
            onSelect={setSelectedId}
            dispatch={dispatch}
            assets={project.page.assets ?? []}
            onDataSourceChange={(ds) => dispatch({ type: 'page', patch: { dataSources: project.page.dataSources.map((d) => (d.id === ds.id ? ds : d)) } })}
          />
          <AssetsPanel project={project} dispatch={dispatch} />
          <DataSourcesPanel
            dataSources={project.page.dataSources}
            dispatch={dispatch}
            previews={previews}
            onPreview={onPreview}
            onExpireAll={onExpireAll}
            onConnectedChange={setConnectedIds}
            dataCtx={dataCtx}
            onAddComponent={(c: DataComponent) => {
              dispatch({ type: 'insert', component: c, ...(selectedSectionId ? { sectionId: selectedSectionId } : {}) });
              setSelectedId(c.id);
            }}
            onAddComponents={(cs) => {
              for (const c of cs) dispatch({ type: 'insert', component: c });
              if (cs[0]) setSelectedId(cs[0].id);
            }}
            components={project.page.components}
            previewRequest={previewRequest}
            onPreviewRequestDone={onPreviewRequestDone}
            listLiveEnabled={LIST_LIVE_ENABLED}
            modeRequest={modeRequest}
            onModeRequestDone={() => setModeRequest(null)}
          />
          <WorkbookPanel
            workbook={workbook}
            hasBindings={hasBindings}
            onLoaded={(wb) => {
              setWorkbook(wb);
              setMessage({ kind: 'ok', text: `Loaded ${wb.fileName} locally.` });
            }}
            onPick={setPick}
            onRefresh={(wb) => setPlan({ plan: planRefresh(project, wb), fileName: wb.fileName })}
          />
        </div>
        <div className="col wide">
          {dataNeeds.length > 0 && (
            <section aria-label="Components waiting for data" className="banner" data-testid="data-needs">
              {dataNeeds.map(([id, n]) => (
                <p key={id}>
                  <strong>{n.name}</strong>: {n.count} component{n.count === 1 ? '' : 's'}.{' '}
                  {n.state === 'needs-sample' ? 'Load sample data to preview this component.' : n.state === 'preview-expired' ? 'Preview data is no longer available. Reconnect the data source to preview.' : 'Reconnect data source to preview.'}
                  {n.state === 'needs-sample' && (
                    <>
                      {' '}
                      <button type="button" onClick={() => setPreviewRequest(id)}>
                        Read preview
                      </button>
                    </>
                  )}
                </p>
              ))}
            </section>
          )}
          <Preview html={editorHtml} interactive={interactive} mockScript={mockScript} />
        </div>
        <div className="col">
          {plan && (
            <RefreshPanel
              plan={plan.plan}
              fileName={plan.fileName}
              onCancel={() => setPlan(null)}
              onAccept={() => {
                dispatch({ type: 'load', project: applyRefresh(project, plan.plan) });
                setMessage({ kind: 'ok', text: `Refreshed ${plan.plan.changed} bound value(s). Re-export to publish.` });
                setPlan(null);
              }}
            />
          )}
          {LIVE_ENABLED && (
            <Suspense fallback={<p className="panel muted">Loading Live Excel panel…</p>}>
              <LiveDataPanel project={project} dispatch={dispatch} scenario={scenario} onScenario={setScenario} />
            </Suspense>
          )}
          {LIST_LIVE_ENABLED && !LIVE_ENABLED && <ExportProfileControl profile={project.page.exportProfile} onChange={(exportProfile) => dispatch({ type: 'page', patch: { exportProfile } })} />}
          <ExportReadinessPanel
            readiness={readiness}
            onExport={exportHtml}
            onConfigureDataMode={(sourceId) => {
              setModeRequest({ ...(sourceId ? { sourceId } : {}), tick: Date.now() });
              window.setTimeout(() => {
                const el = document.getElementById('source-modes') ?? document.getElementById('ds-url');
                el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
                el?.focus();
              }, 0);
            }}
          />
          <TenantExportPanel project={project} hasErrors={hasErrors} liveEnabled={LIVE_ENABLED} listLiveEnabled={LIST_LIVE_ENABLED} />
          <CapabilitiesPanel />
        </div>
        </div>
      </main>
    </>
  );
}
