import { lazy, Suspense, useCallback, useEffect, useMemo, useReducer, useState } from 'react';
import { isDataComponent, type DataComponent } from '../core/data/binding';
import { resolveData, type DataContext, type PreviewSample } from '../core/data/viewModel';
import { applyRefresh, planRefresh, type RefreshPlan } from '../core/excel/refresh';
import type { WorkbookData } from '../core/excel/types';
import { exportContext, renderPage } from '../core/export/render';
import { computeExportReadiness } from '../core/exportReadiness';
import { compileManifest } from '../core/livedata/manifest';
import { buildMockResults, mockFixtureWorkbook, mockInjectionScript, type MockScenario } from '../core/livedata/mock';
import { emptyProject, findComponent, flattenComponents, LEGACY_CELL_NOTICE, parseProject, type Component, type Project, projectAtRest } from '../core/project';
import { BASELINE_TEMPLATE_NAME, buildBaselineProject } from '../core/templates/baseline';
import { buildTemplateProject, TEMPLATE_CATALOG, type TemplateId } from '../core/templates/catalog';
import { validateHtml, validateProject } from '../core/validate';
import { downloadText, safeFileName } from './download';
import { LIST_LIVE_ENABLED, LIVE_ENABLED } from './flags';
import { ExportReadinessPanel } from './ExportReadinessPanel';
import { Inspector } from './Inspector';
import { DashboardWizard } from './DashboardWizard';
import { DataSourcesPanel } from './DataSourcesPanel';
import { SiteLinkList } from './siteLinkList';
import type { SiteLink } from '../core/sharepoint/siteLinks';
import { Outline } from './Outline';
import { CapabilitiesPanel, RefreshPanel } from './Panels';
import { Preview } from './Preview';
import { StartExperience } from './StartExperience';
import { historyReducer, initHistory, isDirty, textEditKey } from './state';
import { TenantExportPanel } from './TenantExportPanel';
import { ThemePanel } from './ThemePanel';
import { AssetsPanel } from './AssetEditors';
import { SectionPresetPicker } from './SectionPresetPicker';
import { isSideTab, SideTabs, type SideTab } from './SideTabs';
import { ExportProfileControl } from './ExportProfileControl';
import { WorkbookPanel, type Pick } from './WorkbookPanel';

const LiveDataPanel = lazy(() => import('./LiveDataPanel').then((m) => ({ default: m.LiveDataPanel })));

/** Encoded image bytes above which the preview and validation wait for a short pause in typing. */
const HEAVY_PROJECT_BYTES = 512 * 1024;
const SETTLE_MS = 300;

function useSettledProject(p: Project): Project {
  const heavy = (p.page.assets ?? []).reduce((n, a) => n + a.base64.length, 0) > HEAVY_PROJECT_BYTES;
  const [settled, setSettled] = useState(p);
  useEffect(() => {
    const t = window.setTimeout(() => setSettled(p), heavy ? SETTLE_MS : 0);
    return () => window.clearTimeout(t);
  }, [p, heavy]);
  return heavy ? settled : p;
}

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
  /** v0.8 (D-054): Dashboard Generation Wizard, open for a source id ("" = first usable source). */
  const [dashboardWizard, setDashboardWizard] = useState<string | null>(null);
  // v0.6 editor layout: left sidebar tabs and Canvas Focus (side panels hidden, preview full width)
  // ?panel=data|theme|images|all opens a tab directly (also used by the end-to-end tests)
  const [tab, setTab] = useState<SideTab>(() => {
    const q = new URLSearchParams(window.location.search).get('panel');
    return isSideTab(q) ? q : 'page';
  });
  const showTab = (t: SideTab) => tab === t || tab === 'all';
  const [focusMode, setFocusMode] = useState(false);

  // Memory-only preview rows for data-bound components. Never saved, never exported; cleared when a project is loaded.
  const [previews, setPreviews] = useState<Record<string, PreviewSample | 'expired'>>({});
  const [connectedIds, setConnectedIds] = useState<string[]>([]);
  // v0.7 (D-049): same-site link suggestions; memory only, never saved or exported.
  const [siteLinks, setSiteLinks] = useState<SiteLink[]>([]);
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
  // Rendering, validation and readiness of a page with large embedded images follow a settled copy of the project, so
  // typing stays responsive; smaller pages update on every keystroke exactly as before.
  const rendered = useSettledProject(project);
  const html = useMemo(() => renderPage(rendered, undefined, undefined, { listLive: LIST_LIVE_ENABLED }), [rendered]);
  const editorHtml = useMemo(() => renderPage(rendered, undefined, dataCtx, { editorSelect: true }), [rendered, dataCtx]);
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
    () => [...validateProject(rendered, { liveEnabled: LIVE_ENABLED, listLiveEnabled: LIST_LIVE_ENABLED }), ...validateHtml(html, { profile: rendered.page.exportProfile })],
    [rendered, html],
  );
  const readiness = useMemo(
    () => computeExportReadiness(rendered, html, issues, { liveEnabled: LIVE_ENABLED, listLiveEnabled: LIST_LIVE_ENABLED, dataCtx }),
    [rendered, html, issues, dataCtx],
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
    dispatch({ type: 'mark-saved' });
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

  function focusElement(id: string, inTab?: SideTab) {
    if (inTab && tab !== 'all') setTab(inTab);
    setFocusMode(false);
    window.setTimeout(() => {
      const el = document.getElementById(id);
      el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      el?.focus();
    }, 0);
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
    // typing in one text field within a second is one undo step (v0.7)
    dispatch({ type: 'update', component: c, coalesceKey: textEditKey(findComponent(project.page.components, c.id), c), at: Date.now() });
  }

  // v0.7: click-to-select in the preview. Only ids of components in the project are accepted.
  const knownIds = useMemo(() => new Set(allComponents.map((c) => c.id)), [allComponents]);
  const selectFromPreview = useCallback((id: string) => {
    setSelectedId(id);
    setTab((t) => (t === 'page' || t === 'all' ? t : 'page'));
  }, []);

  // v0.7: warn before leaving with unsaved edits. Nothing is persisted (ZERO_DATA_AT_REST).
  const dirty = isDirty(history);
  useEffect(() => {
    if (!dirty) return;
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = '';
    };
    window.addEventListener('beforeunload', onBeforeUnload);
    return () => window.removeEventListener('beforeunload', onBeforeUnload);
  }, [dirty]);

  return (
    <>
      <header className="topbar">
        <div className="topbar__brand">
          <h1>SharePoint HTML Studio</h1>
          <span className="topbar__tag">v0.8 preview</span>
        </div>
        <div className="topbar__group topbar__group--project" role="group" aria-label="Project">
          <label className="field inline">
            Project name
            <input value={project.name} onChange={(e) => dispatch({ type: 'rename', name: e.target.value })} />
          </label>
          <label className="field inline">
            Page title
            <input value={project.page.title} onChange={(e) => dispatch({ type: 'page', patch: { title: e.target.value } })} />
          </label>
          <button type="button" onClick={saveProject}>
            Save project
          </button>
          <label className="field inline file-field">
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
        </div>
        <div className="topbar__group" role="group" aria-label="History">
          <button type="button" onClick={() => dispatch({ type: 'undo' })} disabled={history.past.length === 0}>
            Undo
          </button>
          <button type="button" onClick={() => dispatch({ type: 'redo' })} disabled={history.future.length === 0}>
            Redo
          </button>
        </div>
        <div className="topbar__group" role="group" aria-label="Templates">
          <button type="button" onClick={() => setShowStart((v) => !v)} aria-expanded={showStart}>
            {showStart ? 'Hide start' : 'Start / Templates'}
          </button>
          <button type="button" onClick={loadBaseline}>
            Load “{BASELINE_TEMPLATE_NAME}” template
          </button>
        </div>
        <div className="topbar__group" role="group" aria-label="View">
          <button type="button" className="toggle" aria-pressed={focusMode} onClick={() => setFocusMode((v) => !v)} data-testid="canvas-focus">
            Canvas focus
          </button>
        </div>
        <div className="topbar__export">
          <button type="button" className="primary" onClick={exportHtml} disabled={hasErrors} aria-describedby="export-hint">
            Export HTML
          </button>
          <span id="export-hint" className="muted">
            {hasErrors ? 'Fix validation errors to export.' : interactive ? 'Single self-contained file with Studio’s inline LiveData runtime (experimental).' : 'Single self-contained file, no scripts.'}
          </span>
        </div>
      </header>
      <div role="status" aria-live="polite" className={message ? `banner ${message.kind}` : 'sr-only'}>
        {message?.text}
      </div>
      <main>
        <SiteLinkList links={siteLinks} />
        <div className="start-wrap">
          <StartExperience
            open={showStart}
            onToggle={() => setShowStart(false)}
            onBlankProject={startBlankProject}
            onSelectTemplate={loadTemplate}
            onConnectList={() => focusElement('ds-url', 'data')}
            onImportWorkbook={() => focusElement('wb-import', 'data')}
            onCreateDashboard={() => setDashboardWizard('')}
            liveEnabled={LIVE_ENABLED}
            listLiveEnabled={LIST_LIVE_ENABLED}
          />
          {dashboardWizard !== null && (
            <DashboardWizard
              dataSources={project.page.dataSources}
              dataCtx={dataCtx}
              theme={project.page.theme}
              accent={project.page.accent}
              hasH1={allComponents.some((c) => (c.type === 'heading' || c.type === 'hero') && c.level === 1)}
              {...(dashboardWizard ? { initialSourceId: dashboardWizard } : {})}
              onClose={() => setDashboardWizard(null)}
              onInsert={(cs) => {
                // one undo step, after the selected section (or at the end of the page)
                dispatch({ type: 'insert-many', components: cs, ...(selectedSectionId ? { afterId: selectedSectionId } : {}) });
                if (cs[0]) setSelectedId(cs[0].id);
                setDashboardWizard(null);
                setMessage({ kind: 'ok', text: `Inserted a dashboard with ${cs.length} top-level component${cs.length === 1 ? '' : 's'}. Data components are in design preview: choose Snapshot or Live for each before exporting.` });
              }}
            />
          )}
        </div>
        <div className={`layout${focusMode ? ' layout--focus' : ''}`}>
        <div className="col sidebar" hidden={focusMode} onBlur={() => dispatch({ type: 'end-typing' })}>
          <SideTabs tab={tab} onTab={setTab} imageCount={(project.page.assets ?? []).length} sourceCount={project.page.dataSources.length} />
          <div role="tabpanel" id="tabpanel-page" aria-labelledby="tab-page" hidden={!showTab('page')} className="tabpanel">
          <SectionPresetPicker
            hasH1={allComponents.some((c) => (c.type === 'heading' || c.type === 'hero') && c.level === 1)}
            onInsert={(cs) => {
              for (const c of cs) dispatch({ type: 'insert', component: c });
              if (cs[0]) setSelectedId(cs[0].id);
            }}
          />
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
          </div>
          <div role="tabpanel" id="tabpanel-theme" aria-labelledby="tab-theme" hidden={!showTab('theme')} className="tabpanel">
            <ThemePanel page={project.page} dispatch={dispatch} />
          </div>
          <div role="tabpanel" id="tabpanel-images" aria-labelledby="tab-images" hidden={!showTab('images')} className="tabpanel">
            <AssetsPanel project={rendered} dispatch={dispatch} currentAssets={project.page.assets ?? []} />
          </div>
          <div role="tabpanel" id="tabpanel-data" aria-labelledby="tab-data" hidden={!showTab('data')} className="tabpanel">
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
            onOpenDashboardWizard={(id) => setDashboardWizard(id)}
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
            onSiteLinks={setSiteLinks}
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
        </div>
        <div className="col wide">
          {dataNeeds.length > 0 && (
            <section aria-label="Components waiting for data" className="banner" data-testid="data-needs">
              {(() => {
                // v0.8 (D-052): one summary line and one action for every source that needs a connection
                const waiting = dataNeeds.filter(([, n]) => n.state !== 'needs-sample').length;
                return waiting > 0 ? (
                  <p data-testid="reconnect-summary">
                    <strong>
                      {waiting} data source{waiting === 1 ? ' needs' : 's need'} reconnecting to show previews.
                    </strong>{' '}
                    <button type="button" onClick={() => focusElement('ds-url', 'data')}>
                      Reconnect data sources
                    </button>
                  </p>
                ) : null;
              })()}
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
          <Preview html={editorHtml} interactive={interactive} mockScript={mockScript} focus={focusMode} selectedId={selectedId} onSelect={selectFromPreview} knownIds={knownIds} />
        </div>
        <div className="col" hidden={focusMode}>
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
              if (tab !== 'all') setTab('data');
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
