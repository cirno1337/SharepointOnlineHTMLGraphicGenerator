import { useEffect, useMemo, useRef, useState } from 'react';
import { parseBridgeCode } from '../core/bridge/protocol';
import { BridgeConnector } from '../core/connectors/bridge/connector';
import { RelayTransport, type ReconnectCode, type RelaySessionStatus } from '../core/connectors/bridge/relayClient';
import { CompanionCliRunner, parsePairingCode } from '../core/connectors/cli/companionClient';
import { M365CliConnector } from '../core/connectors/cli/connector';
import { SchemaImportConnector } from '../core/connectors/schemaImport';
import { ConnectorError, ERROR_MESSAGES, type ConnectionIdentity, type ConnectorKind, type SharePointDiscoveryConnector, type SharePointListSummary, type SharePointSiteIdentity, type SitePageRef } from '../core/connectors/types';
import { buildSiteLinks, sitePagesLibraries, type SiteLink } from '../core/sharepoint/siteLinks';
import { DiagnosticsLog, formatDiagnostics, newCorrelationId, type DiagnosticOperation } from '../core/data/diagnostics';
import { createSchemaFile, dataSourceFromSchemaFile, serializeSchemaFile } from '../core/data/schemaFile';
import { allowedDisplayTypes, createDataSource, includedFields, updateFieldSetting } from '../core/data/source';
import { suggest } from '../core/data/suggest';
import { DEFAULT_PREVIEW_ROWS, MAX_PREVIEW_ROWS, regionalOf, type DataSource, type DisplayType, type RegionalProfile } from '../core/data/types';
import { isDataComponent, type DataComponent } from '../core/data/binding';
import { draftFromSuggestion } from '../core/data/drafts';
import { chartRecommendations, listDashboardTemplate, sourceStatus } from '../core/data/dashboard';
import { applyBatchSnapshotPlan, applySourceLiveMode, applySourceRebind, findRebindableSources, planSourceRebind, prepareBatchSnapshotPlan, selectableTargetFields, type BatchSnapshotPlan, type RebindPlan } from '../core/data/rebind';
import { SNAPSHOT_AT_REST, SNAPSHOT_CONSENT } from '../core/data/snapshot';
import { autoLinkable, matchSavedSources, pendingOpLabel, shouldResume, type PendingOp, type SourceMatch } from '../core/data/reconnect';
import { flattenComponents, type Component, type Project } from '../core/project';
import { SourceStatusPanel } from './SourceStatusPanel';
import { liveInterpretation, regionalProfileFromSharePoint } from '../core/livedata/list/regional';
import { RegionalProfileEditor } from './RegionalProfileEditor';
import type { DataContext, PreviewSample } from '../core/data/viewModel';
import { DataComponentWizard } from './DataComponentWizard';
import { normalizeItems, normalizeListSchema } from '../core/sharepoint/native';
import { maskHost, parseSharePointTarget, siteUrlOf, type SharePointTarget } from '../core/sharepoint/url';
import { downloadText } from './download';
import type { Action } from './state';

interface Props {
  dataSources: DataSource[];
  dispatch: (a: Action) => void;
  /** Memory-only sample rows per data source, owned by the app so page components can show them. */
  previews: Record<string, PreviewSample | 'expired'>;
  onPreview: (sourceId: string, sample: PreviewSample | null) => void;
  /** The connection ended or was replaced: previews are no longer available (components keep their configuration). */
  onExpireAll: () => void;
  onConnectedChange: (sourceIds: string[]) => void;
  dataCtx: DataContext;
  onAddComponent: (c: DataComponent) => void;
  /** Adds several components at once (the dashboard template); falls back to nothing when absent. */
  onAddComponents?: (cs: Component[]) => void;
  /** v0.8 (D-054): opens the Dashboard Generation Wizard for a source. */
  onOpenDashboardWizard?: (sourceId: string) => void;
  /** Page components, for the status panel (counts only). */
  components?: readonly Component[];
  /** Set when a page component asks for a preview of this source (opens the confirmation, never reads by itself). */
  previewRequest: string | null;
  onPreviewRequestDone: () => void;
  /** EXPERIMENTAL List LiveData build flag (VITE_EXPERIMENTAL_LIST_LIVE). */
  listLiveEnabled?: boolean;
  /** Focus/source selection request triggered from Export Readiness panel. */
  modeRequest?: { sourceId?: string; tick: number } | null;
  onModeRequestDone?: () => void;
  /** v0.7 (D-049): same-site link suggestions for link fields. Memory only; [] clears them. */
  onSiteLinks?: (links: SiteLink[]) => void;
}

const DISPLAY_LABEL: Record<DisplayType, string> = { default: 'Default', percentage: 'Percentage', duration: 'Duration', category: 'Category', status: 'Status', date: 'Date', 'image-link': 'Image link', 'status-badge': 'Status badge' };
const SAFE_NAME = /^[A-Za-z_][A-Za-z0-9_]{0,59}$/;

/** "2 hours", "1 hour", "30 minutes": the companion's negotiated values (B2), never constants of Studio. */
export function formatDuration(ms: number | null): string {
  if (ms === null || !Number.isFinite(ms) || ms <= 0) return 'unknown';
  if (ms % 3_600_000 === 0) {
    const h = ms / 3_600_000;
    return h === 1 ? '1 hour' : `${h} hours`;
  }
  const m = Math.round(ms / 60_000);
  return m === 1 ? '1 minute' : `${m} minutes`;
}

/**
 * Edge session connection state (M4.1). CONNECTED means the extension demonstrated liveness recently (the companion
 * decides), not merely that it connected once. DISCONNECTED, EXPIRED and ERROR clear the session display.
 */
export type EdgeConnectionState = 'CONNECTING' | 'CONNECTED' | 'PAUSED' | 'RECONNECTING' | 'DISCONNECTED' | 'EXPIRED' | 'ERROR';

export function edgeConnectionState(edge: RelaySessionStatus | null, reconnect: ReconnectCode | null, nowMs: number): EdgeConnectionState {
  if (!edge) return 'DISCONNECTED';
  if (edge.ended) return edge.ended === 'disconnected' ? 'DISCONNECTED' : 'EXPIRED';
  if (edge.extension === 'connected') return 'CONNECTED';
  if (edge.extension === 'paused') return reconnect && reconnect.expiresAt > nowMs ? 'RECONNECTING' : 'PAUSED';
  return 'CONNECTING';
}

function errorText(e: unknown): string {
  return e instanceof ConnectorError ? `${ERROR_MESSAGES[e.code]}${e.message && e.message !== ERROR_MESSAGES[e.code] ? ` ${e.message}` : ''}` : 'The operation failed.';
}

interface Session {
  sourceId: string;
  site: { tenantHost: string; siteServerRelativeUrl: string };
  listId: string;
}

interface SourceModesProps {
  selected: DataSource;
  components: readonly Component[];
  dataSources: DataSource[];
  sample: PreviewSample | undefined;
  listLiveEnabled: boolean;
  onReplaceSource: (ds: DataSource) => void;
  dispatch: (a: Action) => void;
  onMessage: (m: { kind: 'ok' | 'error'; text: string }) => void;
}

function SourceModesSection({ selected, components, dataSources, sample, listLiveEnabled, onReplaceSource, dispatch, onMessage }: SourceModesProps) {
  const [batchSnapshotPlan, setBatchSnapshotPlan] = useState<BatchSnapshotPlan | null>(null);
  const [liveUrlInput, setLiveUrlInput] = useState(selected.live?.webUrl ?? '');
  const [liveGuidInput, setLiveGuidInput] = useState(selected.live?.listId ?? '');
  const [liveAckInput, setLiveAckInput] = useState(selected.live?.acknowledgedExperimental ?? false);

  const usingSelected = flattenComponents(components).filter(
    (c): c is DataComponent => isDataComponent(c) && c.binding.dataSourceId === selected.id,
  );
  const previewCount = usingSelected.filter((c) => c.binding.mode === 'design-preview').length;
  const snapshotCount = usingSelected.filter((c) => c.binding.mode === 'snapshot').length;
  const liveCount = usingSelected.filter((c) => c.binding.mode === 'live').length;
  const embeddedRows = usingSelected.reduce(
    (acc, c) => acc + (c.binding.mode === 'snapshot' && c.binding.snapshot ? c.binding.snapshot.rows.length : 0),
    0,
  );
  const liveUrlValid = /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/(?:sites|teams)\/[A-Za-z0-9_.~%-]+(?:\/[A-Za-z0-9_.~%-]+){0,4}$/i.test(
    liveUrlInput.trim().replace(/\/+$/, ''),
  );
  const liveGuidValid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(liveGuidInput.trim());
  const liveReadyForBatch = Boolean(listLiveEnabled && selected.live?.acknowledgedExperimental);

  return (
    <section id="source-modes" tabIndex={-1} aria-labelledby="modes-h" className="readiness-group" data-testid="source-modes">
      <h3 id="modes-h">Data modes for “{selected.displayName}”</h3>
      <ul className="muted">
        <li>
          <strong>Preview</strong> ({previewCount}): studio-only sample rows. Rows embedded at rest: 0. Cannot be exported directly.
        </li>
        <li>
          <strong>Snapshot</strong> ({snapshotCount}): explicitly confirmed copy of rows embedded in exported HTML (Static Safe compatible).
        </li>
        <li>
          <strong>Live SharePoint List</strong> ({liveCount}, {listLiveEnabled ? 'experimental, enabled' : 'experimental, disabled in this build'}): fetches projected columns at view time inside SharePoint Host (Interactive Safe; rows embedded at rest: 0).
        </li>
      </ul>
      <p className="muted">
        Components using this source: <strong>{usingSelected.length}</strong> · Snapshot rows embedded at rest: <strong>{embeddedRows}</strong>
      </p>
      <div className="row wrap">
        <button
          type="button"
          disabled={usingSelected.length === 0 || !sample}
          onClick={() => sample && setBatchSnapshotPlan(prepareBatchSnapshotPlan(components, selected, sample))}
        >
          Prepare Snapshot for compatible components
        </button>
        <button
          type="button"
          disabled={!listLiveEnabled || usingSelected.length === 0 || !liveReadyForBatch}
          onClick={() => {
            const res = applySourceLiveMode(components, selected);
            if (res.appliedCount === 0) {
              onMessage({ kind: 'error', text: res.skipped[0]?.reason ?? 'No compatible components could be switched to Live mode.' });
              return;
            }
            dispatch({ type: 'replace-page', patch: { components: res.nextComponents, dataSources } });
            onMessage({
              kind: 'ok',
              text: `Switched ${res.appliedCount} compatible component(s) to Live SharePoint List mode (0 rows embedded at rest).${res.skipped.length > 0 ? ` Skipped ${res.skipped.length} incompatible component(s).` : ''} Choose Interactive Safe in Tenant export when ready to test.`,
            });
          }}
        >
          Apply Live mode to all compatible components using this source
        </button>
      </div>
      {!sample && usingSelected.length > 0 && (
        <p className="muted">Load sample rows below to prepare a Snapshot across compatible components.</p>
      )}
      {!listLiveEnabled && <p className="muted">Live SharePoint List mode is disabled in this build (requires experimental build flag).</p>}
      {listLiveEnabled && usingSelected.length > 0 && !selected.live?.acknowledgedExperimental && (
        <div className="inline-rebind" data-testid="source-live-config">
          <p className="muted">Configure Live SharePoint List identifiers and acknowledge experimental status before applying Live mode across components:</p>
          <label className="field inline">
            SharePoint site address (Live)
            <input value={liveUrlInput} placeholder="https://tenant.sharepoint.com/sites/name" spellCheck={false} onChange={(e) => setLiveUrlInput(e.target.value)} />
          </label>
          <label className="field inline">
            List GUID (Live)
            <input value={liveGuidInput} placeholder="11111111-2222-4333-8444-555555555555" spellCheck={false} onChange={(e) => setLiveGuidInput(e.target.value)} />
          </label>
          <label className="field">
            <span>
              <input type="checkbox" checked={liveAckInput} onChange={(e) => setLiveAckInput(e.target.checked)} /> I acknowledge Live SharePoint List is experimental (observed once; zero rows embedded at rest)
            </span>
          </label>
          <button
            type="button"
            disabled={!liveUrlValid || !liveGuidValid || !liveAckInput}
            onClick={() => {
              const reg = regionalOf(selected);
              onReplaceSource({
                ...selected,
                ...(reg ? { regional: reg } : {}),
                live: {
                  kind: 'sharepoint-list-livedata',
                  webUrl: liveUrlInput.trim().replace(/\/+$/, ''),
                  listId: liveGuidInput.trim().toLowerCase(),
                  acknowledgedExperimental: true,
                },
              });
            }}
          >
            Save source Live configuration
          </button>
        </div>
      )}
      {batchSnapshotPlan && batchSnapshotPlan.sourceId === selected.id && (
        <div role="alertdialog" aria-label="Confirm batch snapshot" className="banner" data-testid="batch-snapshot-consent">
          {batchSnapshotPlan.items.length > 0 ? (
            <>
              <p>
                <strong>{SNAPSHOT_CONSENT(batchSnapshotPlan.maxRowsPerComponent)}</strong>
              </p>
              <p className="muted">
                Components to embed ({batchSnapshotPlan.items.length}): {batchSnapshotPlan.items.map((i) => i.label).join(', ')}. Columns:{' '}
                {batchSnapshotPlan.uniqueFields.join(', ') || '(count only)'}.
                {batchSnapshotPlan.personFields.length > 0 ? ` Person columns (display names embedded): ${batchSnapshotPlan.personFields.join(', ')}.` : ''}
                {batchSnapshotPlan.sensitiveFields.length > 0 ? ` Sensitive column names: ${batchSnapshotPlan.sensitiveFields.join(', ')}.` : ''}
              </p>
              {(() => {
                // v0.8 (D-052): a refresh never overwrites silently: rows embedded before and after confirming
                const inPlan = new Set(batchSnapshotPlan.items.map((i) => i.componentId));
                const replaced = usingSelected.reduce((acc, c) => acc + (inPlan.has(c.id) && c.binding.mode === 'snapshot' && c.binding.snapshot ? c.binding.snapshot.rows.length : 0), 0);
                const after = embeddedRows - replaced + batchSnapshotPlan.items.reduce((acc, i) => acc + i.rows, 0);
                return (
                  <p data-testid="snapshot-row-change">
                    Rows embedded in the HTML for this source: <strong>{embeddedRows}</strong> now, <strong>{after}</strong> after confirming.
                  </p>
                );
              })()}
              {batchSnapshotPlan.skipped.length > 0 && (
                <p className="error">Skipped {batchSnapshotPlan.skipped.length} incompatible component(s): {batchSnapshotPlan.skipped.map((s) => `${s.label} (${s.reason})`).join('; ')}.</p>
              )}
              <div className="row wrap">
                <button type="button" onClick={() => setBatchSnapshotPlan(null)}>
                  Cancel
                </button>
                <button
                  type="button"
                  className="primary"
                  onClick={() => {
                    const nextComponents = applyBatchSnapshotPlan(components, batchSnapshotPlan);
                    dispatch({ type: 'replace-page', patch: { components: nextComponents, dataSources } });
                    onMessage({
                      kind: 'ok',
                      text: `Embedded confirmed Snapshot (${SNAPSHOT_AT_REST}) for ${batchSnapshotPlan.items.length} component(s).`,
                    });
                    setBatchSnapshotPlan(null);
                  }}
                >
                  Confirm snapshot for {batchSnapshotPlan.items.length} component{batchSnapshotPlan.items.length === 1 ? '' : 's'}
                </button>
              </div>
            </>
          ) : (
            <>
              <p className="error">No compatible components could be prepared for Snapshot: {batchSnapshotPlan.skipped.map((s) => `${s.label} (${s.reason})`).join('; ')}</p>
              <button type="button" onClick={() => setBatchSnapshotPlan(null)}>
                Close
              </button>
            </>
          )}
        </div>
      )}
    </section>
  );
}

/**
 * Data Sources panel (design time). Schema and the user's field choices are saved with the project; sample rows live
 * only in this component's memory and are discarded when replaced, cleared or when the page closes. Nothing here is
 * ever exported.
 */
export function DataSourcesPanel({ dataSources, dispatch, previews, onPreview, onExpireAll, onConnectedChange, dataCtx, onAddComponent, onAddComponents, onOpenDashboardWizard, components = [], previewRequest, onPreviewRequestDone, listLiveEnabled = false, modeRequest, onModeRequestDone, onSiteLinks }: Props) {
  const [url, setUrl] = useState('');
  const [message, setMessage] = useState<{ kind: 'ok' | 'error'; text: string } | null>(null);
  const [selectedId, setSelectedId] = useState<string | null>(dataSources[0]?.id ?? null);
  const [showSystem, setShowSystem] = useState(false);
  const samples = useMemo(() => Object.fromEntries(Object.entries(previews).filter((e): e is [string, PreviewSample] => typeof e[1] === 'object')), [previews]);
  const [draft, setDraft] = useState<DataComponent | null>(null);
  const [port, setPort] = useState('');
  const [code, setCode] = useState('');
  const [identity, setIdentity] = useState<ConnectionIdentity | null>(null);
  const [lists, setLists] = useState<SharePointListSummary[]>([]);
  const [listId, setListId] = useState('');
  const [rows, setRows] = useState(DEFAULT_PREVIEW_ROWS);
  /** v0.8 (D-052): every saved source linked to a list of the connected site (memory only; several at once). */
  const [linked, setLinked] = useState<Record<string, Session>>({});
  const linkSource = (s: Session) => setLinked((prev) => ({ ...prev, [s.sourceId]: s }));
  /** A read that failed because Edge paused the worker: re-run once after the reconnect (memory only, never rows). */
  const pending = useRef<{ op: PendingOp; at: number } | null>(null);
  const autoCodeFor = useRef(false);
  const prevEdgeState = useRef<EdgeConnectionState>('DISCONNECTED');
  const [confirmBulkPreview, setConfirmBulkPreview] = useState<string[] | null>(null);
  const [busy, setBusy] = useState(false);
  const [diagTick, setDiagTick] = useState(0);
  const connector = useRef<SharePointDiscoveryConnector | null>(null);
  const activeKind = useRef<ConnectorKind>('m365-cli');
  const relay = useRef<RelayTransport | null>(null);
  const [method, setMethod] = useState<'edge' | 'cli'>('edge');
  const [edge, setEdge] = useState<RelaySessionStatus | null>(null);
  const [nowMs, setNowMs] = useState(0);
  const [reconnect, setReconnect] = useState<ReconnectCode | null>(null);
  const messageRef = useRef<HTMLParagraphElement | null>(null);
  const [confirmPreview, setConfirmPreview] = useState<string | null>(null);
  const abort = useRef<AbortController | null>(null);
  const [log] = useState(() => new DiagnosticsLog());
  const [connected, setConnected] = useState(false);
  const [rebindDraft, setRebindDraft] = useState<{ fromSourceId: string; toSourceId: string; overrides: Record<string, string | null>; removeOld: boolean } | null>(null);

  const parsed = useMemo(() => (url.trim() === '' ? null : parseSharePointTarget(url)), [url]);
  const target: SharePointTarget | null = parsed && parsed.ok ? parsed.target : null;
  const selected = dataSources.find((d) => d.id === (previewRequest ?? modeRequest?.sourceId ?? selectedId)) ?? dataSources.find((d) => d.id === selectedId) ?? dataSources[0] ?? null;
  void diagTick; // re-render trigger: the log is mutable
  const diagnosticsText = formatDiagnostics(log.events);

  const projView: Project = useMemo(
    () => ({
      schemaVersion: 1,
      name: '',
      page: { title: '', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources, components: [...components] },
    }),
    [dataSources, components],
  );
  const rebindableRefs = useMemo(() => findRebindableSources(projView), [projView]);
  const rebindTargetsFor = (fromId: string) => dataSources.filter((d) => d.id !== fromId);
  const connectedLiveTargets = useMemo(() => dataSources.filter((d) => d.connection.connector !== 'schema-import' && !d.id.startsWith('ds-demo-')), [dataSources]);
  const placeholderPrompt = useMemo(() => {
    const preferred = (selected && !selected.id.startsWith('ds-demo-') && selected.connection.connector !== 'schema-import' ? selected : connectedLiveTargets[connectedLiveTargets.length - 1]) ?? null;
    if (!preferred) return null;
    const stale = rebindableRefs.filter((r) => r.id !== preferred.id && r.isTemplatePlaceholder);
    return stale.length > 0 ? { preferred, stale } : null;
  }, [connectedLiveTargets, rebindableRefs, selected]);
  const activeRebindPlan: RebindPlan | null = useMemo(() => {
    if (!rebindDraft) return null;
    const to = dataSources.find((d) => d.id === rebindDraft.toSourceId);
    if (!to) return null;
    return planSourceRebind(projView, rebindDraft.fromSourceId, to, rebindDraft.overrides);
  }, [dataSources, projView, rebindDraft]);

  const openRebind = (fromSourceId: string, toSourceId?: string) => {
    const candidates = rebindTargetsFor(fromSourceId);
    const chosen = (toSourceId ? candidates.find((d) => d.id === toSourceId) : undefined) ?? candidates[0];
    if (!chosen) return;
    const fromRef = rebindableRefs.find((r) => r.id === fromSourceId);
    setRebindDraft({
      fromSourceId,
      toSourceId: chosen.id,
      overrides: {},
      removeOld: Boolean(fromRef?.isTemplatePlaceholder && fromRef.kind === 'existing'),
    });
  };

  const applyRebind = (plan: RebindPlan) => {
    const toSource = dataSources.find((d) => d.id === plan.toSourceId);
    if (!toSource) return;
    const next = applySourceRebind(projView, plan, { removeFromSource: rebindDraft?.removeOld ?? false });
    dispatch({ type: 'replace-page', patch: { components: next.page.components, dataSources: next.page.dataSources } });
    if (rebindDraft?.removeOld) onPreview(plan.fromSourceId, null);
    setSelectedId(toSource.id);
    setRebindDraft(null);
    setMessage({ kind: 'ok', text: `Rebound ${plan.affectedComponentIds.length} component(s) to "${toSource.displayName}". Load preview rows or switch export mode before exporting.` });
  };

  /** v0.8 (D-052): saved sources not yet linked in this session, matched against the loaded lists. */
  const matches: SourceMatch[] = useMemo(() => (lists.length === 0 ? [] : matchSavedSources(dataSources.filter((d) => !linked[d.id]), lists)), [dataSources, lists, linked]);
  const bulk = useMemo(() => autoLinkable(matches), [matches]);
  const needsRelink = useMemo(() => matches.filter((m) => m.kind === 'ambiguous' || m.kind === 'missing').map((m) => m.sourceId), [matches]);
  const [choice, setChoice] = useState<Record<string, string>>({});

  const save = (list: DataSource[]) => dispatch({ type: 'page', patch: { dataSources: list } });
  const replace = (next: DataSource) => save(dataSources.map((d) => (d.id === next.id ? next : d)));
  const newId = () => `ds-${Math.random().toString(36).slice(2, 8)}`;

  /** Times an operation and records a sanitized event (operation, connector, duration, outcome, counts only). */
  async function timed<T>(operation: DiagnosticOperation, connectorKind: ConnectorKind, extra: { host?: string; listId?: string }, fn: () => Promise<T>, counts?: (r: T) => { fieldCount?: number; rowCount?: number }): Promise<T> {
    const t0 = performance.now();
    const correlationId = newCorrelationId();
    try {
      const r = await fn();
      log.record({ correlationId, operation, connector: connectorKind, durationMs: performance.now() - t0, outcome: 'ok', ...extra, ...(counts ? counts(r) : {}) });
      return r;
    } catch (e) {
      log.record({ correlationId, operation, connector: connectorKind, durationMs: performance.now() - t0, outcome: e instanceof ConnectorError ? e.code : 'unknown', ...extra });
      throw e;
    } finally {
      setDiagTick((n) => n + 1);
    }
  }

  /**
   * Shows an operation's failure. When Edge paused the extension worker, the operation is remembered (kind and ids
   * only) and runs again by itself once the extension reconnects (D-052), so the author does not click it twice.
   */
  function failed(e: unknown, op?: PendingOp) {
    if (op && activeKind.current === 'browser-bridge' && e instanceof ConnectorError && e.code === 'extension-paused') {
      pending.current = { op, at: Date.now() };
      setMessage({ kind: 'error', text: `${errorText(e)} "${pendingOpLabel(op)}" runs again by itself after the reconnect.` });
      return;
    }
    setMessage({ kind: 'error', text: errorText(e) });
  }

  async function importSchemaFile(file: File | undefined) {
    if (!file) return;
    try {
      const imp = new SchemaImportConnector();
      const text = await file.text();
      const { file: f, warnings } = await timed('import-schema', 'schema-import', {}, () => Promise.resolve(imp.load(text)), (r) => ({ fieldCount: r.file.schema.fields.length }));
      const ds = dataSourceFromSchemaFile(f, newId());
      save([...dataSources, ds]);
      setSelectedId(ds.id);
      setMessage({ kind: 'ok', text: `Imported the schema of "${f.listTitle}" (${f.schema.fields.length} columns). No sample rows are stored.${warnings.length ? ` ${warnings.join(' ')}` : ''}` });
    } catch (e) {
      setMessage({ kind: 'error', text: errorText(e) });
    }
  }

  function makeConnector(): M365CliConnector | null {
    const p = parsePairingCode(code);
    const portNum = Number(port);
    if (!target) {
      setMessage({ kind: 'error', text: 'Paste a SharePoint site or list URL first.' });
      return null;
    }
    if (!p || !Number.isInteger(portNum) || portNum < 1024 || portNum > 65535) {
      setMessage({ kind: 'error', text: 'Enter the companion port and the pairing code it printed.' });
      return null;
    }
    return new M365CliConnector(new CompanionCliRunner({ port: portNum, code: p, host: target.tenantHost, origin: window.location.origin }));
  }

  async function connectCli() {
    const c = makeConnector();
    if (!c || !target) return;
    setBusy(true);
    try {
      const conn = await timed('connect', 'm365-cli', { host: target.tenantHost }, () => c.connect({}));
      // Never switch identity silently: a different signed-in identity than the one already shown needs a confirmation.
      if (identity && identity.displayNameMasked !== conn.identity.displayNameMasked && !window.confirm(`The CLI session is now signed in as ${conn.identity.displayNameMasked ?? 'an unknown identity'}, not ${identity.displayNameMasked ?? 'the previous identity'}. Continue with the new identity?`)) {
        setMessage({ kind: 'error', text: 'The connection was cancelled because the signed-in identity changed.' });
        return;
      }
      connector.current = c;
      activeKind.current = 'm365-cli';
      setCode(''); // the runner keeps the secret in memory; it no longer needs to stay on screen
      setConnected(true);
      setIdentity(conn.identity);
      const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
      const found = await timed('list-lists', 'm365-cli', { host: target.tenantHost }, () => c.listLists(site), (r) => ({ rowCount: r.length }));
      selectLists(found, target);
      setMessage({ kind: 'ok', text: `Connected using CLI for Microsoft 365 as ${conn.identity.displayNameMasked ?? 'an unknown identity'}. Read-only.` });
    } catch (e) {
      setIdentity(null);
      setConnected(false);
      connector.current = null;
      setMessage({ kind: 'error', text: errorText(e) });
    } finally {
      setBusy(false);
    }
  }

  function selectLists(found: SharePointListSummary[], t: SharePointTarget) {
    setLists(found);
    const guess = found.find((l) => l.title.toLowerCase() === (t.listTitleCandidate ?? '').toLowerCase() || (t.listServerRelativeUrl && l.serverRelativeUrl?.toLowerCase() === decodeURIComponent(t.listServerRelativeUrl).toLowerCase()));
    setListId(guess?.id ?? found.find((l) => !l.hidden)?.id ?? '');
  }

  /** Edge session step 1: pair Studio with the companion (the first signed request). The extension pairs itself separately. */
  async function pairEdge() {
    const p = parseBridgeCode(code);
    if (!target) {
      setMessage({ kind: 'error', text: 'Paste a SharePoint site or list URL first.' });
      return;
    }
    if (!p) {
      setMessage({ kind: 'error', text: 'Enter the pairing code the companion printed (it includes the port and the SharePoint host).' });
      return;
    }
    if (p.host !== target.tenantHost.toLowerCase()) {
      setMessage({ kind: 'error', text: 'The pairing code was created for a different SharePoint site than the URL above.' });
      return;
    }
    setBusy(true);
    try {
      const transport = new RelayTransport({ code: p, origin: window.location.origin });
      const status = await timed('connect', 'browser-bridge', { host: target.tenantHost }, () => transport.sessionStatus());
      relay.current = transport;
      connector.current = new BridgeConnector(transport);
      activeKind.current = 'browser-bridge';
      setCode(''); // the transport keeps the secret in memory; it no longer needs to stay on screen
      setNowMs(Date.now());
      setEdge(status);
      setConnected(false);
      setIdentity(null);
      setLists([]);
      setMessage({ kind: 'ok', text: status.extensionConnected ? 'The extension is connected. Load the list names next.' : 'Paired with the companion. Now open the SharePoint tab, click the extension and enter the same pairing code.' });
    } catch (e) {
      setMessage({ kind: 'error', text: errorText(e) });
    } finally {
      setBusy(false);
    }
  }

  /** Edge session step 2 (after the extension connected): read the list names of the site. */
  async function loadEdgeLists() {
    const c = connector.current;
    if (!c || !target || activeKind.current !== 'browser-bridge') return;
    setBusy(true);
    try {
      const conn = await timed('connect', 'browser-bridge', { host: target.tenantHost }, () => c.connect({}));
      setIdentity(conn.identity);
      setConnected(true);
      const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
      const found = await timed('list-lists', 'browser-bridge', { host: target.tenantHost }, () => c.listLists(site), (r) => ({ rowCount: r.length }));
      selectLists(found, target);
      setMessage({ kind: 'ok', text: `Connected through Edge (${found.length} lists found). Read-only.` });
    } catch (e) {
      setConnected(false);
      failed(e, { kind: 'load-lists' });
    } finally {
      setBusy(false);
    }
  }

  /**
   * v0.7 (D-049): page and library links of the connected site for the link fields. Libraries come from the lists
   * already loaded (LISTS); pages from one SITE_PAGES GET per Site Pages library. Kept in memory only.
   */
  async function findSiteLinks() {
    const c = connector.current;
    if (!c || !target || !c.listSitePages || !onSiteLinks) return;
    setBusy(true);
    try {
      const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
      const pages: SitePageRef[] = [];
      for (const lib of sitePagesLibraries(lists)) {
        const found = await timed('list-site-pages', activeKind.current, { host: target.tenantHost, listId: lib.id }, () => (c.listSitePages as NonNullable<typeof c.listSitePages>)(site, lib), (r) => ({ rowCount: r.length }));
        pages.push(...found);
      }
      const links = buildSiteLinks(lists, pages);
      onSiteLinks(links);
      const nPages = links.filter((l) => l.kind === 'page').length;
      setMessage({ kind: 'ok', text: `Found ${nPages} pages and ${links.length - nPages} libraries on this site. Link fields now suggest them (kept in memory only, never saved).` });
    } catch (e) {
      failed(e, { kind: 'site-links' });
    } finally {
      setBusy(false);
    }
  }

  async function disconnectEdge() {
    onSiteLinks?.([]);
    await relay.current?.disconnect();
    relay.current = null;
    connector.current = null;
    setEdge(null);
    setReconnect(null);
    setConnected(false);
    setIdentity(null);
    setLists([]);
    setLinked({});
    pending.current = null;
    onExpireAll();
    setMessage({ kind: 'ok', text: 'Disconnected. The companion ended the session and the extension no longer reads from the tab.' });
  }
  /** Reads the schema only. Items are never read here: use "Read sample rows" after reviewing the fields. */
  async function loadSchema(forListId?: string) {
    return loadSchemaFor(forListId ?? listId);
  }
  async function loadSchemaFor(listId: string) {
    const c = connector.current;
    if (!c || !target || !listId) return;
    const summary = lists.find((l) => l.id === listId);
    setBusy(true);
    try {
      const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
      const native = await timed('get-schema', activeKind.current, { host: target.tenantHost, listId }, () => c.getListSchema({ site, listId }), (r) => ({ fieldCount: r.fields.length }));
      const alias = activeKind.current === 'browser-bridge' ? 'edge session' : 'm365 cli';
      const schema = normalizeListSchema(native, { connectionAlias: alias });
      const ds = createDataSource({ id: newId(), schema, connector: activeKind.current, profileAlias: alias, siteAlias: maskHost(target.tenantHost) + target.siteServerRelativeUrl, listTitle: summary?.title ?? native.list.Title, ...(summary?.serverRelativeUrl ? { listServerRelativeUrl: summary.serverRelativeUrl } : {}), listId });
      // regional settings of the site, through the two fixed read-only Bridge GETs (never blocks the schema)
      const regional = await discoverRegional(c, site);
      const withRegional = regional.profile ? { ...ds, regional: regional.profile } : ds;
      save([...dataSources, withRegional]);
      setSelectedId(ds.id);
      linkSource({ sourceId: ds.id, site, listId });
      const hiddenOrSystem = schema.fields.filter((f) => f.system || f.hidden).length;
      setMessage({ kind: 'ok', text: `Loaded the schema of "${ds.displayName}": ${schema.fields.length} fields discovered, ${schema.fields.length - hiddenOrSystem} visible, ${hiddenOrSystem} hidden/system. Schema only: no rows were read. ${regional.note}` });
    } catch (e) {
      failed(e, { kind: 'load-schema', listId });
    } finally {
      setBusy(false);
    }
  }

  /** Reads the site regional settings when the connector has the approved shapes. Never throws. */
  async function discoverRegional(c: SharePointDiscoveryConnector, site: SharePointSiteIdentity): Promise<{ profile?: RegionalProfile; note: string }> {
    if (!c.getRegionalSettings) return { note: 'Regional settings are read only through the Edge session.' };
    try {
      const r = await timed('get-regional-settings', activeKind.current, { host: site.tenantHost }, () => (c.getRegionalSettings as NonNullable<typeof c.getRegionalSettings>)(site), () => ({}));
      const profile = regionalProfileFromSharePoint(r.settings, r.timeZone, new Date().toISOString(), 'sharepoint-web-regional-settings');
      return profile ? { profile, note: 'Regional settings were read from the site.' } : { note: 'The site regional settings could not be read.' };
    } catch {
      return { note: 'The site regional settings could not be read; LiveData dates and grouped numbers will stay text.' };
    }
  }

  async function rediscoverRegional(d: DataSource) {
    const c = connector.current;
    const session = linked[d.id];
    if (!c || !session) return;
    setBusy(true);
    try {
      const r = await discoverRegional(c, session.site);
      if (r.profile) replace({ ...d, regional: r.profile });
      setMessage({ kind: r.profile ? 'ok' : 'error', text: r.note });
    } finally {
      setBusy(false);
    }
  }

  /**
   * Reads up to `rows` sample rows for each linked source, one after the other, after the author confirmed. Rows stay in
   * memory only. A pause stops the run and remembers the sources not read yet (D-052).
   */
  async function readSamples(ids: string[]) {
    const c = connector.current;
    if (!c) return;
    const todo = ids.filter((id) => linked[id] && dataSources.some((d) => d.id === id));
    if (todo.length === 0) return;
    if (todo.length === 1 && includedFields(dataSources.find((x) => x.id === todo[0]) as DataSource).filter((n) => SAFE_NAME.test(n)).length === 0) {
      setMessage({ kind: 'error', text: 'Include at least one column to read sample rows, or stay with schema only.' });
      return;
    }
    setBusy(true);
    abort.current = new AbortController();
    const done: string[] = [];
    const lines: string[] = [];
    try {
      for (const id of todo) {
        const d = dataSources.find((x) => x.id === id) as DataSource;
        const session = linked[id] as Session;
        const inc = includedFields(d).filter((n) => SAFE_NAME.test(n));
        if (inc.length === 0) {
          lines.push(`"${d.displayName}": include at least one column to read sample rows.`);
          done.push(id);
          continue;
        }
        const prev = await timed('preview', activeKind.current, { host: session.site.tenantHost, listId: session.listId }, () => c.previewItems({ site: session.site, listId: session.listId }, { top: rows, fields: inc, signal: (abort.current as AbortController).signal, fieldTypes: d.schema.fields.filter((f) => inc.includes(f.internalName)) }), (r) => ({ rowCount: r.items.length, fieldCount: inc.length }));
        const n = normalizeItems(prev.items, d.schema, inc, rows);
        onPreview(d.id, { fields: inc, rows: n.records, partial: prev.partial, at: new Date().toISOString() });
        done.push(id);
        lines.push(todo.length === 1 ? `Read ${n.records.length} sample rows into memory only${prev.partial ? ' (more rows exist)' : ''}.` : `"${d.displayName}": ${n.records.length} rows${prev.partial ? ' (more rows exist)' : ''}.`);
      }
      setMessage({ kind: 'ok', text: todo.length === 1 ? (lines[0] ?? '') : `Read sample rows into memory only. ${lines.join(' ')}` });
    } catch (e) {
      const rest = todo.filter((id) => !done.includes(id));
      failed(e, rest.length ? { kind: 'read-samples', sourceIds: rest } : undefined);
    } finally {
      setBusy(false);
    }
  }

  function exportSchema(d: DataSource) {
    const file = createSchemaFile(d, { listId: d.connection.listIdMasked ?? d.schema.id });
    downloadText(`${d.displayName.replace(/[^A-Za-z0-9._-]+/g, '-').slice(0, 60) || 'schema'}.sphs-schema.json`, 'application/json;charset=utf-8', serializeSchemaFile(file));
  }

  const suggestions = selected ? suggest(selected.schema, includedFields(selected, showSystem), samples[selected.id]?.rows) : [];
  const canRead = !!selected && !!linked[selected.id] && connected;
  const edgeActive = edge !== null && edge.ended === null;
  const edgeState = edgeConnectionState(edge, reconnect, nowMs);
  // audit L7: reads through the Edge session are offered only while the extension is demonstrably live
  const canReadNow = canRead && (activeKind.current !== 'browser-bridge' || edgeState === 'CONNECTED');
  const canReadAny = connected && (activeKind.current !== 'browser-bridge' || edgeState === 'CONNECTED');

  /** PAUSED: ask the companion for a one-time reconnect challenge (no new pairing, no companion restart). */
  async function createReconnectCode() {
    const r = relay.current;
    if (!r) return;
    setBusy(true);
    try {
      const rc = await r.reconnectCode();
      setNowMs(Date.now());
      setReconnect(rc);
      setMessage({ kind: 'ok', text: 'Reconnect code ready. Click the extension on the SharePoint tab, paste it and choose Connect current tab.' });
    } catch (e) {
      setMessage({ kind: 'error', text: errorText(e) });
    } finally {
      setBusy(false);
    }
  }

  async function copyReconnectCode() {
    if (!reconnect) return;
    try {
      await navigator.clipboard.writeText(reconnect.code);
      setMessage({ kind: 'ok', text: 'Reconnect code copied. Paste it into the extension on the SharePoint tab.' });
    } catch {
      setMessage({ kind: 'error', text: 'Copying failed. Select the reconnect code and copy it yourself.' });
    }
  }
  const connectedIds = useMemo(() => (connected ? Object.keys(linked) : []), [connected, linked]);
  useEffect(() => {
    onConnectedChange(connectedIds);
  }, [connectedIds, onConnectedChange]);

  /** Runs a remembered operation with this render's state (kept in a ref so the effect below stays stable). */
  const runPending = useRef<(op: PendingOp) => Promise<void>>(async () => undefined);
  runPending.current = async (op: PendingOp) => {
    switch (op.kind) {
      case 'load-lists':
        return loadEdgeLists();
      case 'load-schema':
        return loadSchema(op.listId);
      case 'read-samples':
        return readSamples(op.sourceIds);
      case 'site-links':
        return findSiteLinks();
      case 'regional': {
        const d = dataSources.find((x) => x.id === op.sourceId);
        return d ? rediscoverRegional(d) : undefined;
      }
    }
  };
  const createCode = useRef(createReconnectCode);
  createCode.current = createReconnectCode;

  // D-052: a pause creates the reconnect code by itself (once per pause), and the operation the pause interrupted runs
  // again once, right after the extension is back. Nothing else retries on its own.
  useEffect(() => {
    const prev = prevEdgeState.current;
    prevEdgeState.current = edgeState;
    if (edgeState === 'PAUSED' && !autoCodeFor.current && relay.current) {
      autoCodeFor.current = true;
      void createCode.current();
    }
    if (edgeState === 'CONNECTED') autoCodeFor.current = false;
    const p = pending.current;
    if (p && shouldResume(p, prev, edgeState, Date.now())) {
      pending.current = null;
      setMessage({ kind: 'ok', text: `Reconnected. Resuming "${pendingOpLabel(p.op)}"…` });
      void runPending.current(p.op);
    } else if (p && edgeState === 'CONNECTED' && prev !== 'CONNECTED') pending.current = null;
  }, [edgeState]);

  // The result of the last action is shown at the top of this long panel: bring it into view so a refusal is never missed.
  useEffect(() => {
    if (message) messageRef.current?.scrollIntoView?.({ block: 'nearest' });
  }, [message]);

  // Edge session: poll the companion's (signed) status every 3 s while paired so the countdown, the extension state and
  // the session end are shown. A failure ends the display; nothing retries on its own beyond this fixed poll.
  useEffect(() => {
    if (!edgeActive) return;
    const id = window.setInterval(() => {
      const r = relay.current;
      if (!r) return;
      r.sessionStatus().then(
        (s) => {
          setNowMs(Date.now());
          setEdge(s);
          if (s.extension === 'connected') setReconnect(null);
        },
        (e: unknown) => {
          setEdge(null);
          setReconnect(null);
          setConnected(false);
          setLinked({});
          pending.current = null;
          onExpireAll();
          setMessage({ kind: 'error', text: errorText(e) });
        },
      );
    }, 3000);
    return () => window.clearInterval(id);
  }, [edgeActive, onExpireAll]);

  return (
    <section aria-labelledby="data-h" className="panel" data-testid="data-panel">
      <h2 id="data-h">Data sources</h2>
      <SourceStatusPanel
        statuses={sourceStatus(dataSources, components, dataCtx, { paused: activeKind.current === 'browser-bridge' && (edgeState === 'PAUSED' || edgeState === 'RECONNECTING'), needsRelink })}
        onNextStep={(id, step) => {
          setSelectedId(id);
          if (step === 'read-preview') setConfirmPreview(id);
          if (step === 'confirm-snapshot') window.setTimeout(() => document.getElementById('source-modes')?.focus(), 0);
        }}
      />
      <p className="muted">
        Design time only: Studio reads a SharePoint list&rsquo;s columns with <strong>your</strong> existing access, read-only. Exported pages never contact SharePoint. Only the schema and your field choices are saved with the project; sample rows stay in memory.
      </p>

      {message && (
        <p ref={messageRef} className={message.kind === 'error' ? 'error' : 'banner ok'} role={message.kind === 'error' ? 'alert' : 'status'} data-testid="data-message">
          {message.text}
        </p>
      )}

      {placeholderPrompt && !rebindDraft && (
        <div className="container-bar" role="status" data-testid="rebind-prompt">
          <span>
            {placeholderPrompt.stale.map((r) => `${r.componentIds.length} component(s) use “${r.displayName}”`).join('; ')}.{' '}
            Use <strong>{placeholderPrompt.preferred.displayName}</strong> SharePoint List for the dashboard?
          </span>
          <button type="button" className="primary" onClick={() => openRebind(placeholderPrompt.stale[0]!.id, placeholderPrompt.preferred.id)}>
            Replace / Rebind data source…
          </button>
        </div>
      )}

      {rebindDraft && activeRebindPlan && (() => {
        const fromRef = rebindableRefs.find((r) => r.id === rebindDraft.fromSourceId);
        const targetSource = dataSources.find((d) => d.id === rebindDraft.toSourceId);
        const candidates = rebindTargetsFor(rebindDraft.fromSourceId);
        const targetFields = targetSource ? selectableTargetFields(targetSource) : [];
        const hasOverridesToMap = Object.keys(rebindDraft.overrides).length > 0;
        void hasOverridesToMap;
        return (
          <section aria-label="Replace / Rebind data source" className="inline-rebind" data-testid="rebind-dialog">
            <h3>Replace / Rebind data source</h3>
            <p className="muted">
              Current source: <strong>{fromRef?.displayName ?? rebindDraft.fromSourceId}</strong> · Affected components:{' '}
              <strong>{activeRebindPlan.affectedComponentIds.length}</strong> ({activeRebindPlan.matchedCount} matched,{' '}
              {activeRebindPlan.missingCount} missing, {activeRebindPlan.incompatibleCount} incompatible).
            </p>
            <label className="field">
              New data source
              <select
                aria-label="New target data source"
                value={rebindDraft.toSourceId}
                onChange={(e) => setRebindDraft((prev) => (prev ? { ...prev, toSourceId: e.target.value, overrides: {} } : prev))}
              >
                {candidates.map((d) => (
                  <option key={d.id} value={d.id}>
                    {d.displayName} ({d.connection.listTitle})
                  </option>
                ))}
              </select>
            </label>
            {activeRebindPlan.affectedLabels.length > 0 && (
              <details>
                <summary>Affected components ({activeRebindPlan.affectedLabels.length})</summary>
                <ul>
                  {activeRebindPlan.affectedLabels.map((lbl, idx) => (
                    <li key={`${lbl}-${idx}`}>{lbl}</li>
                  ))}
                </ul>
              </details>
            )}
            <ul className="rebind-map" aria-label="Field mapping">
              {activeRebindPlan.entries.map((entry) => {
                const rawOverride = Object.prototype.hasOwnProperty.call(rebindDraft.overrides, entry.sourceField)
                  ? rebindDraft.overrides[entry.sourceField]
                  : undefined;
                const selectVal = rawOverride !== undefined ? (rawOverride ?? '__unmapped__') : (entry.mappedTo ?? '__unmapped__');
                return (
                  <li key={entry.sourceField}>
                    <div className="row wrap" style={{ justifyContent: 'space-between', alignItems: 'center' }}>
                      <span>
                        <code>{entry.sourceField}</code>{' '}
                        <span className={`rebind-status rebind-status--${entry.status}`}>{entry.status}</span>
                      </span>
                      <span className="muted">{entry.reason}</span>
                    </div>
                    <label className="field inline">
                      Map column <code>{entry.sourceField}</code> to
                      <select
                        aria-label={`Map field ${entry.sourceField}`}
                        value={selectVal}
                        onChange={(e) => {
                          const v = e.target.value;
                          setRebindDraft((prev) =>
                            prev ? { ...prev, overrides: { ...prev.overrides, [entry.sourceField]: v === '__unmapped__' ? null : v } } : prev,
                          );
                        }}
                      >
                        <option value="__unmapped__">(Leave unmapped / clear optional slot)</option>
                        {targetFields.map((tf) => (
                          <option key={tf.internalName} value={tf.internalName}>
                            {tf.displayName} ({tf.internalName}, {tf.type})
                          </option>
                        ))}
                      </select>
                    </label>
                  </li>
                );
              })}
            </ul>
            {activeRebindPlan.incompatibleCount > 0 && (
              <p className="error" role="alert">
                Choose a compatible target column or leave the incompatible field unmapped before rebinding. Incompatible columns are never silently remapped.
              </p>
            )}
            {fromRef?.kind === 'existing' && (
              <label className="field">
                <span>
                  <input
                    type="checkbox"
                    checked={rebindDraft.removeOld}
                    onChange={(e) => setRebindDraft((prev) => (prev ? { ...prev, removeOld: e.target.checked } : prev))}
                  />{' '}
                  Remove replaced source “{fromRef.displayName}” from project
                </span>
              </label>
            )}
            <p className="muted">
              Rebinding resets bound components to Preview mode and discards sample/snapshot rows so stale data is never carried across lists.
            </p>
            <div className="row wrap">
              <button type="button" onClick={() => setRebindDraft(null)}>
                Cancel
              </button>
              <button
                type="button"
                className="primary"
                disabled={activeRebindPlan.affectedComponentIds.length === 0 || activeRebindPlan.incompatibleCount > 0}
                onClick={() => applyRebind(activeRebindPlan)}
              >
                Rebind {activeRebindPlan.affectedComponentIds.length} component{activeRebindPlan.affectedComponentIds.length === 1 ? '' : 's'}
              </button>
            </div>
          </section>
        );
      })()}

      {dataSources.length === 0 ? (
        <p className="muted">No data sources yet.</p>
      ) : (
        <ul>
          {dataSources.map((d) => {
            const usedCount = rebindableRefs.find((r) => r.id === d.id)?.componentIds.length ?? 0;
            return (
              <li key={d.id}>
                <button type="button" aria-pressed={selected?.id === d.id} onClick={() => { setSelectedId(d.id); onModeRequestDone?.(); }}>
                  {d.displayName}
                </button>{' '}
                <span className="muted">
                  {d.connection.connector === 'm365-cli' ? 'CLI for Microsoft 365' : d.connection.connector === 'browser-bridge' ? 'Browser Bridge' : 'Schema file'}, {d.connection.siteAlias}, schema refreshed {d.schema.refreshedAt.slice(0, 10)}, {samples[d.id] ? `${samples[d.id]?.rows.length} sample rows (memory only)` : 'no sample rows'}
                </span>{' '}
                {usedCount > 0 && dataSources.length > 1 && (
                  <>
                    <button type="button" data-testid={`rebind-${d.id}`} onClick={() => openRebind(d.id)}>
                      Replace / Rebind…
                    </button>{' '}
                  </>
                )}
                <button type="button" onClick={() => exportSchema(d)}>
                  Export schema
                </button>{' '}
                <button
                  type="button"
                  onClick={() => {
                    save(dataSources.filter((x) => x.id !== d.id));
                    onPreview(d.id, null);
                  }}
                >
                  Remove
                </button>
              </li>
            );
          })}
          {rebindableRefs
            .filter((r) => r.kind === 'missing')
            .map((r) => (
              <li key={r.id}>
                <span className="error">
                  {r.displayName} ({r.componentIds.length} component{r.componentIds.length === 1 ? '' : 's'})
                </span>{' '}
                {dataSources.length > 0 && (
                  <button type="button" data-testid={`rebind-${r.id}`} onClick={() => openRebind(r.id)}>
                    Replace / Rebind…
                  </button>
                )}
              </li>
            ))}
        </ul>
      )}

      <fieldset>
        <legend>Add a SharePoint list</legend>
        <label className="field">
          Site or list URL
          <input id="ds-url" value={url} onChange={(e) => setUrl(e.target.value)} placeholder="https://tenant.sharepoint.com/sites/Projects/Lists/Issues" autoComplete="off" spellCheck={false} />
        </label>
        {parsed && !parsed.ok && (
          <p className="error" role="alert">
            {parsed.message}
          </p>
        )}
        {target && (
          <p data-testid="parsed-target">
            Site: <code>{siteUrlOf(target)}</code>
            <br />
            Candidate list: <strong>{target.listTitleCandidate ?? '(choose after connecting)'}</strong>
          </p>
        )}

        <h3>Import schema JSON (works offline)</h3>
        <label className="field">
          Schema file (.sphs-schema.json)
          <input type="file" accept="application/json,.json" data-testid="import-schema" onChange={(e) => void importSchemaFile(e.target.files?.[0])} />
        </label>

        <h3>Connection method</h3>
        <label className="field">
          Method
          <select aria-label="Connection method" value={method} onChange={(e) => setMethod(e.target.value === 'cli' ? 'cli' : 'edge')}>
            <option value="edge">Edge session (Browser Bridge extension)</option>
            <option value="cli">CLI for Microsoft 365 (local companion)</option>
          </select>
        </label>

        {method === 'edge' && (
          <>
            <h3>Edge session (Browser Bridge)</h3>
            <p className="muted">
              Uses the SharePoint tab you are already signed in to, read-only, through the development extension. Start the companion yourself: <code>npm run companion -- --host {target?.tenantHost ?? 'tenant.sharepoint.com'} --origin {window.location.origin}</code>, paste its pairing code here, then click the extension on the SharePoint tab and enter the same code there. Studio never reads cookies or tokens.
            </p>
            <label className="field">
              Pairing code
              <input value={code} onChange={(e) => setCode(e.target.value)} autoComplete="off" spellCheck={false} aria-label="Edge pairing code" />
            </label>
            <div className="row wrap">
              <button type="button" onClick={() => void pairEdge()} disabled={busy}>
                Pair with companion
              </button>
              <button type="button" onClick={() => void loadEdgeLists()} disabled={busy || !edge || edge.extension === 'waiting' || connected}>
                Load lists
              </button>
              {onSiteLinks && (
                <button type="button" onClick={() => void findSiteLinks()} disabled={busy || !connected || !connector.current?.listSitePages}>
                  Find page links on this site
                </button>
              )}
              <button type="button" onClick={() => void disconnectEdge()} disabled={!edge}>
                Disconnect
              </button>
            </div>
            {edge && (
              <p data-testid="edge-status" data-state={edgeState} role="status">
                {edgeState === 'CONNECTED' && (
                  <>
                    Connected through Edge: <strong>{maskHost(edge.host)}</strong>. Session ends at {new Date(Math.min(edge.idleExpiresAt ?? Infinity, edge.maxExpiresAt ?? Infinity)).toLocaleTimeString()} unless you disconnect sooner (idle timeout {formatDuration(edge.idleMs)}, {formatDuration(edge.maxMs)} maximum).
                  </>
                )}
                {edgeState === 'CONNECTING' && (
                  <>
                    Waiting for the extension on <strong>{maskHost(edge.host)}</strong>. Pairing window: {Math.max(0, Math.round((edge.pairingExpiresAt - nowMs) / 1000))} s left.
                  </>
                )}
                {edgeState === 'PAUSED' && <>Edge paused the SharePoint connection. Click the extension on the SharePoint tab to reconnect: create a reconnect code below, then paste it into the extension.</>}
                {edgeState === 'RECONNECTING' && reconnect && (
                  <>
                    Edge paused the SharePoint connection. Copy the reconnect code below, click the extension on the SharePoint tab, paste it and choose Connect current tab. The code works once and expires in {Math.max(0, Math.round((reconnect.expiresAt - nowMs) / 1000))} s.
                    {pending.current ? ` "${pendingOpLabel(pending.current.op)}" runs again by itself after the reconnect.` : ''}
                  </>
                )}
              </p>
            )}
            {edge && (edgeState === 'PAUSED' || edgeState === 'RECONNECTING') && (
              <div className="row wrap" data-testid="edge-reconnect">
                <button type="button" onClick={() => void createReconnectCode()} disabled={busy}>
                  {edgeState === 'RECONNECTING' ? 'Create a new reconnect code' : 'Create reconnect code'}
                </button>
                {edgeState === 'RECONNECTING' && reconnect && (
                  <>
                    <label className="field">
                      Reconnect code
                      <input readOnly value={reconnect.code} aria-label="Reconnect code" spellCheck={false} onFocus={(e) => e.currentTarget.select()} />
                    </label>
                    <button type="button" onClick={() => void copyReconnectCode()}>
                      Copy reconnect code
                    </button>
                  </>
                )}
              </div>
            )}
          </>
        )}

        {method === 'cli' && (
          <>        <h3>CLI for Microsoft 365 (local companion)</h3>
        <p className="muted">
          Start the companion yourself: <code>npm run companion -- --host {target?.tenantHost ?? 'tenant.sharepoint.com'}</code>. Sign in to the CLI yourself (<code>m365 login</code>). Studio never signs in for you and never reads the CLI&rsquo;s token cache.
        </p>
        <div className="row wrap">
          <label className="field">
            Companion port
            <input value={port} onChange={(e) => setPort(e.target.value)} inputMode="numeric" />
          </label>
          <label className="field">
            Pairing code
            <input value={code} onChange={(e) => setCode(e.target.value)} autoComplete="off" spellCheck={false} />
          </label>
        </div>
        <button type="button" onClick={() => void connectCli()} disabled={busy}>
          Connect using CLI for Microsoft 365
        </button>
        {identity && (
          <p data-testid="identity">
            Connected using: CLI for Microsoft 365 as <strong>{identity.displayNameMasked}</strong>
          </p>
        )}
          </>
        )}
        {connected && target && matches.length > 0 && (
          <div data-testid="reconnect">
            <h3>Reconnect saved data sources</h3>
            {bulk.length > 0 && (
              <p>
                <button
                  type="button"
                  className="primary"
                  disabled={busy}
                  onClick={() => {
                    const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
                    const ids = bulk.map((m) => m.sourceId);
                    setLinked((prev) => ({ ...prev, ...Object.fromEntries(bulk.map((m) => [m.sourceId, { sourceId: m.sourceId, site, listId: m.listId as string }])) }));
                    setSelectedId(ids[0] ?? null);
                    setConfirmBulkPreview(ids);
                    setMessage({ kind: 'ok', text: `Reconnected ${ids.length} data source${ids.length === 1 ? '' : 's'}: ${bulk.map((m) => `"${m.displayName}"`).join(', ')}. Read previews to fill the page components that use ${ids.length === 1 ? 'it' : 'them'}.` });
                  }}
                >
                  Reconnect saved sources ({bulk.length})
                </button>{' '}
                <span className="muted">Matched by the saved list address{bulk.some((m) => m.kind === 'matched-id') ? ' or list id' : ''}: {bulk.map((m) => m.displayName).join(', ')}.</span>
              </p>
            )}
            <ul className="reconnect-list">
              {matches
                .filter((m) => m.kind !== 'matched-path' && m.kind !== 'matched-id')
                .map((m) => {
                  const chosen = m.kind === 'matched-title' ? m.listId : choice[m.sourceId];
                  return (
                    <li key={m.sourceId} data-testid={`reconnect-${m.sourceId}`}>
                      <strong>{m.displayName}</strong>
                      {m.kind === 'matched-title' && <>: one list on this site has the same title, but its address differs from the saved one. </>}
                      {m.kind === 'ambiguous' && (
                        <>
                          : {m.candidates.length} lists on this site have this title. Choose one:{' '}
                          <select aria-label={`List for ${m.displayName}`} value={choice[m.sourceId] ?? ''} onChange={(e) => setChoice((c) => ({ ...c, [m.sourceId]: e.target.value }))}>
                            <option value="">Choose a list</option>
                            {m.candidates.map((l) => (
                              <option key={l.id} value={l.id}>
                                {l.title}
                                {l.serverRelativeUrl ? ` (${l.serverRelativeUrl})` : ''}
                              </option>
                            ))}
                          </select>{' '}
                        </>
                      )}
                      {m.kind === 'missing' && <>: the saved list was not found on this site. Check the site address, or use Replace / Rebind to move its components to another source.</>}
                      {m.kind !== 'missing' && (
                        <button
                          type="button"
                          disabled={busy || !chosen}
                          onClick={() => {
                            if (!chosen) return;
                            linkSource({ sourceId: m.sourceId, site: { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl }, listId: chosen });
                            setSelectedId(m.sourceId);
                            setConfirmBulkPreview([m.sourceId]);
                            setMessage({ kind: 'ok', text: `Reconnected "${m.displayName}". Read a preview to fill the page components that use it.` });
                          }}
                        >
                          Reconnect "{m.displayName}"
                        </button>
                      )}
                    </li>
                  );
                })}
            </ul>
          </div>
        )}
        {confirmBulkPreview && confirmBulkPreview.some((id) => linked[id]) && (
          <div role="group" aria-label="Confirm sample previews" className="banner" data-testid="bulk-preview-confirm">
            <p>
              Read previews now? Studio will ask the connected {activeKind.current === 'browser-bridge' ? 'SharePoint tab' : 'CLI session'} to read up to <strong>{rows}</strong> records for each source:
            </p>
            <ul>
              {confirmBulkPreview
                .filter((id) => linked[id])
                .map((id) => {
                  const d = dataSources.find((x) => x.id === id);
                  if (!d) return null;
                  const cols = includedFields(d).filter((n) => SAFE_NAME.test(n)).map((n) => d.schema.fields.find((f) => f.internalName === n)?.displayName ?? n);
                  return (
                    <li key={id}>
                      <strong>{d.displayName}</strong>: {cols.join(', ') || '(no column selected: nothing is read)'}
                    </li>
                  );
                })}
            </ul>
            <p className="muted">People and lookups are reduced to display names. Rows stay in this page&rsquo;s memory only: they are not saved, not written to a schema file and never exported.</p>
            <div className="row">
              <button type="button" onClick={() => setConfirmBulkPreview(null)}>
                Not now
              </button>
              <button
                type="button"
                disabled={busy || !canReadAny}
                onClick={() => {
                  const ids = confirmBulkPreview.filter((id) => linked[id]);
                  setConfirmBulkPreview(null);
                  void readSamples(ids);
                }}
              >
                Read all previews
              </button>
            </div>
          </div>
        )}

        {lists.length > 0 && (
          <>
            <label className="field">
              List
              <select aria-label="List" value={listId} onChange={(e) => setListId(e.target.value)}>
                {lists
                  .filter((l) => !l.hidden)
                  .map((l) => (
                    <option key={l.id} value={l.id}>
                      {l.title}
                    </option>
                  ))}
              </select>
            </label>
            <button type="button" onClick={() => void loadSchema()} disabled={busy || !listId}>
              Load schema
            </button>
            <p className="muted">Loading the schema reads column definitions only. Sample rows are a separate, optional step.</p>
          </>
        )}

      </fieldset>

      {selected && (
        <>
          <h3>Schema: {selected.displayName}</h3>
          <label className="field">
            <span>
              <input type="checkbox" checked={showSystem} onChange={(e) => setShowSystem(e.target.checked)} /> Show system fields (advanced)
            </span>
          </label>
          {/* scrollable region: keyboard-focusable so it can be scrolled without a mouse */}
          {/* eslint-disable-next-line jsx-a11y/no-noninteractive-tabindex */}
          <div className="scroll" role="region" aria-label="Schema grid" tabIndex={0}>
            <table data-testid="schema-grid">
              <thead>
                <tr>
                  <th scope="col">Include</th>
                  <th scope="col">Display name</th>
                  <th scope="col">Internal name</th>
                  <th scope="col">SharePoint type</th>
                  <th scope="col">Studio type</th>
                  <th scope="col">Display as</th>
                  <th scope="col">Required</th>
                  <th scope="col">Multiple</th>
                  <th scope="col">Hidden</th>
                  <th scope="col">Read-only</th>
                  <th scope="col">Confidence</th>
                  <th scope="col">Warnings</th>
                  {selected.live && <th scope="col">LiveData interpretation</th>}
                </tr>
              </thead>
              <tbody>
                {selected.schema.fields
                  .filter((f) => showSystem || !f.system)
                  .map((f) => (
                    <tr key={f.internalName}>
                      <td>
                        <input type="checkbox" aria-label={`Include ${f.displayName}`} checked={selected.fieldSettings[f.internalName]?.include ?? false} onChange={(e) => replace(updateFieldSetting(selected, f.internalName, { include: e.target.checked }))} />
                      </td>
                      <td>{f.displayName}</td>
                      <td>
                        <code>{f.internalName}</code>
                      </td>
                      <td>{f.source.nativeType}</td>
                      <td>{f.type}</td>
                      <td>
                        <select aria-label={`Display ${f.displayName} as`} value={selected.fieldSettings[f.internalName]?.displayType ?? 'default'} onChange={(e) => replace(updateFieldSetting(selected, f.internalName, { displayType: e.target.value as DisplayType }))}>
                          {allowedDisplayTypes(f.type).map((t) => (
                            <option key={t} value={t}>
                              {DISPLAY_LABEL[t]}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td>{f.required ? 'Yes' : 'No'}</td>
                      <td>{f.multiple ? 'Yes' : 'No'}</td>
                      <td>{f.hidden ? 'Yes' : 'No'}</td>
                      <td>{f.readOnly ? 'Yes' : 'No'}</td>
                      <td>{f.confidence}</td>
                      <td>{f.warnings.map((w) => w.message).join(' ')}</td>
                      {selected.live &&
                        (() => {
                          const li = liveInterpretation(f, regionalOf(selected));
                          return (
                            <td data-testid={`live-interpretation-${f.internalName}`}>
                              {li.summary}
                              {li.details.length > 0 && (
                                <details>
                                  <summary>Details</summary>
                                  <ul>
                                    {li.details.map((d) => (
                                      <li key={d}>{d}</li>
                                    ))}
                                  </ul>
                                </details>
                              )}
                            </td>
                          );
                        })()}
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
          <p className="muted">Display types change how Studio shows a column. They are never written back to SharePoint.</p>

          <RegionalProfileEditor
            profile={regionalOf(selected)}
            canDiscover={!!linked[selected.id] && !!connector.current?.getRegionalSettings}
            busy={busy}
            onDiscover={() => void rediscoverRegional(selected)}
            onChange={(p) => {
              // Advanced/Offline: a pasted profile is used until the next discovery through the Edge session, which replaces it
              const next: DataSource = { ...selected };
              if (p) next.regional = p;
              else delete next.regional;
              if (next.live?.regional) {
                const live = { ...next.live };
                delete live.regional;
                next.live = live;
              }
              replace(next);
            }}
          />

          <SourceModesSection
            key={`${selected.id}-${selected.live?.webUrl ?? ''}-${selected.live?.acknowledgedExperimental ? 1 : 0}`}
            selected={selected}
            components={components}
            dataSources={dataSources}
            sample={samples[selected.id]}
            listLiveEnabled={listLiveEnabled}
            onReplaceSource={replace}
            dispatch={dispatch}
            onMessage={setMessage}
          />

          <h3>Sample rows (optional, memory only)</h3>
          {canRead ? (
            <>
              <p data-testid="preview-fields">
                Fields that will be read: <strong>{includedFields(selected).filter((n) => SAFE_NAME.test(n)).join(', ') || '(none)'}</strong>. Attachments are never read. Only display names are kept for people and lookups.
              </p>
              <label className="field">
                Rows to read (maximum {MAX_PREVIEW_ROWS})
                <input value={rows} inputMode="numeric" onChange={(e) => setRows(Math.max(1, Math.min(MAX_PREVIEW_ROWS, Number(e.target.value) || DEFAULT_PREVIEW_ROWS)))} />
              </label>
              <button type="button" onClick={() => setConfirmPreview(selected.id)} disabled={busy || !canReadNow}>
                Read {rows} sample rows
              </button>
              {(confirmPreview === selected.id || previewRequest === selected.id) && (
                <div role="group" aria-label="Confirm sample preview" className="banner" data-testid="preview-confirm">
                  <p>
                    Studio will ask the connected {activeKind.current === 'browser-bridge' ? 'SharePoint tab' : 'CLI session'} to read up to <strong>{rows}</strong> records. Columns: <strong>{includedFields(selected).filter((n) => SAFE_NAME.test(n)).map((n) => selected.schema.fields.find((f) => f.internalName === n)?.displayName ?? n).join(', ') || '(none)'}</strong>. People and lookups are reduced to display names. Rows stay in this page&rsquo;s memory only: they are not saved, not written to a schema file and never exported.
                  </p>
                  <div className="row">
                    <button
                      type="button"
                      onClick={() => {
                        setConfirmPreview(null);
                        onPreviewRequestDone();
                      }}
                    >
                      Cancel
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setConfirmPreview(null);
                        onPreviewRequestDone();
                        void readSamples([selected.id]);
                      }}
                    >
                      Read preview
                    </button>
                  </div>
                </div>
              )}
            </>
          ) : (
            <p className="muted">{previewRequest === selected.id ? 'Reconnect this data source to read a preview: connect above, load the lists, then use Reconnect for this source.' : 'Schema only. Reading sample rows needs a live connection to this list; schema files never contain rows.'}</p>
          )}

          {samples[selected.id] && (
            <>
              <p className="muted">
                Read {samples[selected.id]?.rows.length} rows at {samples[selected.id]?.at.slice(11, 19)}
                {samples[selected.id]?.partial ? ' (truncated: more rows exist)' : ''}. Not saved with the project. Shown as plain text.
              </p>
              {/* eslint-disable-next-line jsx-a11y/no-noninteractive-tabindex */}
              <div className="scroll" role="region" aria-label="Sample rows" tabIndex={0}>
                <table data-testid="sample-grid">
                  <thead>
                    <tr>
                      {includedFields(selected, showSystem).map((n) => (
                        <th key={n} scope="col">
                          {selected.schema.fields.find((f) => f.internalName === n)?.displayName}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {(samples[selected.id]?.rows ?? []).slice(0, MAX_PREVIEW_ROWS).map((r) => (
                      <tr key={r.id}>
                        {includedFields(selected, showSystem).map((n) => (
                          <td key={n}>{Array.isArray(r.values[n]) ? (r.values[n] as string[]).join(', ') : String(r.values[n] ?? '')}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <button type="button" onClick={() => onPreview(selected.id, null)}>
                Discard sample rows
              </button>
            </>
          )}

          <DataComponentWizard source={selected} selectedFields={includedFields(selected)} dataSources={dataSources} dataCtx={dataCtx} draft={draft} onDraft={setDraft} onAdd={(c) => { onAddComponent(c); setDraft(null); setMessage({ kind: 'ok', text: 'Added the component to the page. Its settings are in the Inspector.' }); }} />

          <h3>Suggested charts</h3>
          {(() => {
            const recs = chartRecommendations(selected);
            return recs.length === 0 ? (
              <p className="muted">Select a choice, date, person, Yes/No or number column to get chart suggestions.</p>
            ) : (
              <ul data-testid="chart-recommendations">
                {recs.map((r) => (
                  <li key={r.id}>
                    <strong>{r.title}</strong>
                    <br />
                    <span className="muted">{r.why}</span>
                    <br />
                    <button type="button" onClick={() => setDraft(r.chart)} aria-label={`Preview chart: ${r.title}`}>
                      Preview
                    </button>{' '}
                    <button type="button" onClick={() => { onAddComponent({ ...r.chart }); setMessage({ kind: 'ok', text: 'Added the chart to the page. Its settings are in the Inspector.' }); }} aria-label={`Add chart: ${r.title}`}>
                      Add
                    </button>
                  </li>
                ))}
              </ul>
            );
          })()}
          {onAddComponents && (
            <>
              <h3>Templates</h3>
              <p className="muted">SharePoint List Dashboard: a heading, row and total KPIs, up to two suggested charts and a table of the selected columns. Every component starts in design preview; choose Snapshot or Live SharePoint List for each before exporting.</p>
              <button type="button" onClick={() => { const cs = listDashboardTemplate(selected); onAddComponents(cs); setMessage({ kind: 'ok', text: `Added the SharePoint List Dashboard (${cs.length} components).` }); }}>
                Create SharePoint List Dashboard
              </button>
              {onOpenDashboardWizard && (
                <button type="button" className="primary" onClick={() => onOpenDashboardWizard(selected.id)}>
                  Create dashboard from data…
                </button>
              )}
            </>
          )}

          <h3>Suggested for this list</h3>
          {suggestions.length === 0 ? (
            <p className="muted">Include some columns to get suggestions.</p>
          ) : (
            <ul data-testid="suggestions">
              {suggestions.map((s) => {
                const accepted = selected.acceptedSuggestionIds.includes(s.id);
                const rejected = selected.rejectedSuggestionIds.includes(s.id);
                return (
                  <li key={s.id}>
                    <strong>{s.title}</strong>
                    <br />
                    <span className="muted">{s.explanation}</span>
                    <br />
                    <button type="button" aria-pressed={accepted} onClick={() => replace({ ...selected, acceptedSuggestionIds: accepted ? selected.acceptedSuggestionIds.filter((x) => x !== s.id) : [...selected.acceptedSuggestionIds, s.id].slice(-100), rejectedSuggestionIds: selected.rejectedSuggestionIds.filter((x) => x !== s.id) })}>
                      {accepted ? 'Accepted' : 'Accept'}
                    </button>{' '}
                    {(() => {
                      const d = draftFromSuggestion(s, selected);
                      return d ? (
                        <>
                          <button type="button" onClick={() => setDraft(d)}>
                            Preview
                          </button>{' '}
                          <button type="button" onClick={() => { onAddComponent(d); setMessage({ kind: 'ok', text: 'Added the component to the page. Its settings are in the Inspector.' }); }}>
                            Add
                          </button>{' '}
                        </>
                      ) : (
                        <span className="muted">No component for this yet. </span>
                      );
                    })()}
                    <button type="button" aria-pressed={rejected} onClick={() => replace({ ...selected, rejectedSuggestionIds: rejected ? selected.rejectedSuggestionIds.filter((x) => x !== s.id) : [...selected.rejectedSuggestionIds, s.id].slice(-100), acceptedSuggestionIds: selected.acceptedSuggestionIds.filter((x) => x !== s.id) })}>
                      {rejected ? 'Rejected' : 'Reject'}
                    </button>
                  </li>
                );
              })}
            </ul>
          )}
        </>
      )}

      <h3>Diagnostics</h3>
      <p className="muted">Operation type, connector, duration, outcome, masked host and list, and counts only. No names, addresses, tokens or row values.</p>
      <pre className="muted" data-testid="diagnostics-preview">
        {diagnosticsText}
      </pre>
      <button type="button" onClick={() => void navigator.clipboard?.writeText(diagnosticsText).catch(() => undefined)}>
        Copy sanitized diagnostics
      </button>
    </section>
  );
}
