import { useState } from 'react';
import { isDataComponent, type DataComponent } from '../core/data/binding';
import { draftFor, previewProject, type DraftKind } from '../core/data/drafts';
import { buildSnapshot, SNAPSHOT_CONSENT, snapshotSummary, type SnapshotSummary } from '../core/data/snapshot';
import type { DataSource } from '../core/data/types';
import type { DataContext, PreviewSample } from '../core/data/viewModel';
import { renderPage } from '../core/export/render';
import { DataComponentEditor } from './DataComponentEditor';

const KINDS: { kind: DraftKind; label: string }[] = [
  { kind: 'dataTable', label: 'Table' },
  { kind: 'dataKpi', label: 'KPI' },
  { kind: 'dataCards', label: 'Cards' },
];

interface WizardProps {
  source: DataSource;
  /** Columns currently ticked in the schema grid: preselected in the wizard. */
  selectedFields: string[];
  dataSources: DataSource[];
  dataCtx: DataContext;
  draft: DataComponent | null;
  onDraft: (d: DataComponent | null) => void;
  onAdd: (c: DataComponent) => void;
}

/** Create component: choose a kind, configure it, see it rendered, then "Add to page". Ticking columns alone adds nothing. */
export function DataComponentWizard({ source, selectedFields, dataSources, dataCtx, draft, onDraft, onAdd }: WizardProps) {
  return (
    <section aria-labelledby="create-component-h" data-testid="component-wizard">
      <h3 id="create-component-h">Create component</h3>
      <div className="row wrap" role="group" aria-label="Component kind">
        {KINDS.map((k) => (
          <button key={k.kind} type="button" aria-pressed={draft?.type === k.kind} onClick={() => onDraft(draftFor(k.kind, source, selectedFields))}>
            {k.label}
          </button>
        ))}
      </div>
      {!draft && <p className="muted">Pick a kind to configure and preview it. Nothing is added to the page until you click Add to page.</p>}
      {draft && (
        <>
          <DataComponentEditor component={draft} dataSources={dataSources} onChange={onDraft} />
          <h4>Preview</h4>
          <iframe title="Component preview" className="wizard-preview" sandbox="" srcDoc={renderPage(previewProject(draft, dataSources), undefined, dataCtx)} data-testid="wizard-preview" />
          <div className="row">
            <button type="button" onClick={() => onDraft(null)}>
              Cancel
            </button>
            <button type="button" className="primary" onClick={() => onAdd(draft)}>
              Add to page
            </button>
          </div>
        </>
      )}
    </section>
  );
}

function bytes(n: number): string {
  return n < 1024 ? `${n} bytes` : `${(n / 1024).toFixed(1)} KB`;
}

function SummaryList({ s }: { s: SnapshotSummary }) {
  return (
    <ul data-testid="snapshot-summary">
      <li>Rows: {s.rows}{s.partial ? ' (a sample of a larger list)' : ''}</li>
      <li>Fields: {s.fields.map((f) => f.displayName).join(', ') || '(none)'}</li>
      <li>Estimated size: {bytes(s.estimatedBytes)}</li>
      <li>Person fields present: {s.personFields.length > 0 ? `${s.personFields.join(', ')} (display names will be embedded)` : 'none'}</li>
      {s.sensitiveFields.length > 0 && <li>Possibly sensitive field names: {s.sensitiveFields.join(', ')}. Check that everyone who can view the page may see them.</li>}
    </ul>
  );
}

interface SnapshotProps {
  component: DataComponent;
  dataSources: DataSource[];
  previews: Record<string, PreviewSample | 'expired'>;
  onChange: (c: DataComponent) => void;
}

/** Export mode of a data component and the explicit, informed snapshot confirmation. */
export function ExportModeControls({ component: c, dataSources, previews, onChange }: SnapshotProps) {
  const [pending, setPending] = useState<{ summary: SnapshotSummary; component: DataComponent } | null>(null);
  const source = dataSources.find((d) => d.id === c.binding.dataSourceId);
  const sample = source ? previews[source.id] : undefined;
  const live = typeof sample === 'object' ? sample : null;

  function setMode(mode: 'design-preview' | 'snapshot') {
    const rest = { ...c.binding, mode };
    if (mode === 'design-preview') delete rest.snapshot; // rows are never kept unless a snapshot is the chosen mode
    onChange({ ...c, binding: rest } as DataComponent);
    setPending(null);
  }

  function prepare() {
    if (!source || !live || !isDataComponent(c)) return;
    const snap = buildSnapshot(c, source, live);
    setPending({ summary: snapshotSummary(snap, source), component: { ...c, binding: { ...c.binding, mode: 'snapshot', snapshot: snap } } as DataComponent });
  }

  const existing = c.binding.snapshot && source ? snapshotSummary(c.binding.snapshot, source) : null;
  return (
    <section aria-labelledby={`mode-h-${c.id}`}>
      <h4 id={`mode-h-${c.id}`}>Export behavior</h4>
      <label className="field">
        Mode
        <select aria-label="Export mode" value={c.binding.mode === 'live' ? 'live' : c.binding.mode} onChange={(e) => (e.target.value === 'snapshot' ? setMode('snapshot') : e.target.value === 'design-preview' ? setMode('design-preview') : undefined)}>
          <option value="design-preview">Design preview (shown in Studio only, blocks export)</option>
          <option value="snapshot">Snapshot (embeds a confirmed copy of the rows)</option>
          <option value="live" disabled title="Microsoft documents live SharePoint List data for HTML Pages, but Studio has not yet verified the runtime binding contract.">
            Live SharePoint List (experimental, contract not yet verified)
          </option>
        </select>
      </label>
      <p className="muted">Live SharePoint List: Experimental. Microsoft documents live SharePoint List data for HTML Pages, but Studio has not yet verified the runtime binding contract, so it is not available.</p>
      {c.binding.mode === 'design-preview' && <p className="muted">This component shows memory-only preview rows in Studio. Nothing from SharePoint is exported until you embed a snapshot.</p>}
      {c.binding.mode === 'snapshot' && (
        <>
          {existing ? (
            <>
              <p role="status">A snapshot is embedded (taken {c.binding.snapshot?.takenAt.slice(0, 19).replace('T', ' ')} UTC).</p>
              <SummaryList s={existing} />
            </>
          ) : (
            <p className="muted">No snapshot embedded yet.</p>
          )}
          {!pending && (
            <button type="button" onClick={prepare} disabled={!live}>
              {existing ? 'Replace snapshot…' : 'Embed snapshot…'}
            </button>
          )}
          {!live && <p className="muted">Read a preview of the data source first: a snapshot is a copy of the rows you are looking at.</p>}
          {existing && (
            <button type="button" onClick={() => onChange({ ...c, binding: { ...c.binding, snapshot: undefined } } as DataComponent)}>
              Remove snapshot
            </button>
          )}
        </>
      )}
      {pending && (
        <div role="alertdialog" aria-labelledby={`snap-h-${c.id}`} className="banner" data-testid="snapshot-consent">
          <p id={`snap-h-${c.id}`}>
            <strong>{SNAPSHOT_CONSENT(pending.summary.rows)}</strong>
          </p>
          <SummaryList s={pending.summary} />
          <div className="row">
            <button type="button" onClick={() => setPending(null)}>
              Cancel
            </button>
            <button
              type="button"
              className="primary"
              onClick={() => {
                onChange(pending.component);
                setPending(null);
              }}
            >
              Embed {pending.summary.rows} record{pending.summary.rows === 1 ? '' : 's'}
            </button>
          </div>
        </div>
      )}
    </section>
  );
}
