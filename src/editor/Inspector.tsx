import { AssetChooser, ImageEditor, OverlaySelect } from './AssetEditors';
import type { Asset } from '../core/assets/schema';
import { AccordionEditor, CalloutExtras, HeroEditor, KpiExtras, LinkCardsEditor } from './VisualEditors';
import { useState } from 'react';
import { normalizeAddress } from '../core/excel/address';
import { makeBinding } from '../core/excel/resolve';
import type { WorkbookData } from '../core/excel/types';
import { defaultLabelAdjacent, validateSelector, type LabelAdjacentSelector } from '../core/livedata/selector';
import type { LiveSource } from '../core/livedata/source';
import {
  isSafeHref,
  LEGACY_CELL_NOTICE,
  linkKind,
  newComponent,
  SECTION_ALIGNS,
  SECTION_BACKGROUNDS,
  SECTION_BORDERS,
  SECTION_GAPS,
  SECTION_LAYOUTS,
  SECTION_MAX_WIDTHS,
  SECTION_PADDINGS,
  type Binding,
  type Component,
  type Selection,
  type SimpleComponentType,
} from '../core/project';
import { isDataComponent } from '../core/data/binding';
import type { DataSource } from '../core/data/types';
import type { PreviewSample } from '../core/data/viewModel';
import { DataComponentEditor } from './DataComponentEditor';
import { ExportModeControls } from './DataComponentWizard';
import type { Action } from './state';
import type { Pick } from './WorkbookPanel';

type SectionComp = Extract<Component, { type: 'section' }>;

const SECTION_CHILD_TYPES: { type: Exclude<SimpleComponentType, 'section'>; label: string }[] = [
  { type: 'heading', label: 'Heading' },
  { type: 'text', label: 'Text' },
  { type: 'callout', label: 'Callout' },
  { type: 'kpi', label: 'KPI' },
  { type: 'table', label: 'Table' },
  { type: 'link', label: 'Link' },
  { type: 'timeline', label: 'Timeline' },
  { type: 'stamp', label: 'Export info' },
];

interface Props {
  component: Component | null;
  workbook: WorkbookData | null;
  pick: Pick | null;
  liveSources: LiveSource[];
  /** EXPERIMENTAL List LiveData build flag. */
  listLiveEnabled?: boolean;
  liveEnabled?: boolean;
  sections?: SectionComp[];
  parentSection?: SectionComp | null;
  onSelect?: (id: string) => void;
  dispatch?: (a: Action) => void;
  onDataSourceChange?: (ds: DataSource) => void;
  dataSources: DataSource[];
  previews: Record<string, PreviewSample | 'expired'>;
  onChange: (c: Component) => void;
  /** v0.6 page images (for the image component and image backgrounds). */
  assets?: Asset[];
}

type LiveKpi = Extract<Component, { type: 'liveKpi' }>;

function numOrUndefined(v: string): number | undefined {
  if (v.trim() === '') return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/** Whole-number field that keeps what the user types (so "-" can be typed) and commits only valid integers. */
function IntField({ label, caption, value, onCommit }: { label: string; caption: string; value: number; onCommit: (n: number) => void }) {
  const [text, setText] = useState(String(value));
  return (
    <label className="field">
      {caption}
      <input
        aria-label={label}
        inputMode="numeric"
        value={text}
        onChange={(e) => {
          setText(e.target.value);
          if (/^-?\d+$/.test(e.target.value.trim())) onCommit(Number(e.target.value.trim()));
        }}
        onBlur={() => setText(String(value))}
      />
    </label>
  );
}

/** Inspector for the EXPERIMENTAL Live Excel KPI. Excel selection (sheet + cell) is separate from the data source. */
function LiveKpiEditor({ c, liveSources, onChange }: { c: LiveKpi; liveSources: LiveSource[]; onChange: (c: Component) => void }) {
  const sel = c.selector;
  const problems = sel.type === 'label-adjacent' ? validateSelector(sel) : [];
  const setSel = (patch: Partial<LabelAdjacentSelector>) => {
    if (sel.type === 'label-adjacent') onChange({ ...c, selector: { ...sel, ...patch } });
  };
  return (
    <>
      <p role="note" className="error">
        Experimental. Uses an undocumented SharePoint behavior; see the Live Excel panel.
      </p>
      <label className="field">
        Label
        <input value={c.label} onChange={(e) => onChange({ ...c, label: e.target.value })} />
      </label>
      <label className="field">
        Source
        <select aria-label="Source" value={c.sourceId} onChange={(e) => onChange({ ...c, sourceId: e.target.value })}>
          <option value="">(choose a source)</option>
          {liveSources.map((s) => (
            <option key={s.id} value={s.id}>
              {s.displayName}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Worksheet
        <input value={c.worksheet} onChange={(e) => onChange({ ...c, worksheet: e.target.value })} />
      </label>
      <label className="field">
        Selection method
        <select
          aria-label="Selection method"
          value={sel.type}
          onChange={(e) => {
            if (e.target.value === 'label-adjacent' && sel.type !== 'label-adjacent') onChange({ ...c, selector: defaultLabelAdjacent('') });
          }}
        >
          {sel.type === 'deprecated-cell' && (
            <option value="deprecated-cell" disabled>
              Cell address (removed)
            </option>
          )}
          <option value="label-adjacent">Row label + adjacent value</option>
        </select>
      </label>
      {sel.type === 'deprecated-cell' ? (
        <p role="alert" className="error" data-testid="legacy-selector">
          {LEGACY_CELL_NOTICE} (Old address: {sel.address}.) It is not converted automatically.
        </p>
      ) : (
        <>
          <p className="muted">
            Example: a worksheet row <strong>Open issues | 23</strong> with label “Open issues”, label column 1 and value offset 1 shows 23. LiveData may omit leading blank worksheet rows. Selection therefore uses visible row content instead of Excel cell coordinates.
          </p>
          <label className="field">
            Row label
            <input aria-label="Row label" value={sel.label} aria-invalid={problems.some((p) => p.code === 'label-empty' || p.code === 'label-too-long')} onChange={(e) => setSel({ label: e.target.value })} />
          </label>
          <IntField label="Label column" caption="Label column (1 = first column of the delivered data; SharePoint may omit empty leading columns, which was not observed)" value={sel.matchColumn + 1} onCommit={(n) => setSel({ matchColumn: n - 1 })} />
          <IntField label="Value offset" caption="Value offset (columns from the label; 1 = next column, negative = left)" value={sel.valueOffset} onCommit={(n) => setSel({ valueOffset: n })} />
          <label className="field">
            <span>
              <input type="checkbox" checked={sel.caseSensitive} onChange={(e) => setSel({ caseSensitive: e.target.checked })} /> Case-sensitive match
            </span>
          </label>
          <label className="field">
            <span>
              <input type="checkbox" checked={sel.trim} onChange={(e) => setSel({ trim: e.target.checked })} /> Trim matching whitespace
            </span>
          </label>
          <label className="field">
            <span>
              <input type="checkbox" checked={sel.allowEmptyValue} onChange={(e) => setSel({ allowEmptyValue: e.target.checked })} /> Allow an empty adjacent value
            </span>
          </label>
          {problems.length > 0 && (
            <ul role="alert" className="error">
              {problems.map((p) => (
                <li key={p.code}>{p.message}</li>
              ))}
            </ul>
          )}
        </>
      )}
      <label className="field">
        Prefix
        <input value={c.prefix} onChange={(e) => onChange({ ...c, prefix: e.target.value })} />
      </label>
      <label className="field">
        Suffix
        <input value={c.suffix} onChange={(e) => onChange({ ...c, suffix: e.target.value })} />
      </label>
      <label className="field">
        Number format
        <select aria-label="Number format" value={c.numberFormat} onChange={(e) => onChange({ ...c, numberFormat: e.target.value as LiveKpi['numberFormat'] })}>
          <option value="auto">As in workbook</option>
          <option value="integer">Integer</option>
          <option value="decimal1">1 decimal</option>
          <option value="decimal2">2 decimals</option>
        </select>
      </label>
      <label className="field">
        Empty-state text
        <input value={c.emptyText} onChange={(e) => onChange({ ...c, emptyText: e.target.value })} />
      </label>
      <label className="field">
        Error-state text (optional)
        <input value={c.errorText} onChange={(e) => onChange({ ...c, errorText: e.target.value })} />
      </label>
      <label className="field">
        <span>
          <input type="checkbox" checked={c.showLoadedAt} onChange={(e) => onChange({ ...c, showLoadedAt: e.target.checked })} /> Show “Loaded from SharePoint at …”
        </span>
      </label>
      <label className="field">
        <span>
          <input type="checkbox" checked={c.showRefresh} onChange={(e) => onChange({ ...c, showRefresh: e.target.checked })} /> Show Refresh button
        </span>
      </label>
      <label className="field">
        Warning at or above (optional)
        <input value={c.warnAt ?? ''} onChange={(e) => onChange({ ...c, warnAt: numOrUndefined(e.target.value) })} />
      </label>
      <label className="field">
        Critical at or above (optional)
        <input value={c.criticalAt ?? ''} onChange={(e) => onChange({ ...c, criticalAt: numOrUndefined(e.target.value) })} />
      </label>
      <fieldset>
        <legend>Snapshot fallback (optional)</legend>
        <p className="muted">Shown only when live data is unavailable, always labelled “Snapshot fallback”. Never shown as live.</p>
        <label className="field">
          Fallback value
          <input
            value={c.fallback?.value ?? ''}
            onChange={(e) => onChange({ ...c, fallback: e.target.value === '' ? undefined : { value: e.target.value, importedAt: c.fallback?.importedAt ?? new Date().toISOString() } })}
          />
        </label>
      </fieldset>
    </>
  );
}

function describeBinding(b: Binding): string {
  const s = b.selection;
  const src = s.selectionType === 'cell' ? `${s.worksheet}!${s.address}` : s.selectionType === 'namedRange' ? `name ${s.name}` : `table ${s.table}`;
  return `${b.workbookName} · ${src} · imported ${b.lastImportedAt.slice(0, 10)} · snapshot (does not update automatically)`;
}

function BindingEditor({ component, workbook, pick, onChange }: { component: Extract<Component, { type: 'kpi' | 'table' }>; workbook: WorkbookData | null; pick: Pick | null; onChange: (c: Component) => void }) {
  const isKpi = component.type === 'kpi';
  const [kind, setKind] = useState<'cell' | 'namedRange' | 'table'>(isKpi ? 'cell' : 'table');
  const [sheet, setSheet] = useState('');
  const [address, setAddress] = useState('');
  const [name, setName] = useState('');
  const [table, setTable] = useState('');
  const [error, setError] = useState<string | null>(null);

  // A click in the workbook grid fills the cell fields (derived, adjusting state during render).
  const [lastPick, setLastPick] = useState<Pick | null>(null);
  if (pick && pick !== lastPick) {
    setLastPick(pick);
    setSheet(pick.worksheet);
    setAddress(pick.address);
    if (isKpi) setKind('cell');
  }

  if (!workbook) return <p className="muted">Import a workbook to bind this {component.type} to Excel data.</p>;

  function bind() {
    if (!workbook) return;
    let sel: Selection;
    if (kind === 'cell') {
      const addr = normalizeAddress(address);
      if (!addr) return setError(`"${address}" is not a valid cell address, e.g. B7.`);
      sel = { selectionType: 'cell', worksheet: sheet || workbook.sheets[0]?.name || '', address: addr };
    } else if (kind === 'namedRange') {
      sel = { selectionType: 'namedRange', name: name || workbook.definedNames[0]?.name || '' };
    } else {
      sel = { selectionType: 'table', table: table || workbook.tables[0]?.name || '' };
    }
    const r = makeBinding(workbook, sel);
    if (!r.ok) return setError(r.error);
    if (isKpi && r.binding.snapshot.kind !== 'scalar') return setError('A KPI needs a single value, not a table.');
    if (!isKpi && r.binding.snapshot.kind !== 'table') return setError('A table component needs an Excel table.');
    setError(null);
    onChange({ ...component, binding: r.binding });
  }

  return (
    <fieldset>
      <legend>Excel data (snapshot)</legend>
      {component.binding ? (
        <p data-testid="binding-info">
          Bound: {describeBinding(component.binding)}{' '}
          <button type="button" onClick={() => onChange({ ...component, binding: undefined })}>
            Remove binding
          </button>
        </p>
      ) : (
        <p className="muted">Not bound. Showing the static value below.</p>
      )}
      {isKpi && (
        <label className="field">
          Source type
          <select value={kind} onChange={(e) => setKind(e.target.value as typeof kind)}>
            <option value="cell">Cell</option>
            <option value="namedRange">Named range</option>
          </select>
        </label>
      )}
      {kind === 'cell' && (
        <>
          <label className="field">
            Worksheet
            <select value={sheet || workbook.sheets[0]?.name} onChange={(e) => setSheet(e.target.value)}>
              {workbook.sheets.map((s) => (
                <option key={s.name}>{s.name}</option>
              ))}
            </select>
          </label>
          <label className="field">
            Cell address (or click a cell in the workbook panel)
            <input value={address} onChange={(e) => setAddress(e.target.value)} placeholder="B7" />
          </label>
        </>
      )}
      {kind === 'namedRange' && (
        <label className="field">
          Named range
          <select value={name || workbook.definedNames[0]?.name || ''} onChange={(e) => setName(e.target.value)}>
            {workbook.definedNames.map((d) => (
              <option key={d.name}>{d.name}</option>
            ))}
          </select>
        </label>
      )}
      {kind === 'table' && (
        <label className="field">
          Excel table
          <select value={table || workbook.tables[0]?.name || ''} onChange={(e) => setTable(e.target.value)}>
            {workbook.tables.map((t) => (
              <option key={t.name}>{t.name}</option>
            ))}
          </select>
        </label>
      )}
      {error && (
        <p role="alert" className="error">
          {error}
        </p>
      )}
      <button type="button" onClick={bind} disabled={(kind === 'table' && workbook.tables.length === 0) || (kind === 'namedRange' && workbook.definedNames.length === 0)}>
        Bind to {kind === 'cell' ? 'cell' : kind === 'namedRange' ? 'named range' : 'table'}
      </button>
    </fieldset>
  );
}

function componentSummaryLabel(c: Component): string {
  switch (c.type) {
    case 'heading':
      return `H${c.level}: ${c.text || 'untitled'}`;
    case 'text':
      return c.text.slice(0, 30) || 'Text';
    case 'callout':
      return c.tone;
    case 'link':
      return c.text || 'Link';
    case 'stamp':
      return 'Export info';
    case 'kpi':
      return c.label || 'KPI';
    case 'table':
      return c.caption || 'Table';
    case 'liveKpi':
      return c.label || 'Live KPI';
    case 'timeline':
      return c.caption || 'Timeline';
    case 'section':
      return c.title || c.layout;
    case 'hero':
      return c.title || 'Hero';
    case 'linkCards':
      return c.title || 'Link cards';
    case 'accordion':
      return c.title || 'Accordion';
    case 'image':
      return c.alt || 'Image';
    case 'dataTable':
      return c.caption || 'Data table';
    case 'dataKpi':
      return c.label || 'Data KPI';
    case 'dataCards':
      return c.caption || 'Data cards';
    case 'dataChart':
      return c.caption || 'Data chart';
  }
}

export function Inspector({
  component,
  workbook,
  pick,
  liveSources,
  dataSources,
  previews,
  onChange,
  listLiveEnabled = false,
  liveEnabled = false,
  sections = [],
  parentSection = null,
  onSelect,
  dispatch,
  onDataSourceChange,
  assets = [],
}: Props) {
  const [childTypeToAdd, setChildTypeToAdd] = useState<Exclude<SimpleComponentType, 'section'>>('kpi');
  const [targetSectionId, setTargetSectionId] = useState('');
  const [confirmDeleteSection, setConfirmDeleteSection] = useState(false);

  if (!component) {
    return (
      <section aria-labelledby="insp-h" className="panel" data-testid="inspector-panel">
        <h2 id="insp-h">Inspector</h2>
        <p className="muted">Select a component in the outline to edit it.</p>
      </section>
    );
  }
  const c = component;
  const resolvedTargetSectionId = sections.some((s) => s.id === targetSectionId) ? targetSectionId : (sections[0]?.id ?? '');
  return (
    <section aria-labelledby="insp-h" className="panel" data-testid="inspector-panel">
      <h2 id="insp-h">
        Inspector: {c.type} <span className="muted">({componentSummaryLabel(c)})</span>
      </h2>
      {dispatch && c.type !== 'section' && parentSection && (
        <div className="container-bar" data-testid="section-container-bar">
          <span>
            Inside section: <strong>{parentSection.title || parentSection.layout}</strong>
          </span>
          <button type="button" onClick={() => onSelect?.(parentSection.id)}>
            Select section
          </button>
          <button type="button" onClick={() => dispatch({ type: 'move-out-of-section', id: c.id })}>
            Move out of section
          </button>
        </div>
      )}
      {dispatch && c.type !== 'section' && !parentSection && sections.length > 0 && (
        <div className="container-bar" data-testid="section-move-in-bar">
          {sections.length > 1 && (
            <select aria-label="Target section" value={resolvedTargetSectionId} onChange={(e) => setTargetSectionId(e.target.value)} style={{ flex: '1 1 9rem' }}>
              {sections.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.title || `Section (${s.layout})`}
                </option>
              ))}
            </select>
          )}
          <button
            type="button"
            disabled={!resolvedTargetSectionId}
            onClick={() => resolvedTargetSectionId && dispatch({ type: 'move-into-section', id: c.id, sectionId: resolvedTargetSectionId })}
          >
            Move into section
          </button>
        </div>
      )}
      {isDataComponent(c) && (
        <>
          <DataComponentEditor component={c} dataSources={dataSources} onChange={onChange} />
          <ExportModeControls component={c} dataSources={dataSources} previews={previews} onChange={onChange} listLiveEnabled={listLiveEnabled} {...(onDataSourceChange ? { onDataSourceChange } : {})} />
        </>
      )}
      {c.type === 'heading' && (
        <>
          <label className="field">
            Text
            <input value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
          </label>
          <label className="field">
            Level
            <select value={c.level} onChange={(e) => onChange({ ...c, level: Number(e.target.value) as 1 | 2 | 3 })}>
              <option value={1}>Heading 1</option>
              <option value={2}>Heading 2</option>
              <option value={3}>Heading 3</option>
            </select>
          </label>
        </>
      )}
      {c.type === 'text' && (
        <label className="field">
          Text
          <textarea rows={4} value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
        </label>
      )}
      {c.type === 'callout' && (
        <>
          <label className="field">
            Tone
            <select value={c.tone} onChange={(e) => onChange({ ...c, tone: e.target.value as typeof c.tone })}>
              <option value="info">Info</option>
              <option value="warning">Warning</option>
              <option value="success">Success</option>
              <option value="error">Error</option>
              <option value="neutral">Neutral</option>
            </select>
          </label>
          <label className="field">
            Text
            <textarea rows={3} value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
          </label>
          <CalloutExtras c={c} onChange={onChange} />
        </>
      )}
      {c.type === 'link' && (
        <>
          <label className="field">
            Link text
            <input value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
          </label>
          <label className="field">
            Target (root-relative path like /sites/… or an https:// URL)
            <input value={c.href} aria-invalid={!isSafeHref(c.href)} aria-describedby="href-help" onChange={(e) => onChange({ ...c, href: e.target.value })} />
          </label>
          <p id="href-help" className={isSafeHref(c.href) ? 'muted' : 'error'} role={isSafeHref(c.href) ? undefined : 'alert'}>
            {isSafeHref(c.href)
              ? linkKind(c.href) === 'external'
                ? 'External link. The destination domain must be in the site’s HTML Field Security allow list.'
                : 'Same-site link. Replace any REPLACE-WITH-… placeholder with a real path before a tenant test.'
              : 'Not a valid target. Only root-relative paths and https:// URLs are exported; the link will render as plain text.'}
          </p>
        </>
      )}
      {c.type === 'liveKpi' && <LiveKpiEditor key={c.id} c={c} liveSources={liveSources} onChange={onChange} />}
      {c.type === 'stamp' && (
        <p className="muted">Renders the export timestamp and Studio build identifier. Values are filled in at export time; the preview shows a placeholder.</p>
      )}
      {c.type === 'kpi' && (
        <>
          <label className="field">
            Label
            <input value={c.label} onChange={(e) => onChange({ ...c, label: e.target.value })} />
          </label>
          <label className="field">
            Static value {c.binding && '(overridden by binding)'}
            <input value={c.value} onChange={(e) => onChange({ ...c, value: e.target.value })} />
          </label>
          <label className="field">
            Prefix
            <input value={c.prefix} onChange={(e) => onChange({ ...c, prefix: e.target.value })} />
          </label>
          <label className="field">
            Suffix
            <input value={c.suffix} onChange={(e) => onChange({ ...c, suffix: e.target.value })} />
          </label>
          <KpiExtras c={c} onChange={onChange} />
          <BindingEditor key={c.id} component={c} workbook={workbook} pick={pick} onChange={onChange} />
        </>
      )}
      {c.type === 'table' && (
        <>
          <label className="field">
            Caption
            <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
          </label>
          {!c.binding && (
            <>
              <label className="field">
                Columns (comma-separated)
                <input value={c.columns.join(', ')} onChange={(e) => onChange({ ...c, columns: e.target.value.split(',').map((s) => s.trim()) })} />
              </label>
              <label className="field">
                Rows (one per line, cells separated by |)
                <textarea rows={4} value={c.rows.map((r) => r.join(' | ')).join('\n')} onChange={(e) => onChange({ ...c, rows: e.target.value.split('\n').map((l) => l.split('|').map((s) => s.trim())) })} />
              </label>
            </>
          )}
          <BindingEditor key={c.id} component={c} workbook={workbook} pick={pick} onChange={onChange} />
        </>
      )}
      {c.type === 'timeline' && (
        <>
          <label className="field">
            Title
            <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
          </label>
          <fieldset>
            <legend>Steps ({c.steps.length})</legend>
            {c.steps.map((s, idx) => (
              <div key={idx} className="timeline-step-editor" role="group" aria-label={`Step ${idx + 1}`}>
                <label className="field">
                  Step {idx + 1} title
                  <input value={s.title} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, title: e.target.value } : x)) })} />
                </label>
                <div className="row wrap">
                  <label className="field">
                    Status
                    <select aria-label={`Step ${idx + 1} status`} value={s.status} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, status: e.target.value as typeof s.status } : x)) })}>
                      <option value="pending">Pending</option>
                      <option value="in-progress">In progress</option>
                      <option value="complete">Complete</option>
                      <option value="blocked">Blocked</option>
                    </select>
                  </label>
                  <label className="field">
                    Milestone / date (optional)
                    <input value={s.date} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, date: e.target.value } : x)) })} />
                  </label>
                </div>
                <label className="field">
                  Description
                  <textarea rows={2} value={s.description} onChange={(e) => onChange({ ...c, steps: c.steps.map((x, k) => (k === idx ? { ...x, description: e.target.value } : x)) })} />
                </label>
                {c.steps.length > 1 && (
                  <button type="button" onClick={() => onChange({ ...c, steps: c.steps.filter((_, k) => k !== idx) })}>
                    Remove step {idx + 1}
                  </button>
                )}
              </div>
            ))}
            {c.steps.length < 20 && (
              <button
                type="button"
                onClick={() =>
                  onChange({
                    ...c,
                    steps: [...c.steps, { title: `Step ${c.steps.length + 1}`, status: 'pending', date: '', description: '' }],
                  })
                }
              >
                Add step
              </button>
            )}
          </fieldset>
        </>
      )}
      {c.type === 'hero' && <HeroEditor key={c.id} c={c} onChange={onChange} />}
      {c.type === 'hero' && c.background === 'image' && (
        <>
          <AssetChooser label="Hero background image" value={c.assetId} assets={assets} dispatch={dispatch} onChoose={(assetId) => onChange({ ...c, assetId })} maxDimension={1920} />
          <OverlaySelect value={c.overlay} onChange={(overlay) => onChange({ ...c, overlay })} />
        </>
      )}
      {c.type === 'image' && <ImageEditor key={c.id} c={c} assets={assets} dispatch={dispatch} onChange={onChange} />}
      {c.type === 'linkCards' && <LinkCardsEditor key={c.id} c={c} onChange={onChange} />}
      {c.type === 'accordion' && <AccordionEditor key={c.id} c={c} onChange={onChange} />}
      {c.type === 'section' && (
        <>
          <label className="field">
            Section label (accessible name)
            <input value={c.title} onChange={(e) => onChange({ ...c, title: e.target.value })} />
          </label>
          <label className="field">
            Layout
            <select aria-label="Layout" value={c.layout} onChange={(e) => onChange({ ...c, layout: e.target.value as typeof c.layout })}>
              {SECTION_LAYOUTS.map((v) => (
                <option key={v} value={v}>
                  {v === 'columns-2-1' ? 'Wide + narrow (2:1, stacks on mobile)' : v === 'columns-1-2' ? 'Narrow + wide (1:2, stacks on mobile)' : v === 'columns-2' ? '2 columns (stacks on mobile)' : v === 'columns-3' ? '3 columns (stacks on mobile)' : v === 'grid' ? 'Responsive grid' : v === 'container' ? 'Container' : 'Stack'}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Gap / spacing
            <select aria-label="Gap / spacing" value={c.gap} onChange={(e) => onChange({ ...c, gap: e.target.value as typeof c.gap })}>
              {SECTION_GAPS.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Max content width
            <select aria-label="Max content width" value={c.maxWidth} onChange={(e) => onChange({ ...c, maxWidth: e.target.value as typeof c.maxWidth })}>
              {SECTION_MAX_WIDTHS.map((v) => (
                <option key={v} value={v}>
                  {v === 'narrow' ? 'Narrow (42 rem)' : v === 'medium' ? 'Medium (64 rem)' : v === 'wide' ? 'Wide (80 rem)' : 'Full width'}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Alignment
            <select aria-label="Alignment" value={c.align} onChange={(e) => onChange({ ...c, align: e.target.value as typeof c.align })}>
              {SECTION_ALIGNS.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Background
            <select aria-label="Background" value={c.background} onChange={(e) => onChange({ ...c, background: e.target.value as typeof c.background })}>
              {SECTION_BACKGROUNDS.map((v) => (
                <option key={v} value={v}>
                  {v === 'image' ? 'image (with light overlay)' : v}
                </option>
              ))}
            </select>
          </label>
          {c.background === 'image' && <AssetChooser label="Section background image" value={c.backgroundAssetId} assets={assets} dispatch={dispatch} onChoose={(backgroundAssetId) => onChange({ ...c, backgroundAssetId })} maxDimension={1920} />}
          <label className="field">
            Border
            <select aria-label="Border" value={c.border} onChange={(e) => onChange({ ...c, border: e.target.value as typeof c.border })}>
              {SECTION_BORDERS.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Padding
            <select aria-label="Padding" value={c.padding} onChange={(e) => onChange({ ...c, padding: e.target.value as typeof c.padding })}>
              {SECTION_PADDINGS.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          </label>
          {dispatch && (
            <fieldset className="section-contents">
              <legend>Section contents ({c.children.length})</legend>
              <div className="row wrap">
                <label className="field inline" style={{ flex: '1 1 9rem' }}>
                  <span className="sr-only">Component type to add to section</span>
                  <select
                    aria-label="Component type to add"
                    value={childTypeToAdd}
                    onChange={(e) => setChildTypeToAdd(e.target.value as Exclude<SimpleComponentType, 'section'>)}
                  >
                    {(liveEnabled ? [...SECTION_CHILD_TYPES, { type: 'liveKpi' as const, label: 'Live KPI (experimental)' }] : SECTION_CHILD_TYPES).map((t) => (
                      <option key={t.type} value={t.type}>
                        {t.label}
                      </option>
                    ))}
                  </select>
                </label>
                <button
                  type="button"
                  onClick={() => {
                    const created = newComponent(childTypeToAdd);
                    dispatch({ type: 'insert', component: created, sectionId: c.id });
                    onSelect?.(created.id);
                  }}
                >
                  Add component to section
                </button>
              </div>
              {c.children.length === 0 ? (
                <p className="muted">This section is empty. Add a component above or move an existing component into this section from Page outline.</p>
              ) : (
                <ul className="section-children-list" aria-label="Children in section">
                  {c.children.map((ch, idx) => (
                    <li key={ch.id}>
                      <button type="button" className="link" onClick={() => onSelect?.(ch.id)}>
                        {ch.type}: {componentSummaryLabel(ch)}
                      </button>
                      <span className="row">
                        <button type="button" disabled={idx === 0} aria-label={`Move child up: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move', id: ch.id, dir: -1 })}>
                          ↑
                        </button>
                        <button type="button" disabled={idx === c.children.length - 1} aria-label={`Move child down: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move', id: ch.id, dir: 1 })}>
                          ↓
                        </button>
                        <button type="button" aria-label={`Move child out of section: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move-out-of-section', id: ch.id })}>
                          Out
                        </button>
                        <button type="button" aria-label={`Duplicate child: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'duplicate', id: ch.id })}>
                          ⧉
                        </button>
                        <button type="button" aria-label={`Delete child: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'remove', id: ch.id })}>
                          ✕
                        </button>
                      </span>
                    </li>
                  ))}
                </ul>
              )}
              <div className="row wrap">
                {c.children.length > 0 && (
                  <button type="button" onClick={() => dispatch({ type: 'unwrap-section', id: c.id })}>
                    Unwrap children to page
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => {
                    if (c.children.length === 0) {
                      dispatch({ type: 'remove', id: c.id });
                    } else {
                      setConfirmDeleteSection((v) => !v);
                    }
                  }}
                >
                  Delete section
                </button>
              </div>
              {confirmDeleteSection && c.children.length > 0 && (
                <div role="alertdialog" aria-label="Confirm section delete" className="inline-confirm">
                  <p>Delete this section and its {c.children.length} child component(s), or unwrap them to the page?</p>
                  <div className="row wrap">
                    <button
                      type="button"
                      onClick={() => {
                        dispatch({ type: 'remove', id: c.id });
                        setConfirmDeleteSection(false);
                      }}
                    >
                      Delete section and children
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        dispatch({ type: 'unwrap-section', id: c.id });
                        setConfirmDeleteSection(false);
                      }}
                    >
                      Unwrap children
                    </button>
                    <button type="button" onClick={() => setConfirmDeleteSection(false)}>
                      Cancel
                    </button>
                  </div>
                </div>
              )}
            </fieldset>
          )}
        </>
      )}
    </section>
  );
}
