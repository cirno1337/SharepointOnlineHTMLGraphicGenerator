import { useState } from 'react';
import { normalizeAddress } from '../../core/excel/address';
import { makeBinding } from '../../core/excel/resolve';
import type { WorkbookData } from '../../core/excel/types';
import type { Binding, Component, Selection } from '../../core/project';
import type { Pick } from '../WorkbookPanel';

function describeBinding(b: Binding): string {
  const s = b.selection;
  const src = s.selectionType === 'cell' ? `${s.worksheet}!${s.address}` : s.selectionType === 'namedRange' ? `name ${s.name}` : `table ${s.table}`;
  return `${b.workbookName} · ${src} · imported ${b.lastImportedAt.slice(0, 10)} · snapshot (does not update automatically)`;
}

export function BindingEditor({ component, workbook, pick, onChange }: { component: Extract<Component, { type: 'kpi' | 'table' }>; workbook: WorkbookData | null; pick: Pick | null; onChange: (c: Component) => void }) {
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
