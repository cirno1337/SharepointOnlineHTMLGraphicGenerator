import type { WorkbookData } from '../../core/excel/types';
import type { Component } from '../../core/project';
import { KpiExtras } from '../VisualEditors';
import type { Pick } from '../WorkbookPanel';
import { BindingEditor } from './BindingEditor';
import type { OnChange } from './types';

type Kpi = Extract<Component, { type: 'kpi' }>;
type Table = Extract<Component, { type: 'table' }>;

export function KpiEditor({ c, workbook, pick, onChange }: { c: Kpi; workbook: WorkbookData | null; pick: Pick | null; onChange: OnChange }) {
  return (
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
  );
}

export function TableEditor({ c, workbook, pick, onChange }: { c: Table; workbook: WorkbookData | null; pick: Pick | null; onChange: OnChange }) {
  return (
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
  );
}
