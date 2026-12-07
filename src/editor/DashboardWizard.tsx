import { useState } from 'react';
import { approvedFields, buildDashboard, DASHBOARD_LAYOUT_LABELS, DASHBOARD_LAYOUTS, planDashboard, retargetItem, retargetOptions, type DashboardLayout, type PlanItem } from '../core/data/dashboardPlan';
import type { DataSource } from '../core/data/types';
import type { DataContext } from '../core/data/viewModel';
import { renderPage } from '../core/export/render';
import type { Component, Project } from '../core/project';

interface Props {
  dataSources: DataSource[];
  dataCtx: DataContext;
  /** The page's theme and accent, so the preview looks like the page. */
  theme: Project['page']['theme'];
  accent: string;
  hasH1: boolean;
  initialSourceId?: string;
  onInsert: (components: Component[]) => void;
  onClose: () => void;
}

const KIND_LABEL: Record<PlanItem['kind'], string> = { kpi: 'KPI', chart: 'Chart', table: 'Table', cards: 'Cards' };

/** Small schematic of a layout (decorative). */
function LayoutSketch({ layout }: { layout: DashboardLayout }) {
  const box = (cls: string, key: number) => <span key={key} className={`dw-sketch__b ${cls}`} />;
  const rows: string[][] = layout === 'stacked' ? [['w'], ['w'], ['w']] : layout === 'kpi-row-2-1' ? [['k', 'k', 'k'], ['m', 's'], ['w']] : [['k', 'k', 'k'], ['h', 'h'], ['w']];
  return (
    <span className="dw-sketch" aria-hidden="true">
      {rows.map((r, i) => (
        <span key={i} className="dw-sketch__row">
          {r.map((c, j) => box(`dw-sketch__b--${c}`, j))}
        </span>
      ))}
    </span>
  );
}

/**
 * Dashboard Generation Wizard (D-054): choose a source and columns, review the planned items (each with why), pick a
 * layout, see it rendered, then insert everything in one undo step. Built from the schema only; all components start
 * in design preview; nothing changes on the page until "Insert dashboard".
 */
export function DashboardWizard({ dataSources, dataCtx, theme, accent, hasH1, initialSourceId, onInsert, onClose }: Props) {
  const usableSources = dataSources.filter((s) => approvedFields(s).length > 0);
  const [sourceId, setSourceId] = useState(initialSourceId && usableSources.some((s) => s.id === initialSourceId) ? initialSourceId : (usableSources[0]?.id ?? ''));
  const source = usableSources.find((s) => s.id === sourceId);
  // per source: columns the author switched off, and per plan item: the author's on/off and column choices
  const [excluded, setExcluded] = useState<Record<string, string[]>>({});
  const [choices, setChoices] = useState<Record<string, { enabled?: boolean; field?: string }>>({});
  const [layout, setLayout] = useState<DashboardLayout>('kpi-row-2-1');

  const fields = source ? approvedFields(source) : [];
  const off = excluded[sourceId] ?? [];
  const selected = fields.map((f) => f.internalName).filter((n) => !off.includes(n));
  const key = (id: string) => `${sourceId}|${id}`;
  const items: PlanItem[] = (source ? planDashboard(source, selected).items : []).map((it) => {
    const o = choices[key(it.id)];
    let x = it;
    if (o?.field && source) x = retargetItem(x, source, o.field);
    if (o?.enabled !== undefined) x = { ...x, enabled: o.enabled };
    return x;
  });
  const plan = source ? { sourceId: source.id, title: `${source.displayName} dashboard`, items } : null;
  let n = 0;
  const built = plan ? buildDashboard(plan, layout, { hasH1, idGen: () => `dwp-${++n}` }) : [];
  const enabledCount = items.filter((i) => i.enabled).length;
  const previewProject: Project = { schemaVersion: 1, name: 'dashboard preview', page: { title: 'Dashboard preview', lang: 'en', accent, ...(theme ? { theme } : {}), exportProfile: 'static-safe', liveSources: [], dataSources, components: built } } as Project;
  const previewDoc = plan ? renderPage(previewProject, undefined, dataCtx) : '';

  const toggleField = (name: string) => setExcluded((e) => ({ ...e, [sourceId]: off.includes(name) ? off.filter((x) => x !== name) : [...off, name] }));
  const choose = (id: string, patch: { enabled?: boolean; field?: string }) => setChoices((c) => ({ ...c, [key(id)]: { ...c[key(id)], ...patch } }));

  return (
    <section className="panel dashboard-wizard" aria-labelledby="dw-h" data-testid="dashboard-wizard">
      <div className="panel-head">
        <h2 id="dw-h">Create dashboard from data</h2>
        <button type="button" onClick={onClose}>
          Close
        </button>
      </div>
      <p className="muted">Built from the column list only (no rows are read). Every data component starts in design preview: choose Snapshot or Live per component before exporting. Nothing is added until you click Insert dashboard.</p>
      {usableSources.length === 0 ? (
        <p role="status">Add a data source and tick at least one column for reading in the Data tab first.</p>
      ) : (
        <>
          <fieldset>
            <legend>1. Data source and columns</legend>
            <label>
              Data source
              <select value={sourceId} onChange={(e) => setSourceId(e.target.value)}>
                {usableSources.map((s) => (
                  <option key={s.id} value={s.id}>
                    {s.displayName}
                  </option>
                ))}
              </select>
            </label>
            <div className="dw-fields" role="group" aria-label="Columns to use">
              {fields.map((f) => (
                <label key={f.internalName} className="dw-check">
                  <input type="checkbox" checked={selected.includes(f.internalName)} onChange={() => toggleField(f.internalName)} />
                  {f.displayName} <span className="muted">({f.type})</span>
                </label>
              ))}
            </div>
          </fieldset>
          <fieldset>
            <legend>2. Review the planned items ({enabledCount} of {items.length} on)</legend>
            <ul className="dw-items" data-testid="dw-items">
              {items.map((it) => {
                const opts = source ? retargetOptions(it, source) : [];
                const c = it.component;
                const current = c.type === 'dataKpi' ? c.calc.field : c.type === 'dataChart' ? c.chart.groupBy : undefined;
                return (
                  <li key={it.id} className="dw-item">
                    <label className="dw-check">
                      <input type="checkbox" checked={it.enabled} aria-describedby={`dw-why-${it.id}`} onChange={(e) => choose(it.id, { enabled: e.target.checked })} />
                      <strong>
                        {KIND_LABEL[it.kind]}: {it.title}
                      </strong>
                    </label>
                    <span className="muted" id={`dw-why-${it.id}`}>
                      {it.why}
                    </span>
                    {opts.length > 1 && current && source && (
                      <label>
                        Column for “{it.title}”
                        <select value={current} onChange={(e) => choose(it.id, { field: e.target.value })}>
                          {opts.map((f) => (
                            <option key={f.internalName} value={f.internalName}>
                              {f.displayName}
                            </option>
                          ))}
                        </select>
                      </label>
                    )}
                  </li>
                );
              })}
            </ul>
          </fieldset>
          <fieldset>
            <legend>3. Layout</legend>
            <div className="dw-layouts" role="radiogroup" aria-label="Dashboard layout">
              {DASHBOARD_LAYOUTS.map((l) => (
                <label key={l} className={`dw-layout${layout === l ? ' dw-layout--on' : ''}`}>
                  <input type="radio" name="dw-layout" value={l} checked={layout === l} onChange={() => setLayout(l)} />
                  <LayoutSketch layout={l} />
                  <strong>{DASHBOARD_LAYOUT_LABELS[l].title}</strong>
                  <span className="muted">{DASHBOARD_LAYOUT_LABELS[l].description}</span>
                </label>
              ))}
            </div>
          </fieldset>
          <h3>Preview</h3>
          <iframe title="Dashboard preview" className="wizard-preview dw-preview" sandbox="" srcDoc={previewDoc} data-testid="dw-preview" />
          <div className="row">
            <button type="button" onClick={onClose}>
              Cancel
            </button>
            <button
              type="button"
              className="primary"
              disabled={!plan || enabledCount === 0}
              onClick={() => {
                if (!plan) return;
                onInsert(buildDashboard(plan, layout, { hasH1 }));
              }}
            >
              Insert dashboard ({enabledCount} item{enabledCount === 1 ? '' : 's'})
            </button>
          </div>
        </>
      )}
    </section>
  );
}
