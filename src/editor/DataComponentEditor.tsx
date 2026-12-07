import { AGG_LABEL, CHART_AGG_FNS, CHART_KINDS, CHART_PALETTES, FILTER_OP_LABEL, filterValueFor, isCalcValid, MAX_CARDS, MAX_COMPONENT_ROWS, validAggregations, validFilterOps, type ChartPalette, type DataChartComponent, type DataComponent } from '../core/data/binding';
import { MAX_CATEGORIES } from '../core/data/chart';
import { IconPicker } from './VisualEditors';
import type { AggFn, FilterSpec, SortSpec } from '../core/data/transform';
import type { DataSource, StudioField } from '../core/data/types';

interface Props {
  component: DataComponent;
  /** Every data source in the project (the component can be pointed at another one). */
  dataSources: DataSource[];
  onChange: (c: DataComponent) => void;
}

const SKIP_TYPES = new Set(['attachments', 'json']);

function offered(source: DataSource | undefined): StudioField[] {
  // only columns the user ticked in the data source: those are the ones a preview reads
  return (source?.schema.fields ?? []).filter((f) => source?.fieldSettings[f.internalName]?.include === true && !f.system && !SKIP_TYPES.has(f.type));
}

function fieldLabel(f: StudioField): string {
  return `${f.displayName} (${f.type})`;
}

/** Columns checklist with explicit order controls. Order is the order of `fields`. */
function ColumnsEditor({ source, fields, onChange }: { source: DataSource | undefined; fields: string[]; onChange: (f: string[]) => void }) {
  const all = offered(source);
  const nameOf = (n: string) => source?.schema.fields.find((f) => f.internalName === n)?.displayName ?? n;
  const move = (i: number, d: -1 | 1) => {
    const j = i + d;
    if (j < 0 || j >= fields.length) return;
    const next = [...fields];
    [next[i], next[j]] = [next[j] as string, next[i] as string];
    onChange(next);
  };
  return (
    <fieldset>
      <legend>Columns</legend>
      <div className="row wrap">
        {all.map((f) => (
          <label key={f.internalName}>
            <input type="checkbox" checked={fields.includes(f.internalName)} onChange={(e) => onChange(e.target.checked ? [...fields, f.internalName].slice(0, 50) : fields.filter((n) => n !== f.internalName))} /> {f.displayName}
          </label>
        ))}
      </div>
      {fields.length > 0 && (
        <ol aria-label="Column order">
          {fields.map((n, i) => (
            <li key={n}>
              {nameOf(n)}{' '}
              <button type="button" disabled={i === 0} aria-label={`Move column ${nameOf(n)} left`} onClick={() => move(i, -1)}>
                ←
              </button>
              <button type="button" disabled={i === fields.length - 1} aria-label={`Move column ${nameOf(n)} right`} onClick={() => move(i, 1)}>
                →
              </button>
            </li>
          ))}
        </ol>
      )}
    </fieldset>
  );
}

function FieldSelect({ label, source, value, onChange, optional = true, only }: { label: string; source: DataSource | undefined; value: string | undefined; onChange: (v: string | undefined) => void; optional?: boolean; only?: (f: StudioField) => boolean }) {
  const list = offered(source).filter((f) => (only ? only(f) : true));
  const missing = value !== undefined && !list.some((f) => f.internalName === value);
  return (
    <label className="field">
      {label}
      <select aria-label={label} value={value ?? ''} onChange={(e) => onChange(e.target.value === '' ? undefined : e.target.value)}>
        {optional && <option value="">(none)</option>}
        {missing && <option value={value}>{`${value} (not available)`}</option>}
        {list.map((f) => (
          <option key={f.internalName} value={f.internalName}>
            {fieldLabel(f)}
          </option>
        ))}
      </select>
    </label>
  );
}

function FiltersEditor({ source, filters, onChange }: { source: DataSource | undefined; filters: FilterSpec[]; onChange: (f: FilterSpec[]) => void }) {
  const fields = offered(source);
  const set = (i: number, patch: Partial<FilterSpec>) => onChange(filters.map((f, k) => (k === i ? { ...f, ...patch } : f)));
  return (
    <fieldset>
      <legend>Filters (all must match)</legend>
      <p className="muted" data-testid="filter-config-note">Filter values are configuration: they are saved with the project and written into the exported page (they are not list rows).</p>
      {filters.map((flt, i) => {
        const f = source?.schema.fields.find((x) => x.internalName === flt.field);
        const ops = f ? validFilterOps(f.type) : [];
        const blank = flt.op === 'is-blank' || flt.op === 'is-not-blank';
        return (
          <div className="row wrap" key={i} role="group" aria-label={`Filter ${i + 1}`}>
            <select
              aria-label={`Filter ${i + 1} column`}
              value={flt.field}
              onChange={(e) => {
                const nf = source?.schema.fields.find((x) => x.internalName === e.target.value);
                const nops = nf ? validFilterOps(nf.type) : [];
                set(i, { field: e.target.value, op: nops.includes(flt.op) ? flt.op : (nops[0] ?? 'is-blank'), value: undefined });
              }}
            >
              {fields.map((x) => (
                <option key={x.internalName} value={x.internalName}>
                  {x.displayName}
                </option>
              ))}
            </select>
            <select aria-label={`Filter ${i + 1} operator`} value={flt.op} onChange={(e) => set(i, { op: e.target.value as FilterSpec['op'] })}>
              {ops.map((o) => (
                <option key={o} value={o}>
                  {FILTER_OP_LABEL[o]}
                </option>
              ))}
            </select>
            {!blank &&
              (f?.type === 'boolean' ? (
                <select aria-label={`Filter ${i + 1} value`} value={String(flt.value ?? '')} onChange={(e) => set(i, { value: filterValueFor('boolean', e.target.value) })}>
                  <option value="">(choose)</option>
                  <option value="true">Yes</option>
                  <option value="false">No</option>
                </select>
              ) : f?.metadata?.choices && f.metadata.choices.length > 0 && (f.type === 'choice' || f.type === 'multi-choice') ? (
                <select aria-label={`Filter ${i + 1} value`} value={String(flt.value ?? '')} onChange={(e) => set(i, { value: e.target.value })}>
                  <option value="">(choose)</option>
                  {f.metadata.choices.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
              ) : (
                <input aria-label={`Filter ${i + 1} value`} type={f && (f.type === 'date' || f.type === 'datetime') ? 'date' : 'text'} value={String(flt.value ?? '')} onChange={(e) => set(i, { value: f ? filterValueFor(f.type, e.target.value) : e.target.value })} />
              ))}
            <button type="button" aria-label={`Remove filter ${i + 1}`} onClick={() => onChange(filters.filter((_, k) => k !== i))}>
              Remove
            </button>
          </div>
        );
      })}
      <button
        type="button"
        disabled={filters.length >= 10 || fields.length === 0}
        onClick={() => {
          const f = fields[0];
          if (f) onChange([...filters, { field: f.internalName, op: validFilterOps(f.type)[0] ?? 'is-blank' }]);
        }}
      >
        Add filter
      </button>
    </fieldset>
  );
}

function SortEditor({ source, sorts, onChange }: { source: DataSource | undefined; sorts: SortSpec[]; onChange: (s: SortSpec[]) => void }) {
  const s = sorts[0];
  return (
    <div className="row wrap">
      <FieldSelect label="Sort by" source={source} value={s?.field} onChange={(v) => onChange(v ? [{ field: v, direction: s?.direction ?? 'asc' }] : [])} />
      {s && (
        <label className="field">
          Direction
          <select aria-label="Sort direction" value={s.direction} onChange={(e) => onChange([{ ...s, direction: e.target.value === 'desc' ? 'desc' : 'asc' }])}>
            <option value="asc">Ascending</option>
            <option value="desc">Descending</option>
          </select>
        </label>
      )}
    </div>
  );
}

const CHART_KIND_LABEL: Record<DataChartComponent['chart']['kind'], string> = { bar: 'Bar', line: 'Line', doughnut: 'Doughnut' };
const NUMBER_TYPES = new Set(['number', 'currency', 'counter']);

/** Chart DATA settings. The binding's fields always follow the grouping and value columns. */
function ChartEditor({ c, source, onChange }: { c: DataChartComponent; source: DataSource | undefined; onChange: (c: DataComponent) => void }) {
  const set = (chart: DataChartComponent['chart']) => onChange({ ...c, chart, binding: { ...c.binding, fields: [chart.groupBy, ...(chart.agg !== 'count' && chart.valueField ? [chart.valueField] : [])].filter(Boolean) } });
  const hasNumber = (source?.schema.fields ?? []).some((f) => NUMBER_TYPES.has(f.type) && source?.fieldSettings[f.internalName]?.include === true);
  return (
    <>
      <label className="field">
        Chart type
        <select aria-label="Chart type" value={c.chart.kind} onChange={(e) => set({ ...c.chart, kind: (CHART_KINDS as readonly string[]).includes(e.target.value) ? (e.target.value as DataChartComponent['chart']['kind']) : 'bar' })}>
          {CHART_KINDS.map((k) => (
            <option key={k} value={k}>
              {CHART_KIND_LABEL[k]}
            </option>
          ))}
        </select>
      </label>
      <FieldSelect
        label="Group by column"
        source={source}
        value={c.chart.groupBy || undefined}
        optional={false}
        only={(f) => !NUMBER_TYPES.has(f.type) || f.type === 'number'}
        onChange={(v) => {
          const g = source?.schema.fields.find((f) => f.internalName === v);
          const isDate = g?.type === 'date' || g?.type === 'datetime';
          const next = { ...c.chart, groupBy: v ?? '' };
          if (isDate) next.bucket = next.bucket ?? 'month';
          else delete next.bucket;
          set(next);
        }}
      />
      {(() => {
        const g = source?.schema.fields.find((f) => f.internalName === c.chart.groupBy);
        return g?.type === 'date' || g?.type === 'datetime' ? (
          <label className="field">
            Group dates by
            <select aria-label="Group dates by" value={c.chart.bucket ?? ''} onChange={(e) => { const next = { ...c.chart }; if (e.target.value === 'day' || e.target.value === 'month' || e.target.value === 'year') next.bucket = e.target.value; else delete next.bucket; set(next); }}>
              <option value="">Each value</option>
              <option value="day">Day</option>
              <option value="month">Month</option>
              <option value="year">Year</option>
            </select>
          </label>
        ) : null;
      })()}
      {c.chart.kind !== 'line' && (
        <label className="field">
          Order
          <select aria-label="Chart order" value={c.chart.order ?? 'value'} onChange={(e) => set({ ...c.chart, order: e.target.value === 'label' ? 'label' : 'value' })}>
            <option value="value">Largest first</option>
            <option value="label">Group order (A to Z, oldest first)</option>
          </select>
        </label>
      )}
      <label className="field">
        Value
        <select
          aria-label="Chart value"
          value={c.chart.agg}
          onChange={(e) => {
            const agg = (CHART_AGG_FNS as readonly string[]).includes(e.target.value) ? (e.target.value as DataChartComponent['chart']['agg']) : 'count';
            // a value aggregation needs a number column: pick the first offered one so the chart is valid at once
            const firstNumber = (source?.schema.fields ?? []).find((f) => NUMBER_TYPES.has(f.type) && source?.fieldSettings[f.internalName]?.include === true && !f.system);
            set({ ...c.chart, agg, ...(agg !== 'count' && !c.chart.valueField && firstNumber ? { valueField: firstNumber.internalName } : {}) });
          }}
        >
          {CHART_AGG_FNS.filter((a) => a === 'count' || hasNumber).map((a) => (
            <option key={a} value={a}>
              {a === 'count' ? 'Count rows' : AGG_LABEL[a]}
            </option>
          ))}
        </select>
      </label>
      {c.chart.agg !== 'count' && <FieldSelect label="Number column" source={source} value={c.chart.valueField} optional={false} only={(f) => NUMBER_TYPES.has(f.type)} onChange={(v) => set({ ...c.chart, ...(v ? { valueField: v } : {}) })} />}
      <div className="row wrap">
        <label className="field">
          Maximum categories (2 to {MAX_CATEGORIES})
          <input
            aria-label="Maximum categories"
            inputMode="numeric"
            value={c.chart.maxCategories ?? MAX_CATEGORIES}
            onChange={(e) => {
              const raw = Number(e.target.value);
              const clamped = Number.isFinite(raw) ? Math.max(2, Math.min(MAX_CATEGORIES, Math.floor(raw))) : MAX_CATEGORIES;
              set({ ...c.chart, maxCategories: clamped });
            }}
          />
        </label>
        <label className="field">
          Palette
          <select
            aria-label="Chart palette"
            value={c.chart.palette ?? 'default'}
            onChange={(e) => set({ ...c.chart, palette: (CHART_PALETTES as readonly string[]).includes(e.target.value) ? (e.target.value as ChartPalette) : 'default' })}
          >
            <option value="default">Default</option>
            <option value="ocean">Ocean</option>
            <option value="earth">Earth</option>
            <option value="high-contrast">High contrast</option>
          </select>
        </label>
      </div>
      {c.chart.kind === 'line' && <p className="muted">A line chart joins the groups in column order (dates and numbers ascending). Use it for a column with an order, such as a date.</p>}
      <p className="muted">At most {c.chart.maxCategories ?? MAX_CATEGORIES} groups are drawn. For counts and sums the rest are combined as Other; for averages, minimums and maximums they are not shown, and the summary says so.</p>
    </>
  );
}

/**
 * Configuration of a data-bound component: DATA, DISPLAY, BEHAVIOR and ACCESSIBILITY. Used by the add-to-page wizard
 * and by the Inspector. Only choices that can work are offered (aggregations and operators follow the column type).
 */
export function DataComponentEditor({ component: c, dataSources, onChange }: Props) {
  const source = dataSources.find((d) => d.id === c.binding.dataSourceId);
  const setBinding = (patch: Partial<DataComponent['binding']>) => onChange({ ...c, binding: { ...c.binding, ...patch } } as DataComponent);
  return (
    <>
      <h4>Data</h4>
      <label className="field">
        Data source
        <select
          aria-label="Data source"
          value={c.binding.dataSourceId}
          onChange={(e) => {
            // switching source drops snapshot, filters and sorts: they belonged to the previous schema
            const rest = { ...c.binding };
            delete rest.snapshot;
            onChange({ ...c, binding: { ...rest, dataSourceId: e.target.value, fields: [], filters: [], sorts: [], mode: 'design-preview' } } as DataComponent);
          }}
        >
          {!source && <option value={c.binding.dataSourceId}>(missing data source)</option>}
          {dataSources.map((d) => (
            <option key={d.id} value={d.id}>
              {d.displayName}
            </option>
          ))}
        </select>
      </label>

      {c.type === 'dataTable' && (
        <>
          <ColumnsEditor source={source} fields={c.binding.fields} onChange={(fields) => setBinding({ fields })} />
          <FiltersEditor source={source} filters={c.binding.filters as FilterSpec[]} onChange={(filters) => setBinding({ filters })} />
          <SortEditor source={source} sorts={c.binding.sorts as SortSpec[]} onChange={(sorts) => setBinding({ sorts })} />
          <h4>Display</h4>
          <label className="field">
            Title
            <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
          </label>
          <label>
            <input type="checkbox" checked={c.showHeader} onChange={(e) => onChange({ ...c, showHeader: e.target.checked })} /> Show header
          </label>
          <label className="field">
            Density
            <select aria-label="Density" value={c.density} onChange={(e) => onChange({ ...c, density: e.target.value === 'dense' ? 'dense' : 'comfortable' })}>
              <option value="comfortable">Comfortable</option>
              <option value="dense">Dense</option>
            </select>
          </label>
          <label>
            <input type="checkbox" checked={c.striped} onChange={(e) => onChange({ ...c, striped: e.target.checked })} /> Striped rows
          </label>
          <label className="field">
            Maximum visible rows (1 to {MAX_COMPONENT_ROWS})
            <input aria-label="Maximum visible rows" inputMode="numeric" value={c.maxRows} onChange={(e) => onChange({ ...c, maxRows: Math.max(1, Math.min(MAX_COMPONENT_ROWS, Number(e.target.value) || MAX_COMPONENT_ROWS)) })} />
          </label>
          <h4>Behavior</h4>
          <p className="muted">The initial sort and the filters above are applied when the page is built.</p>
          <label>
            <input type="checkbox" checked={!!c.interactive} disabled={c.binding.mode !== 'live'} onChange={(e) => onChange({ ...c, interactive: e.target.checked ? { search: true, sortable: true, pageSize: 25 } : undefined })} /> Interactive table: search, sortable columns and pages (Live SharePoint List mode only)
          </label>
          {c.interactive && (
            <>
              <label>
                <input type="checkbox" checked={c.interactive.search} onChange={(e) => onChange({ ...c, interactive: { ...(c.interactive as NonNullable<typeof c.interactive>), search: e.target.checked } })} /> Search box
              </label>
              <label>
                <input type="checkbox" checked={c.interactive.sortable} onChange={(e) => onChange({ ...c, interactive: { ...(c.interactive as NonNullable<typeof c.interactive>), sortable: e.target.checked } })} /> Sortable columns
              </label>
              <label className="field">
                Rows per page
                <select aria-label="Rows per page" value={c.interactive.pageSize} onChange={(e) => onChange({ ...c, interactive: { ...(c.interactive as NonNullable<typeof c.interactive>), pageSize: Number(e.target.value) === 10 ? 10 : Number(e.target.value) === 50 ? 50 : 25 } })}>
                  <option value={10}>10</option>
                  <option value={25}>25</option>
                  <option value={50}>50</option>
                </select>
              </label>
              <p className="muted">Search and sorting run in the page on the columns of this table only. No network request is made.</p>
            </>
          )}
          {c.binding.mode !== 'live' && <p className="muted">Static Safe and snapshot tables have no script, so search, sorting and pages are not available for them.</p>}
          <h4>Accessibility</h4>
          <p className="muted">The title becomes the table caption.</p>
          <label className="field">
            Empty-state text
            <input value={c.emptyText} onChange={(e) => onChange({ ...c, emptyText: e.target.value })} />
          </label>
        </>
      )}

      {c.type === 'dataKpi' && (
        <>
          <FieldSelect
            label="Calculate on column"
            source={source}
            value={c.calc.field}
            onChange={(v) => {
              const f = source?.schema.fields.find((x) => x.internalName === v);
              const fn = isCalcValid(c.calc.fn, f) && v ? c.calc.fn : 'count';
              onChange({ ...c, calc: { fn, ...(v ? { field: v } : {}) }, binding: { ...c.binding, fields: v ? [v] : [] } });
            }}
          />
          <label className="field">
            Calculation
            <select
              aria-label="Calculation"
              value={c.calc.fn}
              onChange={(e) => {
                const fn = e.target.value as AggFn;
                onChange({ ...c, calc: { ...c.calc, fn } });
              }}
            >
              {validAggregations(c.calc.field ? source?.schema.fields.find((x) => x.internalName === c.calc.field) : undefined).map((fn) => (
                <option key={fn} value={fn}>
                  {AGG_LABEL[fn]}
                </option>
              ))}
            </select>
          </label>
          <FiltersEditor source={source} filters={c.binding.filters as FilterSpec[]} onChange={(filters) => setBinding({ filters })} />
          <h4>Display</h4>
          <label className="field">
            Label
            <input value={c.label} onChange={(e) => onChange({ ...c, label: e.target.value })} />
          </label>
          <label className="field">
            Prefix
            <input value={c.prefix} onChange={(e) => onChange({ ...c, prefix: e.target.value })} />
          </label>
          <label className="field">
            Suffix
            <input value={c.suffix} onChange={(e) => onChange({ ...c, suffix: e.target.value })} />
          </label>
          <h4>Extras</h4>
          <IconPicker label="KPI icon" value={c.icon} onChange={(icon) => { const next = { ...c, icon }; if (icon === undefined) delete next.icon; onChange(next); }} />
          <label className="field">
            Badge (optional)
            <input value={c.badge ?? ''} maxLength={40} onChange={(e) => { const next = { ...c }; if (e.target.value) next.badge = e.target.value; else delete next.badge; onChange(next); }} />
          </label>
          <label className="field">
            Target (optional, a positive number)
            <input
              type="number"
              min="0"
              step="any"
              value={c.target?.value ?? ''}
              onChange={(e) => {
                const v = Number(e.target.value);
                const next = { ...c };
                if (e.target.value === '' || !Number.isFinite(v) || v <= 0) delete next.target;
                else next.target = { value: v, ...(c.target?.label ? { label: c.target.label } : {}) };
                onChange(next);
              }}
            />
          </label>
          {c.target && (
            <label className="field">
              Target name (optional, shown as “N% of …”)
              <input value={c.target.label ?? ''} maxLength={40} onChange={(e) => onChange({ ...c, target: { value: (c.target as { value: number }).value, ...(e.target.value ? { label: e.target.value } : {}) } })} />
            </label>
          )}
          <p className="muted">With a target the KPI shows a progress bar and the text “N% of target” (Snapshot and Live). The bar is never the only signal.</p>
          <h4>Accessibility</h4>
          <label className="field">
            Text when there is no value
            <input value={c.emptyText} onChange={(e) => onChange({ ...c, emptyText: e.target.value })} />
          </label>
          <p className="muted">The label and the sentence describing the calculation are announced together with the value.</p>
        </>
      )}

      {c.type === 'dataChart' && (
        <>
          <ChartEditor c={c} source={source} onChange={onChange} />
          <FiltersEditor source={source} filters={c.binding.filters as FilterSpec[]} onChange={(filters) => setBinding({ filters })} />
          <h4>Display</h4>
          <label className="field">
            Title
            <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
          </label>
          <label className="field">
            Description / summary note (optional)
            <textarea aria-label="Chart description" rows={2} value={c.description ?? ''} onChange={(e) => onChange({ ...c, description: e.target.value })} />
          </label>
          <h4>Accessibility</h4>
          <label>
            <input type="checkbox" checked={c.showTable} onChange={(e) => onChange({ ...c, showTable: e.target.checked })} /> Show the data table under the chart (recommended: the numbers stay readable without the picture)
          </label>
          <p className="muted">The chart has a text summary, every bar, point and segment is labelled with its value, and colour is never the only distinction.</p>
          <label className="field">
            Empty-state text
            <input value={c.emptyText} onChange={(e) => onChange({ ...c, emptyText: e.target.value })} />
          </label>
        </>
      )}

      {c.type === 'dataCards' && (
        <>
          <FieldSelect label="Title field" source={source} value={c.titleField} onChange={(v) => onChange({ ...c, ...(v ? { titleField: v } : { titleField: undefined }) })} />
          <FieldSelect label="Subtitle field" source={source} value={c.subtitleField} onChange={(v) => onChange({ ...c, subtitleField: v })} />
          <FieldSelect label="Body field" source={source} value={c.bodyField} onChange={(v) => onChange({ ...c, bodyField: v })} />
          <FieldSelect label="Status field" source={source} value={c.statusField} onChange={(v) => onChange({ ...c, statusField: v })} />
          <FieldSelect label="Metadata field" source={source} value={c.metaField} onChange={(v) => onChange({ ...c, metaField: v })} />
          <FiltersEditor source={source} filters={c.binding.filters as FilterSpec[]} onChange={(filters) => setBinding({ filters })} />
          <SortEditor source={source} sorts={c.binding.sorts as SortSpec[]} onChange={(sorts) => setBinding({ sorts })} />
          <h4>Display</h4>
          <label className="field">
            Title
            <input value={c.caption} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
          </label>
          <label className="field">
            Grid columns
            <select aria-label="Grid columns" value={c.columns} onChange={(e) => onChange({ ...c, columns: Number(e.target.value) })}>
              {[1, 2, 3, 4].map((n) => (
                <option key={n} value={n}>
                  {n}
                </option>
              ))}
            </select>
          </label>
          <label className="field">
            Density
            <select aria-label="Density" value={c.density} onChange={(e) => onChange({ ...c, density: e.target.value === 'compact' ? 'compact' : 'comfortable' })}>
              <option value="comfortable">Comfortable</option>
              <option value="compact">Compact</option>
            </select>
          </label>
          <label>
            <input type="checkbox" checked={c.statusAccent} onChange={(e) => onChange({ ...c, statusAccent: e.target.checked })} /> Status accent (the status text is always shown too)
          </label>
          <label className="field">
            Maximum cards (1 to {MAX_CARDS})
            <input aria-label="Maximum cards" inputMode="numeric" value={c.maxCards} onChange={(e) => onChange({ ...c, maxCards: Math.max(1, Math.min(MAX_CARDS, Number(e.target.value) || MAX_CARDS)) })} />
          </label>
          <h4>Accessibility</h4>
          <label className="field">
            Empty-state text
            <input value={c.emptyText} onChange={(e) => onChange({ ...c, emptyText: e.target.value })} />
          </label>
        </>
      )}
    </>
  );
}
