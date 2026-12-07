import { flattenComponents, newId, type Component } from '../project';
import type { DataChartComponent, DataComponent, DataKpiComponent } from './binding';
import { draftChart, draftKpi, draftTable } from './drafts';
import { regionalOf, type DataSource, type StudioField } from './types';
import type { DataContext } from './viewModel';

/**
 * Type-aware chart recommendations, the "SharePoint List Dashboard" template and the data source status summary.
 * Built from the schema and the author's column selection only: never from rows.
 */
const NUMBER = ['number', 'currency'];
const DATES = ['date', 'datetime'];
const MAX_CHOICES_FOR_DOUGHNUT = 6;

export interface ChartRecommendation {
  id: string;
  title: string;
  why: string;
  chart: DataChartComponent;
}

function usable(source: DataSource, selected?: string[]): StudioField[] {
  const want = selected ? new Set(selected) : null;
  return source.schema.fields.filter((f) => !f.system && !f.hidden && source.fieldSettings[f.internalName]?.include === true && (!want || want.has(f.internalName)));
}

function chartOf(source: DataSource, caption: string, chart: DataChartComponent['chart']): DataChartComponent {
  const base = draftChart(source, []);
  const fields = [chart.groupBy, ...(chart.agg !== 'count' && chart.valueField ? [chart.valueField] : [])];
  return { ...base, caption, chart, binding: { ...base.binding, fields } };
}

/** At most one recommendation per rule, in a stable order: categories, time, people, amounts. */
export function chartRecommendations(source: DataSource, selected?: string[]): ChartRecommendation[] {
  const fs = usable(source, selected);
  const out: ChartRecommendation[] = [];
  const choice = fs.find((f) => f.type === 'choice');
  const date = fs.find((f) => DATES.includes(f.type));
  const person = fs.find((f) => f.type === 'person');
  const amount = fs.find((f) => NUMBER.includes(f.type));
  const boolean = fs.find((f) => f.type === 'boolean');
  if (choice) {
    const n = choice.metadata?.choices?.length ?? 0;
    const kind = n > 0 && n <= MAX_CHOICES_FOR_DOUGHNUT ? 'doughnut' : 'bar';
    out.push({ id: `count-by-choice:${choice.internalName}`, title: `Rows by ${choice.displayName}`, why: `${choice.displayName} is a choice column${n ? ` with ${n} values` : ''}: a ${kind === 'doughnut' ? 'doughnut chart shows the share of each value' : 'bar chart compares the values'}.`, chart: chartOf(source, `Rows by ${choice.displayName}`, { kind, groupBy: choice.internalName, agg: 'count' }) });
  }
  if (date) out.push({ id: `count-by-month:${date.internalName}`, title: `Rows per month (${date.displayName})`, why: `${date.displayName} is a ${date.type === 'date' ? 'date' : 'date-time'} column: a line chart by month shows the trend.`, chart: chartOf(source, `Rows per month (${date.displayName})`, { kind: 'line', groupBy: date.internalName, agg: 'count', bucket: 'month' }) });
  if (person) out.push({ id: `count-by-person:${person.internalName}`, title: `Rows by ${person.displayName}`, why: `${person.displayName} is a person column: a bar chart shows the workload per person (display names only).`, chart: chartOf(source, `Rows by ${person.displayName}`, { kind: 'bar', groupBy: person.internalName, agg: 'count' }) });
  if (amount && choice) out.push({ id: `sum-by-choice:${amount.internalName}:${choice.internalName}`, title: `${amount.displayName} by ${choice.displayName}`, why: `${amount.displayName} is a number column and ${choice.displayName} a category: a bar chart of the sum per category.`, chart: chartOf(source, `${amount.displayName} by ${choice.displayName}`, { kind: 'bar', groupBy: choice.internalName, agg: 'sum', valueField: amount.internalName }) });
  if (amount && date) out.push({ id: `sum-by-month:${amount.internalName}:${date.internalName}`, title: `${amount.displayName} per month`, why: `A number and a date column: a line chart of the monthly sum.`, chart: chartOf(source, `${amount.displayName} per month`, { kind: 'line', groupBy: date.internalName, agg: 'sum', valueField: amount.internalName, bucket: 'month' }) });
  if (boolean) out.push({ id: `count-by-boolean:${boolean.internalName}`, title: `Rows by ${boolean.displayName}`, why: `${boolean.displayName} is a Yes/No column: a doughnut chart shows the share of Yes and No.`, chart: chartOf(source, `Rows by ${boolean.displayName}`, { kind: 'doughnut', groupBy: boolean.internalName, agg: 'count' }) });
  return out;
}

/**
 * "SharePoint List Dashboard": a heading, a row count KPI, a total KPI for the first number column, up to two
 * recommended charts and a table of the selected columns. Every data component starts in design preview: nothing is
 * exported until the author chooses Snapshot (with confirmation) or Live SharePoint List.
 */
export function listDashboardTemplate(source: DataSource, selected?: string[]): Component[] {
  const fs = usable(source, selected);
  const names = fs.map((f) => f.internalName);
  const out: Component[] = [{ id: newId(), type: 'heading', level: 2, text: `${source.displayName} dashboard` }];
  const count: DataKpiComponent = { ...draftKpi(source, []), label: 'Rows' };
  out.push(count);
  const amount = fs.find((f) => NUMBER.includes(f.type));
  if (amount) out.push(draftKpi(source, [amount.internalName]));
  for (const r of chartRecommendations(source, selected).slice(0, 2)) out.push({ ...r.chart, id: newId() });
  if (names.length) out.push({ ...draftTable(source, names), caption: `${source.displayName}: items` });
  return out;
}

export interface SourceStatus {
  id: string;
  name: string;
  schema: string;
  /** v0.8 (D-052): paused = Edge paused the extension worker; needs-relink = the lists are loaded but the saved list was not found or is ambiguous. */
  connection: 'connected' | 'not-connected' | 'paused' | 'needs-relink';
  /** v0.8 (TP-004): the one thing to do next for this source. */
  nextStep: SourceNextStep;
  preview: 'loaded' | 'expired' | 'none';
  previewRows: number;
  live: 'not-configured' | 'configured' | 'acknowledgement-needed';
  regional: 'none' | 'set';
  components: { live: number; snapshot: number; preview: number };
  problems: string[];
}

export type SourceNextStep = 'connect' | 'reconnect-code' | 'relink' | 'read-preview' | 'confirm-snapshot' | 'none';

/** Connection facts the editor knows and the data context does not (memory only). */
export interface SourceConnectionFacts {
  /** The Edge extension worker is paused (the session itself is still alive). */
  paused?: boolean;
  /** Sources whose saved list is missing or ambiguous on the connected site. */
  needsRelink?: readonly string[];
}

/** One line of facts per data source for the status panel. Counts only, never values. */
export function sourceStatus(sources: DataSource[], components: readonly Component[], ctx: DataContext, facts: SourceConnectionFacts = {}): SourceStatus[] {
  const all = flattenComponents(components);
  return sources.map((s) => {
    const used = all.filter((c): c is DataComponent & Component => 'binding' in c && typeof (c as { binding?: { dataSourceId?: unknown } }).binding?.dataSourceId === 'string' && (c as DataComponent).binding.dataSourceId === s.id && ['dataTable', 'dataKpi', 'dataCards', 'dataChart'].includes(c.type));
    const p = ctx.previews[s.id];
    const included = s.schema.fields.filter((f) => s.fieldSettings[f.internalName]?.include === true).length;
    const comps = { live: used.filter((c) => c.binding.mode === 'live').length, snapshot: used.filter((c) => c.binding.mode === 'snapshot').length, preview: used.filter((c) => c.binding.mode === 'design-preview').length };
    const problems: string[] = [];
    if (comps.preview > 0) problems.push(`${comps.preview} component${comps.preview === 1 ? '' : 's'} in design preview block export.`);
    if (comps.live > 0 && !s.live) problems.push('Live components need the List LiveData source settings.');
    if (comps.live > 0 && s.live && !s.live.acknowledgedExperimental) problems.push('Acknowledge the List LiveData statement before exporting.');
    if (comps.snapshot > 0 && used.some((c) => c.binding.mode === 'snapshot' && !c.binding.snapshot)) problems.push('A snapshot component has no confirmed snapshot yet.');
    if (included === 0) problems.push('No column is selected for reading.');
    const isConnected = ctx.connected.includes(s.id);
    const connection: SourceStatus['connection'] = facts.needsRelink?.includes(s.id) ? 'needs-relink' : isConnected ? (facts.paused ? 'paused' : 'connected') : 'not-connected';
    const preview: SourceStatus['preview'] = p === 'expired' ? 'expired' : p ? 'loaded' : 'none';
    const missingSnapshot = used.some((c) => c.binding.mode === 'snapshot' && !c.binding.snapshot);
    const wantsRows = comps.preview > 0 || missingSnapshot;
    const nextStep: SourceNextStep =
      connection === 'needs-relink'
        ? 'relink'
        : connection === 'paused'
          ? 'reconnect-code'
          : wantsRows && preview !== 'loaded'
            ? connection === 'connected'
              ? 'read-preview'
              : 'connect'
            : missingSnapshot
              ? 'confirm-snapshot'
              : 'none';
    return {
      id: s.id,
      name: s.displayName,
      schema: `${s.schema.fields.length} column${s.schema.fields.length === 1 ? '' : 's'}, ${included} selected`,
      connection,
      nextStep,
      preview,
      previewRows: typeof p === 'object' ? p.rows.length : 0,
      live: !s.live ? 'not-configured' : s.live.acknowledgedExperimental ? 'configured' : 'acknowledgement-needed',
      regional: regionalOf(s) ? 'set' : 'none',
      components: comps,
      problems,
    };
  });
}
