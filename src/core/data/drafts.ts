import { AGG_FNS, MAX_CARDS, MAX_COMPONENT_ROWS, type DataBinding, type DataCardsComponent, type DataChartComponent, type DataComponent, type DataKpiComponent, type DataTableComponent } from './binding';
import { newId, type Project } from '../project';
import type { Suggestion } from './suggest';
import type { DataSource, StudioField } from './types';

/**
 * Starting points for data components, built from the schema and the user's current field selection. Nothing here
 * touches rows. A draft is only ever added to the page by an explicit "Add to page".
 */
export type DraftKind = 'dataTable' | 'dataKpi' | 'dataCards' | 'dataChart';

const MAX_DEFAULT_COLUMNS = 8;
const TEXTISH = ['text', 'long-text', 'unknown'];
const NUMERIC = ['number', 'currency', 'counter'];
const DATES = ['date', 'datetime'];

const first = (fs: StudioField[], pred: (f: StudioField) => boolean) => fs.find(pred);

function binding(source: DataSource, fields: string[]): DataBinding {
  return { dataSourceId: source.id, fields, filters: [], sorts: [], mode: 'design-preview' };
}

/** Selected fields that exist in the schema, in schema order. */
function selectedFields(source: DataSource, selected: string[]): StudioField[] {
  const want = new Set(selected);
  return source.schema.fields.filter((f) => want.has(f.internalName) && f.type !== 'attachments');
}

export function draftTable(source: DataSource, selected: string[]): DataTableComponent {
  const fs = selectedFields(source, selected).slice(0, MAX_DEFAULT_COLUMNS);
  return { id: newId(), type: 'dataTable', caption: source.displayName, showHeader: true, density: 'comfortable', striped: false, maxRows: MAX_COMPONENT_ROWS, emptyText: 'No rows to show.', binding: binding(source, fs.map((f) => f.internalName)) };
}

export function draftKpi(source: DataSource, selected: string[]): DataKpiComponent {
  const fs = selectedFields(source, selected);
  const numeric = first(fs, (f) => NUMERIC.includes(f.type));
  return numeric
    ? { id: newId(), type: 'dataKpi', label: `${numeric.displayName} (total)`, calc: { fn: 'sum', field: numeric.internalName }, prefix: '', suffix: '', emptyText: 'No value', binding: binding(source, [numeric.internalName]) }
    : { id: newId(), type: 'dataKpi', label: 'Rows', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: 'No value', binding: binding(source, []) };
}

export function draftCards(source: DataSource, selected: string[]): DataCardsComponent {
  const fs = selectedFields(source, selected);
  const title = first(fs, (f) => f.type === 'text') ?? first(fs, (f) => TEXTISH.includes(f.type)) ?? fs[0];
  const status = first(fs, (f) => f.type === 'choice');
  const person = first(fs, (f) => f.type === 'person' || f.type === 'lookup');
  const body = first(fs, (f) => f.type === 'long-text' && f !== title);
  const subtitle = first(fs, (f) => f !== title && f !== status && f !== person && f !== body && (f.type === 'text' || DATES.includes(f.type)));
  const used = [title, subtitle, body, status, person].filter((f): f is StudioField => !!f);
  return {
    id: newId(),
    type: 'dataCards',
    caption: source.displayName,
    ...(title ? { titleField: title.internalName } : {}),
    ...(subtitle ? { subtitleField: subtitle.internalName } : {}),
    ...(body ? { bodyField: body.internalName } : {}),
    ...(status ? { statusField: status.internalName } : {}),
    ...(person ? { metaField: person.internalName } : {}),
    columns: 3,
    density: 'comfortable',
    statusAccent: true,
    maxCards: MAX_CARDS,
    emptyText: 'No items to show.',
    binding: binding(source, used.map((f) => f.internalName)),
  };
}

/** A bar chart counting rows per category: the first choice column, else the first text-like or date column. */
export function draftChart(source: DataSource, selected: string[]): DataChartComponent {
  const fs = selectedFields(source, selected);
  const group = first(fs, (f) => f.type === 'choice') ?? first(fs, (f) => ['text', 'person', 'lookup', 'boolean'].includes(f.type)) ?? first(fs, (f) => DATES.includes(f.type)) ?? fs[0];
  const groupBy = group?.internalName ?? '';
  return { id: newId(), type: 'dataChart', caption: group ? `Rows by ${group.displayName}` : source.displayName, chart: { kind: 'bar', groupBy, agg: 'count' }, showTable: true, emptyText: 'No data to chart.', binding: binding(source, groupBy ? [groupBy] : []) };
}

export function draftFor(kind: DraftKind, source: DataSource, selected: string[]): DataComponent {
  return kind === 'dataTable' ? draftTable(source, selected) : kind === 'dataKpi' ? draftKpi(source, selected) : kind === 'dataChart' ? draftChart(source, selected) : draftCards(source, selected);
}

/**
 * A suggestion becomes a draft only for components that exist (table, KPI, cards, chart). Filters and timelines are
 * not available yet, so those suggestions have no draft and are shown as such.
 */
export function draftFromSuggestion(s: Suggestion, source: DataSource): DataComponent | null {
  const f = source.schema.fields.find((x) => x.internalName === s.fields[0]);
  if (!f) return null;
  const rest = source.schema.fields.filter((x) => !x.system && !x.hidden && x.type !== 'attachments').map((x) => x.internalName);
  switch (s.ruleId) {
    case 'choice-small': {
      const value = f.metadata?.choices?.[0];
      if (value === undefined) return null;
      const k = draftKpi(source, []);
      return { ...k, label: `${f.displayName}: ${value}`, binding: { ...k.binding, fields: [f.internalName], filters: [{ field: f.internalName, op: f.type === 'multi-choice' ? 'includes' : 'equals', value }] } };
    }
    case 'boolean': {
      const k = draftKpi(source, []);
      return { ...k, label: `${f.displayName}: Yes`, binding: { ...k.binding, fields: [f.internalName], filters: [{ field: f.internalName, op: 'equals', value: true }] } };
    }
    case 'number': {
      const k = draftKpi(source, [f.internalName]);
      return k;
    }
    case 'date': {
      const t = draftTable(source, [...rest.filter((n) => n !== f.internalName).slice(0, 4), f.internalName]);
      return { ...t, caption: `Recently ${f.displayName.toLowerCase()}`, binding: { ...t.binding, sorts: [{ field: f.internalName, direction: 'desc' }] } };
    }
    case 'person': {
      const c = draftCards(source, [f.internalName, ...rest.filter((n) => n !== f.internalName).slice(0, 4)]);
      return { ...c, caption: `${f.displayName} cards`, metaField: f.internalName, binding: { ...c.binding, fields: [...new Set([...c.binding.fields, f.internalName])] } };
    }
    case 'text': {
      const t = draftTable(source, [f.internalName, ...rest.filter((n) => n !== f.internalName).slice(0, 5)]);
      return { ...t, caption: `${f.displayName} details` };
    }
    case 'sum-by-choice': {
      // fields: [number, choice]
      const g = source.schema.fields.find((x) => x.internalName === s.fields[1]);
      if (!g) return null;
      const c = draftChart(source, [g.internalName]);
      return { ...c, caption: `${f.displayName} by ${g.displayName}`, chart: { kind: 'bar', groupBy: g.internalName, agg: 'sum', valueField: f.internalName }, binding: { ...c.binding, fields: [g.internalName, f.internalName] } };
    }
    default:
      return null;
  }
}

/** A throwaway project that holds one draft, used only to render the wizard preview. */
export function previewProject(draft: DataComponent, dataSources: DataSource[]): Project {
  return { schemaVersion: 1, name: 'draft', page: { title: 'Preview', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources, components: [draft] } };
}

export const KPI_FNS = AGG_FNS;
