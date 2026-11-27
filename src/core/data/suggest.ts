import type { StudioDataSetSchema, StudioField, StudioRecord } from './types';

/**
 * Deterministic, transparent suggestions. No AI service, no hidden state: every suggestion names the rule that
 * produced it so the user can accept or reject it. Nothing is created automatically.
 */
export interface Suggestion {
  /** Stable id: `${ruleId}:${field}`. */
  id: string;
  ruleId: string;
  fields: string[];
  title: string;
  /** The rule, in words, shown to the user. */
  explanation: string;
  components: string[];
}

const MAX_CHOICES_FOR_FILTER = 12;

function s(ruleId: string, f: StudioField, title: string, explanation: string, components: string[]): Suggestion {
  return { id: `${ruleId}:${f.internalName}`, ruleId, fields: [f.internalName], title, explanation, components };
}

export function suggest(schema: StudioDataSetSchema, includedFields: readonly string[], samples?: StudioRecord[]): Suggestion[] {
  const out: Suggestion[] = [];
  const fields = schema.fields.filter((f) => includedFields.includes(f.internalName));
  const hasNumber = fields.some((f) => f.type === 'number' || f.type === 'currency' || f.type === 'counter');
  const hasDate = fields.some((f) => f.type === 'date' || f.type === 'datetime');

  for (const f of fields) {
    switch (f.type) {
      case 'choice':
      case 'multi-choice': {
        const n = f.metadata?.choices?.length ?? 0;
        if (n > 0 && n <= MAX_CHOICES_FOR_FILTER) {
          out.push(s('choice-small', f, `${f.displayName}: filter, badge and distribution`, `${f.displayName} is a ${f.type === 'choice' ? 'Choice' : 'Multiple choice'} field with ${n} configured value${n === 1 ? '' : 's'} (12 or fewer). Suggested: a ${f.displayName} filter, a status badge and a distribution chart.`, ['filter', 'status-badge', 'distribution-chart', 'group-by']));
        } else if (n > MAX_CHOICES_FOR_FILTER) {
          out.push(s('choice-large', f, `${f.displayName}: search or group`, `${f.displayName} has ${n} choices (more than 12), so a filter list would be long. Suggested: a text search or a grouped table.`, ['search', 'group-by']));
        }
        break;
      }
      case 'boolean':
        out.push(s('boolean', f, `${f.displayName}: completion and Yes/No filter`, `${f.displayName} is a Yes/No field. Suggested: a completion KPI (share of Yes), a Yes/No filter and a progress ratio.`, ['kpi', 'filter', 'progress']));
        break;
      case 'date':
      case 'datetime':
        out.push(s('date', f, `${f.displayName}: timeline, overdue and range filter`, `${f.displayName} is a ${f.type === 'date' ? 'date' : 'date and time'} field. Suggested: a timeline, an overdue count, a date-range filter and a recently-changed table.`, ['timeline', 'overdue-kpi', 'date-range-filter', 'table']));
        break;
      case 'number':
      case 'currency':
      case 'counter':
        if (f.type !== 'counter' || !f.unique) {
          out.push(s('number', f, `${f.displayName}: totals and KPI`, `${f.displayName} is a ${f.type} field. Suggested: sum, average, minimum and maximum KPIs${hasDate ? ' and a line chart over time' : ''}${fields.some((x) => x.type === 'choice') ? ' and a bar chart by category' : ''}.`, ['kpi', ...(hasDate ? ['line-chart'] : []), ...(fields.some((x) => x.type === 'choice') ? ['bar-chart'] : [])]));
        }
        break;
      case 'person':
      case 'multi-person':
        out.push(s('person', f, `${f.displayName}: group and filter by person`, `${f.displayName} is a person field. Suggested: group by person, a person filter and a display-name column. Only display names are kept; e-mail addresses and logins are not stored.`, ['group-by', 'filter', 'table-column']));
        break;
      case 'text': {
        const distinctLikely = f.unique === true || (samples && samples.length >= 5 && new Set(samples.map((r) => String(r.values[f.internalName] ?? ''))).size === samples.length);
        out.push(s('text', f, `${f.displayName}: search and details`, `${f.displayName} is a text field. Suggested: a search box and a details table${distinctLikely ? ', and a label selector because its values look unique' : ''}.`, ['search', 'table', ...(distinctLikely ? ['label-selector'] : [])]));
        break;
      }
      default:
        break;
    }
  }
  if (hasNumber && fields.some((f) => f.type === 'choice')) {
    // a combined rule is shown once, referencing the first choice and number fields
    const c = fields.find((f) => f.type === 'choice') as StudioField;
    const n = fields.find((f) => f.type === 'number' || f.type === 'currency') as StudioField | undefined;
    if (n) out.push({ id: `sum-by-choice:${n.internalName}:${c.internalName}`, ruleId: 'sum-by-choice', fields: [n.internalName, c.internalName], title: `${n.displayName} by ${c.displayName}`, explanation: `A number field (${n.displayName}) and a choice field (${c.displayName}) are both included. Suggested: a bar chart of the sum of ${n.displayName} per ${c.displayName}.`, components: ['bar-chart'] });
  }
  return out;
}
