import { readFileSync } from 'node:fs';
import type { StudioDataSetSchema, StudioField, StudioFieldType } from '../src/core/data/types';

/** Synthetic, shape-faithful List LiveData result (see tests/fixtures/livedata-list/README.md). No tenant data. */
export const LIST_FX = JSON.parse(readFileSync('tests/fixtures/livedata-list/valid.json', 'utf8')) as { key: string; result: { spItemUrl: string; format: string; content: string } };
export const LIST_CONTENT = JSON.parse(LIST_FX.result.content) as { headers: string[]; rows: string[][] };
export const LIST_KEY = LIST_FX.key;

export function withContent(c: unknown): Record<string, unknown> {
  return { ...LIST_FX.result, content: typeof c === 'string' ? c : JSON.stringify(c) };
}

export function field(internalName: string, type: StudioFieldType, extra: Partial<StudioField> = {}): StudioField {
  return {
    id: internalName,
    internalName,
    displayName: internalName.replace(/^Synthetic/, ''),
    type,
    nullable: true,
    required: false,
    readOnly: false,
    hidden: false,
    multiple: false,
    source: { provider: 'sharepoint-list', nativeType: type },
    system: false,
    confidence: 'native-schema',
    warnings: [],
    ...extra,
  } as StudioField;
}

export function listSchema(fields: StudioField[]): StudioDataSetSchema {
  return { id: 'ds-live', displayName: 'Synthetic list', sourceKind: 'sharepoint-list', fields, refreshedAt: '2026-11-29T00:00:00.000Z' };
}

/** Schema for the synthetic fixture: Title (text), SyntheticCol12 (choice, the "status"), Created (datetime), ID (counter), Author (person, system). */
export const LIST_SCHEMA = listSchema([
  field('Title', 'text'),
  field('SyntheticCol12', 'choice'),
  field('Created', 'datetime', { system: true }),
  field('ID', 'counter', { system: true }),
  field('Author', 'person', { system: true }),
  field('SyntheticCol13', 'number'),
]);
