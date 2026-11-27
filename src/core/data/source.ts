import { defaultInclude } from '../sharepoint/native';
import { maskId } from '../sharepoint/mask';
import type { DataSource, DisplayType, FieldSetting, StudioDataSetSchema, StudioField, StudioFieldType } from './types';

/** Default per-field choices: system, hidden, unsupported and attachment fields are excluded until the user opts in. */
export function defaultFieldSettings(schema: StudioDataSetSchema): Record<string, FieldSetting> {
  const out: Record<string, FieldSetting> = Object.create(null) as Record<string, FieldSetting>;
  for (const f of schema.fields) out[f.internalName] = { include: defaultInclude(f) };
  return { ...out };
}

export function createDataSource(input: {
  id: string;
  schema: StudioDataSetSchema;
  connector: DataSource['connection']['connector'];
  profileAlias: string;
  siteAlias: string;
  listTitle: string;
  listServerRelativeUrl?: string;
  listId?: string;
}): DataSource {
  return {
    id: input.id,
    displayName: input.listTitle,
    kind: 'sharepoint-list',
    connection: {
      connector: input.connector,
      profileAlias: input.profileAlias,
      siteAlias: input.siteAlias,
      listTitle: input.listTitle,
      ...(input.listServerRelativeUrl ? { listServerRelativeUrl: input.listServerRelativeUrl } : {}),
      ...(input.listId ? { listIdMasked: maskId(input.listId) } : {}),
    },
    schema: input.schema,
    fieldSettings: defaultFieldSettings(input.schema),
    acceptedSuggestionIds: [],
    rejectedSuggestionIds: [],
  };
}

export function includedFields(source: DataSource, showSystem = false): string[] {
  return source.schema.fields.filter((f) => (source.fieldSettings[f.internalName]?.include ?? false) && (showSystem || !f.system)).map((f) => f.internalName);
}

/** Display types that make sense for a Studio field type. Overrides never change the source column. */
export function allowedDisplayTypes(type: StudioFieldType): DisplayType[] {
  switch (type) {
    case 'number':
    case 'currency':
    case 'counter':
      return ['default', 'percentage', 'duration'];
    case 'text':
      return ['default', 'category', 'status'];
    case 'choice':
      return ['default', 'status-badge', 'category'];
    case 'datetime':
      return ['default', 'date'];
    case 'url':
      return ['default', 'image-link'];
    default:
      return ['default'];
  }
}

export function fieldByName(source: DataSource, name: string): StudioField | undefined {
  return source.schema.fields.find((f) => f.internalName === name);
}

/** Immutable update of one field's setting. Unknown fields and disallowed display types are ignored. */
export function updateFieldSetting(source: DataSource, name: string, patch: Partial<FieldSetting>): DataSource {
  const f = fieldByName(source, name);
  if (!f) return source;
  const current = source.fieldSettings[name] ?? { include: false };
  const displayType = patch.displayType === undefined ? current.displayType : allowedDisplayTypes(f.type).includes(patch.displayType) ? patch.displayType : current.displayType;
  const next: FieldSetting = { include: patch.include ?? current.include, ...(displayType && displayType !== 'default' ? { displayType } : {}) };
  return { ...source, fieldSettings: { ...source.fieldSettings, [name]: next } };
}
