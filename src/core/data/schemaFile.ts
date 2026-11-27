import { z } from 'zod';
import { FieldSettingSchema, FORBIDDEN_KEYS, InternalNameSchema, StudioDataSetSchemaSchema, type DataSource } from './types';
import { maskId } from '../sharepoint/mask';

/**
 * Portable schema file (`.sphs-schema.json`). Contains the normalized fields, native type names, choices,
 * inclusion settings and Studio type overrides. NEVER sample rows, credentials, UPNs, tokens or sharing links.
 */
export const SCHEMA_FILE_FORMAT = 'sphs-schema';
export const SCHEMA_FILE_VERSION = 1;
export const MAX_SCHEMA_FILE_BYTES = 1_000_000;

export const SchemaFileSchema = z.object({
  format: z.literal(SCHEMA_FILE_FORMAT),
  formatVersion: z.literal(SCHEMA_FILE_VERSION),
  provider: z.literal('sharepoint-list'),
  sourceAlias: z.string().max(80),
  listTitle: z.string().max(255),
  /** Masked by default; the real id is only kept if the author chooses to (and is then warned). */
  listId: z.string().max(80).optional(),
  schema: StudioDataSetSchemaSchema,
  fieldSettings: z.record(InternalNameSchema, FieldSettingSchema),
  createdAt: z.string().max(40),
});
export type SchemaFile = z.infer<typeof SchemaFileSchema>;

export type SchemaFileResult = { ok: true; file: SchemaFile; warnings: string[] } | { ok: false; error: string };

const EXECUTABLE = /<\s*script|javascript:|vbscript:|data:text\/html|<[^>]*\bon[a-z]+\s*=|<\s*iframe/i;
const SENSITIVE = /eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.|bearer\s+[A-Za-z0-9._~+/-]{12,}|access_token|refresh_token|client_secret|[?&](?:sig|sv|se)=|:[a-z]:\/[rsw]\/|authorization:/i;
const EMAIL = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/;

function scan(value: unknown, path: string, issues: string[], depth = 0): void {
  if (depth > 12) {
    issues.push(`${path}: nested too deeply`);
    return;
  }
  if (typeof value === 'string') {
    if (EXECUTABLE.test(value)) issues.push(`${path}: contains executable-looking content`);
    else if (SENSITIVE.test(value)) issues.push(`${path}: contains a token, signature or sharing-link shape`);
    else if (EMAIL.test(value)) issues.push(`${path}: contains an e-mail address`);
    return;
  }
  if (Array.isArray(value)) {
    value.forEach((v, i) => scan(v, `${path}[${i}]`, issues, depth + 1));
    return;
  }
  if (value && typeof value === 'object') {
    for (const k of Object.keys(value)) {
      if (FORBIDDEN_KEYS.has(k)) issues.push(`${path}: reserved key "${k}"`);
      scan((value as Record<string, unknown>)[k], `${path}.${k}`, issues, depth + 1);
    }
  }
}

/** Parse untrusted text. Rejects oversize input, prototype keys, executable or sensitive content and unknown versions. */
export function parseSchemaFile(text: string): SchemaFileResult {
  if (typeof text !== 'string' || text.length === 0) return { ok: false, error: 'The file is empty.' };
  if (text.length > MAX_SCHEMA_FILE_BYTES) return { ok: false, error: 'The schema file is too large (limit 1 MB).' };
  let json: unknown;
  try {
    json = JSON.parse(text);
  } catch {
    return { ok: false, error: 'The file is not valid JSON.' };
  }
  if (!json || typeof json !== 'object' || Array.isArray(json)) return { ok: false, error: 'The file is not a schema file.' };
  const v = (json as { formatVersion?: unknown; format?: unknown }).formatVersion;
  if ((json as { format?: unknown }).format !== SCHEMA_FILE_FORMAT) return { ok: false, error: 'This is not a Studio schema file (format must be "sphs-schema").' };
  if (typeof v === 'number' && v > SCHEMA_FILE_VERSION) return { ok: false, error: `This schema file uses version ${v}, which this Studio cannot read. Update Studio or re-export the schema.` };
  const issues: string[] = [];
  scan(json, '$', issues);
  if (issues.length) return { ok: false, error: `The schema file was rejected: ${issues.slice(0, 3).join('; ')}` };
  const parsed = SchemaFileSchema.safeParse(json);
  if (!parsed.success) return { ok: false, error: `The schema file is invalid: ${parsed.error.issues.slice(0, 3).map((i) => `${i.path.join('.')}: ${i.message}`).join('; ')}` };
  const warnings: string[] = [];
  if (parsed.data.listId && !/^ref-[0-9a-f]{8}$/.test(parsed.data.listId)) warnings.push('The file contains a real list identifier. Treat it as tenant-sensitive.');
  return { ok: true, file: parsed.data, warnings };
}

export function createSchemaFile(source: DataSource, opts: { keepListId?: boolean; listId?: string; now?: () => string } = {}): SchemaFile {
  return {
    format: SCHEMA_FILE_FORMAT,
    formatVersion: SCHEMA_FILE_VERSION,
    provider: 'sharepoint-list',
    sourceAlias: source.connection.siteAlias,
    listTitle: source.connection.listTitle,
    ...(opts.keepListId && opts.listId ? { listId: opts.listId } : { listId: maskId(opts.listId ?? source.schema.id) }),
    schema: source.schema,
    fieldSettings: source.fieldSettings,
    createdAt: (opts.now ?? (() => new Date().toISOString()))(),
  };
}

export function serializeSchemaFile(file: SchemaFile): string {
  return `${JSON.stringify(file, null, 2)}\n`;
}

/** Build a project data source from an imported schema file. */
export function dataSourceFromSchemaFile(file: SchemaFile, id: string): DataSource {
  return {
    id,
    displayName: file.listTitle,
    kind: 'sharepoint-list',
    connection: { connector: 'schema-import', profileAlias: 'schema file', siteAlias: file.sourceAlias, listTitle: file.listTitle, listIdMasked: /^ref-[0-9a-f]{8}$/.test(file.listId ?? '') ? file.listId : maskId(file.listId ?? file.schema.id) },
    schema: file.schema,
    fieldSettings: file.fieldSettings,
    acceptedSuggestionIds: [],
    rejectedSuggestionIds: [],
  };
}
