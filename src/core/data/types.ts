import { z } from 'zod';
import { FORBIDDEN_KEYS, INTERNAL_NAME_RE } from './names';

/**
 * Provider-neutral data model (M1). SharePoint, Excel and CSV all normalise into these types.
 * Design-time only: nothing here is ever emitted into exported HTML.
 */
export const STUDIO_FIELD_TYPES = [
  'text',
  'long-text',
  'number',
  'currency',
  'boolean',
  'date',
  'datetime',
  'choice',
  'multi-choice',
  'person',
  'multi-person',
  'lookup',
  'multi-lookup',
  'url',
  'image',
  'counter',
  'location',
  'taxonomy',
  'attachments',
  'json',
  'unknown',
] as const;
export const StudioFieldTypeSchema = z.enum(STUDIO_FIELD_TYPES);
export type StudioFieldType = z.infer<typeof StudioFieldTypeSchema>;

/** Display-only overrides chosen in Studio. They are never written back to the source. */
export const DISPLAY_TYPES = ['default', 'percentage', 'duration', 'category', 'status', 'date', 'image-link', 'status-badge'] as const;
export const DisplayTypeSchema = z.enum(DISPLAY_TYPES);
export type DisplayType = z.infer<typeof DisplayTypeSchema>;

export { FORBIDDEN_KEYS, INTERNAL_NAME_RE };
export const InternalNameSchema = z
  .string()
  .regex(INTERNAL_NAME_RE, 'Internal names use letters, digits, _ . $ - and must not start with a digit.')
  .refine((n) => !FORBIDDEN_KEYS.has(n), 'Reserved name.');

export const StudioSchemaWarningSchema = z.object({ code: z.string().max(60), message: z.string().max(300) });
export type StudioSchemaWarning = z.infer<typeof StudioSchemaWarningSchema>;

const nativeValue = z.union([z.string().max(300), z.number(), z.boolean(), z.null()]);

export const StudioFieldSchema = z.object({
  id: z.string().max(128),
  internalName: InternalNameSchema,
  displayName: z.string().max(255),
  type: StudioFieldTypeSchema,
  nullable: z.boolean(),
  required: z.boolean(),
  readOnly: z.boolean(),
  hidden: z.boolean(),
  indexed: z.boolean().optional(),
  unique: z.boolean().optional(),
  multiple: z.boolean(),
  source: z.object({
    provider: z.enum(['sharepoint-list', 'excel', 'csv']),
    nativeType: z.string().max(80),
    /** Small, flat, non-sensitive facts only (never raw schema XML). */
    nativeSchema: z.record(z.string().max(60), nativeValue).refine((o) => Object.keys(o).length <= 20 && Object.keys(o).every((k) => !FORBIDDEN_KEYS.has(k)), 'Too many or reserved keys.').optional(),
  }),
  metadata: z
    .object({
      choices: z.array(z.string().max(255)).max(500).optional(),
      currencyLocale: z.string().max(40).optional(),
      decimals: z.number().int().min(0).max(20).optional(),
      dateOnly: z.boolean().optional(),
      lookupListIdMasked: z.string().max(40).optional(),
      lookupField: z.string().max(128).optional(),
      personSelectionMode: z.string().max(40).optional(),
      taxonomyTermSetMasked: z.string().max(40).optional(),
      maxLength: z.number().int().min(0).max(1_000_000).optional(),
      format: z.string().max(60).optional(),
      richText: z.boolean().optional(),
    })
    .optional(),
  /** True for fields SharePoint maintains itself (compliance, moderation, file-system internals ...). */
  system: z.boolean().default(false),
  confidence: z.enum(['native-schema', 'inferred', 'user-overridden', 'unknown']),
  warnings: z.array(StudioSchemaWarningSchema).max(20),
});
export type StudioField = z.infer<typeof StudioFieldSchema>;

export const StudioDataSetSchemaSchema = z.object({
  id: z.string().max(128),
  displayName: z.string().max(255),
  sourceKind: z.enum(['sharepoint-list', 'excel', 'csv']),
  fields: z.array(StudioFieldSchema).max(500),
  keyField: InternalNameSchema.optional(),
  itemCountApprox: z.number().int().min(0).optional(),
  connectionAlias: z.string().max(60).optional(),
  refreshedAt: z.string().max(40),
});
export type StudioDataSetSchema = z.infer<typeof StudioDataSetSchemaSchema>;

/** Values are display-oriented and inert: strings are plain text, never HTML or links to follow. */
export type StudioValue = string | number | boolean | null | string[];
export interface StudioRecord {
  id: string;
  values: Record<string, StudioValue>;
}

export const FieldSettingSchema = z.object({
  include: z.boolean(),
  /** Studio display type chosen by the user; never written to SharePoint. */
  displayType: DisplayTypeSchema.optional(),
});
export type FieldSetting = z.infer<typeof FieldSettingSchema>;

/** What a project stores for a data source: the schema and the user's choices, never sample rows. */
/**
 * EXPERIMENTAL regional interpretation profile for List LiveData strings (L2-TYPES). Facts come from the SharePoint
 * site's regional settings (REST RegionalSettings and RegionalSettings/TimeZone) or are entered by the author, and each
 * fact names its evidence. Configuration only: never example values, rows or user identity.
 */
const SEP = z.string().min(1).max(3);
export const RegionalProfileSchema = z.object({
  v: z.literal(1),
  /**
   * Where the facts came from: discovered through the Browser Bridge (REGIONAL_SETTINGS / TIME_ZONE), pasted SharePoint
   * responses (Advanced/Offline), or entered by hand. A discovered profile replaces a pasted or entered one.
   */
  origin: z.enum(['sharepoint-web-regional-settings', 'sharepoint-pasted-response', 'author-entered']),
  retrievedAt: z.string().max(40).optional(),
  localeId: z.number().int().min(0).max(100000).optional(),
  dateOrder: z.enum(['dmy', 'mdy', 'ymd', 'unknown']),
  dateSeparator: SEP.optional(),
  timeSeparator: SEP.optional(),
  time24: z.boolean().optional(),
  decimalSeparator: SEP.optional(),
  thousandSeparator: SEP.optional(),
  digitGrouping: z.string().max(20).optional(),
  negativeSign: SEP.optional(),
  /**
   * The SITE's time zone as SharePoint describes it. Metadata only: it does NOT say in which zone LiveData renders
   * date-times, so it is never used to convert a time (see liveDataTimeZoneSemantics).
   */
  siteTimeZoneMetadata: z.object({ id: z.number().int().optional(), description: z.string().max(120).optional(), bias: z.number().int().optional(), standardBias: z.number().int().optional(), daylightBias: z.number().int().optional() }).optional(),
  /** In which zone LiveData date-time strings are expressed: UNKNOWN until specifically tested. */
  liveDataTimeZoneSemantics: z.literal('unknown').default('unknown'),
  booleanLabels: z.object({ true: z.array(z.string().min(1).max(20)).max(4), false: z.array(z.string().min(1).max(20)).max(4) }).optional(),
  evidence: z.record(z.string().max(40), z.string().max(300)).default({}),
});
export type RegionalProfile = z.infer<typeof RegionalProfileSchema>;

export const DataSourceSchema = z.object({
  id: z.string().min(1).max(64).regex(/^[A-Za-z0-9_-]+$/),
  displayName: z.string().max(255),
  kind: z.literal('sharepoint-list'),
  /** Alias only: never a UPN, token or tenant host. */
  connection: z.object({
    connector: z.enum(['browser-bridge', 'm365-cli', 'schema-import']),
    profileAlias: z.string().max(60),
    siteAlias: z.string().max(80),
    listTitle: z.string().max(255),
    /** Server-relative path or masked id needed to reconnect. Treated as tenant-sensitive. */
    listServerRelativeUrl: z.string().max(500).optional(),
    listIdMasked: z.string().max(40).optional(),
  }),
  schema: StudioDataSetSchemaSchema,
  fieldSettings: z.record(InternalNameSchema, FieldSettingSchema),
  /**
   * EXPERIMENTAL SharePoint List LiveData configuration (observed contract observed-2026-11-list-r1). The web URL and
   * list id are tenant-sensitive: they are written into the exported manifest and the project file (Studio warns
   * before saving), and are masked in diagnostics.
   */
  live: z
    .object({
      kind: z.literal('sharepoint-list-livedata'),
      webUrl: z.string().max(400).regex(/^https:\/\/[a-z0-9-]+\.sharepoint\.com\/(?:sites|teams)\/[A-Za-z0-9_.~%-]+(?:\/[A-Za-z0-9_.~%-]+){0,4}$/i, 'Use the https address of the SharePoint site (https://tenant.sharepoint.com/sites/name).'),
      listId: z.string().regex(/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i, 'The list id is a GUID.'),
      acknowledgedExperimental: z.boolean().default(false),
      lastValidatedAt: z.string().max(40).optional(),
      /** Legacy location (2026-11-30 morning builds): read through regionalOf(), never written any more. */
      regional: RegionalProfileSchema.optional(),
    })
    .optional(),
  /** Site regional interpretation profile (configuration; discovered with the schema through the Browser Bridge). */
  regional: RegionalProfileSchema.optional(),
  acceptedSuggestionIds: z.array(z.string().max(120)).max(100).default([]),
  rejectedSuggestionIds: z.array(z.string().max(120)).max(100).default([]),
});
export type DataSource = z.infer<typeof DataSourceSchema>;

export const MAX_DATA_SOURCES = 10;
export const MAX_PREVIEW_ROWS = 50;
export const DEFAULT_PREVIEW_ROWS = 25;

/** The data source's regional profile: the current location first, then the legacy one inside `live`. */
export function regionalOf(s: Pick<DataSource, 'regional' | 'live'> | undefined): RegionalProfile | undefined {
  return s?.regional ?? s?.live?.regional;
}
