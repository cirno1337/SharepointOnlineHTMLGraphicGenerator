import { z } from 'zod';
import { FORBIDDEN_KEYS, StudioDataSetSchemaSchema, type StudioDataSetSchema, type StudioField, type StudioFieldType, type StudioRecord, type StudioSchemaWarning, type StudioValue } from '../data/types';
import { maskId } from './mask';

/**
 * Native SharePoint list schema as read from REST or the CLI. The reader is deliberately tolerant: property names
 * are not all verified against an official Field reference (see docs/research/sharepoint-list-discovery.md), so
 * unknown or missing properties are ignored and surfaced as warnings, never guessed.
 */
const bool = z.boolean().optional();
const str = z.string().max(2000).optional();
const choices = z.union([z.array(z.string().max(255)).max(1000), z.object({ results: z.array(z.string().max(255)).max(1000) })]).optional();

export const NativeFieldSchema = z.object({
  Id: str,
  InternalName: z.string().min(1).max(256),
  Title: z.string().max(512).default(''),
  TypeAsString: str,
  FieldTypeKind: z.number().int().optional(),
  Required: bool,
  ReadOnlyField: bool,
  Hidden: bool,
  Sealed: bool,
  Indexed: bool,
  EnforceUniqueValues: bool,
  FromBaseType: bool,
  MaxLength: z.number().int().optional(),
  Choices: choices,
  LookupList: str,
  LookupField: str,
  AllowMultipleValues: bool,
  CurrencyLocaleId: z.union([z.number(), z.string()]).optional(),
  DisplayFormat: z.union([z.number(), z.string()]).optional(),
  RichText: bool,
  TermSetId: str,
  /** Observed up to about 5.7 KB per field; longer values are truncated instead of failing the whole schema. */
  SchemaXml: z.string().transform((s) => s.slice(0, 20000)).optional(),
  /** Calculated columns report their result type as a FieldType number (observed: 2 = Text). */
  OutputType: z.union([z.number(), z.string()]).optional(),
  ShowAsPercentage: bool,
  ResultType: str,
  SelectionMode: z.union([z.number(), z.string()]).optional(),
});
export type NativeSharePointField = z.infer<typeof NativeFieldSchema>;

export const NativeListSchemaSchema = z.object({
  list: z.object({
    Id: z.string().max(80),
    Title: z.string().max(255),
    ItemCount: z.number().int().optional(),
    BaseTemplate: z.number().int().optional(),
    Hidden: bool,
    RootFolderServerRelativeUrl: str,
  }),
  fields: z.array(NativeFieldSchema).max(1000),
});
export type NativeSharePointListSchema = z.infer<typeof NativeListSchemaSchema>;

/** FieldType enumeration, verified against Microsoft Learn (Microsoft.SharePoint.Client.FieldType). */
export const FIELD_TYPE_KIND: Record<number, string> = {
  0: 'Invalid', 1: 'Integer', 2: 'Text', 3: 'Note', 4: 'DateTime', 5: 'Counter', 6: 'Choice', 7: 'Lookup', 8: 'Boolean', 9: 'Number', 10: 'Currency', 11: 'URL', 12: 'Computed', 13: 'Threading', 14: 'Guid', 15: 'MultiChoice', 16: 'GridChoice', 17: 'Calculated', 18: 'File', 19: 'Attachments', 20: 'User', 21: 'Recurrence', 22: 'CrossProjectLink', 23: 'ModStat', 24: 'Error', 25: 'ContentTypeId', 26: 'PageSeparator', 27: 'ThreadIndex', 28: 'WorkflowStatus', 29: 'AllDayEvent', 30: 'WorkflowEventType', 31: 'Geolocation', 32: 'OutcomeChoice', 33: 'MaxItems',
};

/** Internal names SharePoint maintains itself. Excluded by default; shown only with "Show system fields". */
export const SYSTEM_FIELD_NAMES = new Set([
  'PermMask', 'ScopeId', 'UniqueId', 'GUID', 'owshiddenversion', '_UIVersionString', '_UIVersion', '_ModerationStatus', '_ModerationComments',
  'FileSystemObjectType', 'ServerRedirectedEmbedUri', 'ServerRedirectedEmbedUrl', 'ContentTypeId', '_ComplianceFlags', '_ComplianceTag',
  '_ComplianceTagWrittenTime', '_ComplianceTagUserId', '_IsRecord', '_VirusStatus', '_VirusVersion', '_VirusInfo', '_CheckinComment',
  'CheckoutUser', '_CopySource', '_HasCopyDestinations', '_ExtendedDescription', '_Level', '_IsCurrentVersion', 'SortBehavior', 'Order',
  'MetaInfo', 'WorkflowVersion', 'WorkflowInstanceID', 'ItemChildCount', 'FolderChildCount', 'AppAuthor', 'AppEditor', 'Edit',
  'LinkTitleNoMenu', 'LinkTitle', 'SelectTitle', 'DocIcon', '_ColorTag', '_CommentFlags', '_CommentCount', '_LikeCount', '_RatingCount',
  'SMTotalSize', 'SMLastModifiedDate', 'SMTotalFileStreamSize', 'SMTotalFileCount', 'InstanceID', 'ParentVersionString', 'ParentLeafName',
  'StreamHash', 'HTML_x0020_File_x0020_Type', 'File_x0020_Type', 'FSObjType', 'ProgId', 'ScopeId', 'TemplateUrl', 'xd_ProgID', 'xd_Signature',
]);

export interface StudioFieldLike {
  internalName: string;
  type: StudioFieldType;
}

const ATTACHMENTS = 'Attachments';

export interface MappedType {
  type: StudioFieldType;
  nativeType: string;
  multiple: boolean;
  metadata: NonNullable<StudioField['metadata']>;
  warnings: StudioSchemaWarning[];
  confidence: StudioField['confidence'];
}

const w = (code: string, message: string): StudioSchemaWarning => ({ code, message });

function choiceList(c: NativeSharePointField['Choices']): string[] | undefined {
  if (!c) return undefined;
  return Array.isArray(c) ? c : c.results;
}

function schemaAttr(xml: string | undefined, name: string): string | undefined {
  if (!xml) return undefined;
  const m = new RegExp(`\\b${name}="([^"]{0,60})"`).exec(xml);
  return m ? m[1] : undefined;
}

function dateKind(f: NativeSharePointField): 'date' | 'datetime' | undefined {
  const df = f.DisplayFormat !== undefined ? String(f.DisplayFormat).toLowerCase() : undefined;
  const fmt = (schemaAttr(f.SchemaXml, 'Format') ?? '').toLowerCase();
  if (df === '0' || df === 'dateonly' || fmt === 'dateonly') return 'date';
  if (df === '1' || df === 'datetime' || fmt === 'datetime') return 'datetime';
  return undefined;
}

/** Explicit native -> Studio mapping. Prefers TypeAsString; falls back to FieldTypeKind; otherwise unknown. */
export function mapNativeType(f: NativeSharePointField): MappedType {
  const kindName = f.FieldTypeKind !== undefined ? FIELD_TYPE_KIND[f.FieldTypeKind] : undefined;
  const native = (f.TypeAsString ?? kindName ?? 'Unknown').slice(0, 80);
  const key = native.toLowerCase();
  const warnings: StudioSchemaWarning[] = [];
  const metadata: MappedType['metadata'] = {};
  let type: StudioFieldType = 'unknown';
  let multiple = false;
  let confidence: StudioField['confidence'] = f.TypeAsString || kindName ? 'native-schema' : 'unknown';

  if (f.MaxLength !== undefined && f.MaxLength > 0) metadata.maxLength = f.MaxLength;
  const multi = f.AllowMultipleValues === true;

  switch (key) {
    case 'text':
      type = 'text';
      break;
    case 'note':
      type = 'long-text';
      if (f.RichText === true) {
        metadata.richText = true;
        warnings.push(w('rich-text', 'Rich text can contain HTML. Studio treats it as untrusted and previews it as plain text.'));
      }
      break;
    case 'number': {
      type = 'number';
      // Observed: there is no `Decimals` property; the schema XML carries `Decimals="2"`. `ShowAsPercentage` is a property.
      const dec = schemaAttr(f.SchemaXml, 'Decimals');
      if (dec !== undefined && /^\d{1,2}$/.test(dec)) metadata.decimals = Number(dec);
      if (f.ShowAsPercentage === true || (schemaAttr(f.SchemaXml, 'Percentage') ?? '').toLowerCase() === 'true') metadata.format = 'percentage';
      break;
    }
    case 'integer':
      type = 'number';
      metadata.decimals = 0;
      break;
    case 'counter':
      type = 'counter';
      break;
    case 'currency':
      type = 'currency';
      if (f.CurrencyLocaleId !== undefined) metadata.currencyLocale = String(f.CurrencyLocaleId).slice(0, 40);
      break;
    case 'boolean':
      type = 'boolean';
      break;
    case 'datetime': {
      const k = dateKind(f);
      type = k ?? 'datetime';
      metadata.dateOnly = k === 'date';
      warnings.push(w('date-timezone', 'Dates are shown as SharePoint returns them (UTC). Studio does not apply the site time zone.'));
      if (!k) warnings.push(w('date-format-unknown', 'The date display format was not reported; treated as date and time.'));
      break;
    }
    case 'choice':
    case 'outcomechoice':
      type = multi ? 'multi-choice' : 'choice';
      multiple = multi;
      metadata.choices = choiceList(f.Choices);
      break;
    case 'multichoice':
    case 'gridchoice':
      type = 'multi-choice';
      multiple = true;
      metadata.choices = choiceList(f.Choices);
      break;
    case 'user':
      type = multi ? 'multi-person' : 'person';
      multiple = multi;
      if (f.SelectionMode !== undefined) metadata.personSelectionMode = String(f.SelectionMode).slice(0, 40);
      break;
    case 'usermulti':
      type = 'multi-person';
      multiple = true;
      break;
    case 'lookup':
      type = multi ? 'multi-lookup' : 'lookup';
      multiple = multi;
      if (f.LookupList) metadata.lookupListIdMasked = maskId(f.LookupList);
      if (f.LookupField) metadata.lookupField = f.LookupField.slice(0, 128);
      break;
    case 'lookupmulti':
      type = 'multi-lookup';
      multiple = true;
      if (f.LookupList) metadata.lookupListIdMasked = maskId(f.LookupList);
      if (f.LookupField) metadata.lookupField = f.LookupField.slice(0, 128);
      break;
    case 'url':
      type = 'url';
      metadata.format = (schemaAttr(f.SchemaXml, 'Format') ?? '').toLowerCase() === 'image' ? 'image' : undefined;
      if (metadata.format === 'image') type = 'image';
      break;
    case 'image':
    case 'thumbnail':
      type = 'image';
      break;
    case 'attachments':
      type = 'attachments';
      warnings.push(w('attachments-never-loaded', 'Attachments are never loaded by Studio.'));
      break;
    case 'location':
    case 'geolocation':
      type = 'location';
      break;
    case 'taxonomyfieldtype':
    case 'taxonomyfieldtypemulti':
      type = 'taxonomy';
      multiple = key.endsWith('multi') || multi;
      if (f.TermSetId) metadata.taxonomyTermSetMasked = maskId(f.TermSetId);
      break;
    case 'calculated': {
      const outputKind = f.OutputType !== undefined && Number.isInteger(Number(f.OutputType)) ? FIELD_TYPE_KIND[Number(f.OutputType)] : undefined;
      const rt = (f.ResultType ?? schemaAttr(f.SchemaXml, 'ResultType') ?? (outputKind === 'Integer' ? 'number' : outputKind) ?? '').toLowerCase();
      const map: Record<string, StudioFieldType> = { text: 'text', number: 'number', currency: 'currency', boolean: 'boolean', datetime: dateKind(f) ?? 'datetime' };
      type = map[rt] ?? 'unknown';
      confidence = type === 'unknown' ? 'unknown' : 'inferred';
      warnings.push(w('calculated', type === 'unknown' ? 'A calculated column whose result type is not reported is not interpreted.' : 'Calculated column: only its result type is used. The formula is never reproduced.'));
      break;
    }
    case 'computed':
      type = 'unknown';
      warnings.push(w('computed', 'Computed fields are SharePoint-maintained and not interpreted.'));
      break;
    case 'guid':
    case 'file':
    case 'modstat':
    case 'workflowstatus':
    case 'contenttypeid':
      type = 'text';
      confidence = 'inferred';
      break;
    case 'allday':
    case 'alldayevent':
      type = 'boolean';
      confidence = 'inferred';
      break;
    default:
      type = 'unknown';
      warnings.push(w('unsupported-type', `The column type "${native.replace(/[^\w .:-]/g, '').slice(0, 40)}" is not supported and is excluded by default.`));
  }
  if (f.Choices !== undefined && (type === 'choice' || type === 'multi-choice') && !metadata.choices) metadata.choices = [];
  return { type, nativeType: native, multiple, metadata, warnings, confidence };
}

/** Base-type columns users actually want (observed in a real list). Every other read-only base column is SharePoint-maintained. */
const USEFUL_BASE_FIELDS = new Set(['ID', 'Id', 'Created', 'Modified', 'Author', 'Editor']);
/** Modern list-formatting helper columns observed as _ColorHex0, _ColorTag0, _Emoji0. */
const FORMAT_HELPER = /^_(ColorHex|ColorTag|Emoji)\d*$/;

function isSystem(f: NativeSharePointField): boolean {
  return (
    f.Hidden === true ||
    SYSTEM_FIELD_NAMES.has(f.InternalName) ||
    FORMAT_HELPER.test(f.InternalName) ||
    (f.InternalName.startsWith('_') && f.FromBaseType === true) ||
    (f.FromBaseType === true && f.ReadOnlyField === true && !USEFUL_BASE_FIELDS.has(f.InternalName))
  );
}

/** Default inclusion: visible, supported, non-system and not attachments. Users can change it. */
export function defaultInclude(field: StudioField): boolean {
  return !field.system && !field.hidden && field.type !== 'unknown' && field.type !== 'attachments';
}

export function normalizeListSchema(native: NativeSharePointListSchema, opts: { connectionAlias?: string; now?: () => string } = {}): StudioDataSetSchema {
  const seen = new Set<string>();
  const fields: StudioField[] = [];
  for (const f of native.fields) {
    if (FORBIDDEN_KEYS.has(f.InternalName) || seen.has(f.InternalName)) continue;
    if (!/^[A-Za-z_][A-Za-z0-9_.$-]{0,127}$/.test(f.InternalName)) continue;
    seen.add(f.InternalName);
    const m = mapNativeType(f);
    const required = f.Required === true;
    const system = isSystem(f);
    const nativeSchema: Record<string, string | number | boolean | null> = {};
    if (f.FieldTypeKind !== undefined) nativeSchema.fieldTypeKind = f.FieldTypeKind;
    if (f.Sealed !== undefined) nativeSchema.sealed = f.Sealed;
    if (f.FromBaseType !== undefined) nativeSchema.fromBaseType = f.FromBaseType;
    const warnings = [...m.warnings];
    if (f.TypeAsString === undefined && f.FieldTypeKind === undefined) warnings.push(w('type-missing', 'The source did not report a column type.'));
    fields.push({
      id: (f.Id ?? f.InternalName).slice(0, 128),
      internalName: f.InternalName,
      displayName: (f.Title || f.InternalName).slice(0, 255),
      type: m.type,
      nullable: !required,
      required,
      readOnly: f.ReadOnlyField === true,
      hidden: f.Hidden === true,
      ...(f.Indexed !== undefined ? { indexed: f.Indexed } : {}),
      ...(f.EnforceUniqueValues !== undefined ? { unique: f.EnforceUniqueValues } : {}),
      multiple: m.multiple,
      source: { provider: 'sharepoint-list', nativeType: m.nativeType, ...(Object.keys(nativeSchema).length ? { nativeSchema } : {}) },
      ...(Object.keys(m.metadata).length ? { metadata: Object.fromEntries(Object.entries(m.metadata).filter(([, v]) => v !== undefined)) } : {}),
      system,
      confidence: m.confidence,
      warnings,
    });
  }
  const hasId = fields.some((f) => f.internalName === 'ID');
  const schema: StudioDataSetSchema = {
    id: maskId(native.list.Id),
    displayName: native.list.Title.slice(0, 255),
    sourceKind: 'sharepoint-list',
    fields,
    ...(hasId ? { keyField: 'ID' } : {}),
    ...(native.list.ItemCount !== undefined ? { itemCountApprox: Math.max(0, native.list.ItemCount) } : {}),
    ...(opts.connectionAlias ? { connectionAlias: opts.connectionAlias.slice(0, 60) } : {}),
    refreshedAt: (opts.now ?? (() => new Date().toISOString()))(),
  };
  return StudioDataSetSchemaSchema.parse(schema);
}

/* ---------------- item normalisation (sample rows; memory only) ---------------- */

export type NativeItem = Record<string, unknown>;
const MAX_TEXT = 2000;

function stripHtml(s: string): string {
  return s
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/&amp;/gi, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

function results(v: unknown): unknown[] {
  if (Array.isArray(v)) return v;
  if (v && typeof v === 'object' && Array.isArray((v as { results?: unknown }).results)) return (v as { results: unknown[] }).results;
  return v === null || v === undefined ? [] : [v];
}

/** Display text for a person, lookup or taxonomy value. Never the login, e-mail or ids. */
function displayOf(v: unknown): string | null {
  if (typeof v === 'string') return v.slice(0, MAX_TEXT);
  if (typeof v === 'number') return String(v);
  if (v && typeof v === 'object') {
    const o = v as Record<string, unknown>;
    for (const k of ['Title', 'LookupValue', 'Label', 'DisplayName', 'displayName', 'displayValue', 'Name']) {
      const x = o[k];
      if (typeof x === 'string' && x !== '') return x.slice(0, MAX_TEXT);
    }
  }
  return null;
}

function jsonObject(s: string): Record<string, unknown> | null {
  if (s.length > 20000) return null;
  try {
    const v: unknown = JSON.parse(s);
    return v && typeof v === 'object' && !Array.isArray(v) ? (v as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

/**
 * Image (thumbnail) column, observed (L2-TYPES-V08) as a JSON string {type, fileName, serverUrl, serverRelativeUrl}.
 * Only an https origin plus a root-relative path is accepted; anything else is dropped.
 */
function thumbnailUrl(s: string): string | null {
  const o = jsonObject(s);
  if (!o) return null;
  const origin = typeof o.serverUrl === 'string' ? o.serverUrl.replace(/\/+$/, '') : '';
  const path = typeof o.serverRelativeUrl === 'string' ? o.serverRelativeUrl : '';
  if (!/^https:\/\/[A-Za-z0-9.-]+$/i.test(origin) || !/^\/(?!\/)\S*$/.test(path)) return null;
  const u = `${origin}${path}`;
  return u.length <= 1000 ? u : null;
}

function toNumber(v: unknown): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'string' && v.trim() !== '' && /^-?\d+(\.\d+)?$/.test(v.trim())) return Number(v);
  return null;
}

function toBool(v: unknown): boolean | null {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v === 1 ? true : v === 0 ? false : null;
  if (typeof v === 'string') {
    const s = v.trim().toLowerCase();
    if (['yes', 'true', '1'].includes(s)) return true;
    if (['no', 'false', '0'].includes(s)) return false;
  }
  return null;
}

function toIso(v: unknown, dateOnly: boolean): string | null {
  if (typeof v !== 'string' || v === '') return null;
  const t = Date.parse(v);
  if (Number.isNaN(t)) return null;
  return dateOnly ? v.slice(0, 10) : new Date(t).toISOString();
}

export function normalizeValue(field: StudioField, raw: unknown): StudioValue {
  if (raw === null || raw === undefined) return null;
  switch (field.type) {
    case 'text':
    case 'choice':
      return typeof raw === 'string' ? raw.slice(0, MAX_TEXT) : typeof raw === 'number' ? String(raw) : null;
    case 'long-text':
      if (typeof raw !== 'string') return null;
      return (field.metadata?.richText || /<[a-z!/][^>]*>/i.test(raw) ? stripHtml(raw) : raw).slice(0, MAX_TEXT);
    case 'number':
    case 'currency':
    case 'counter':
      return toNumber(raw);
    case 'boolean':
      return toBool(raw);
    case 'date':
      return toIso(raw, true);
    case 'datetime':
      return toIso(raw, false);
    case 'multi-choice':
      return results(raw).filter((x): x is string => typeof x === 'string').map((x) => x.slice(0, MAX_TEXT));
    case 'location': {
      // observed (L2-TYPES-V08): REST returns a JSON string {DisplayName, Address, Coordinates, ...}; only the display name is kept
      const o = typeof raw === 'string' ? jsonObject(raw) : raw;
      if (typeof raw === 'string' && !o) return null;
      return displayOf(results(o)[0]);
    }
    case 'person':
    case 'lookup':
    case 'taxonomy': {
      const first = results(raw)[0];
      return displayOf(first);
    }
    case 'multi-person':
    case 'multi-lookup':
      return results(raw).map(displayOf).filter((x): x is string => x !== null);
    case 'url':
    case 'image': {
      if (typeof raw === 'string' && raw.trimStart().startsWith('{')) return thumbnailUrl(raw);
      const u = typeof raw === 'string' ? raw : (raw as { Url?: unknown; url?: unknown })?.Url ?? (raw as { url?: unknown })?.url;
      return typeof u === 'string' && /^https:\/\/\S+$/i.test(u) ? u.slice(0, 1000) : null;
    }
    case 'attachments':
    case 'json':
    case 'unknown':
      return null;
  }
}

export function normalizeItems(items: NativeItem[], schema: StudioDataSetSchema, includeFields: readonly string[], limit: number): { records: StudioRecord[]; partial: boolean } {
  const fields = schema.fields.filter((f) => includeFields.includes(f.internalName));
  const records: StudioRecord[] = [];
  let i = 0;
  for (const item of items.slice(0, limit)) {
    i += 1;
    const values: Record<string, StudioValue> = Object.create(null) as Record<string, StudioValue>;
    for (const f of fields) {
      const own = Object.prototype.hasOwnProperty.call(item, f.internalName) ? item[f.internalName] : undefined;
      values[f.internalName] = normalizeValue(f, own);
    }
    const idRaw = Object.prototype.hasOwnProperty.call(item, 'ID') ? item.ID : Object.prototype.hasOwnProperty.call(item, 'Id') ? item.Id : i;
    records.push({ id: String(typeof idRaw === 'number' || typeof idRaw === 'string' ? idRaw : i).slice(0, 40), values });
  }
  return { records, partial: items.length > limit };
}

export { ATTACHMENTS };
