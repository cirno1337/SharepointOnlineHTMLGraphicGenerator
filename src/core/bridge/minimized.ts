import { z } from 'zod';
import { ConnectorError } from '../connectors/types';
import { NativeFieldSchema } from '../sharepoint/native';
import { assertPlanForOp, BRIDGE_READ_OPS, FIELD_NAME_RE, MAX_FIELDS, MAX_LISTS, MAX_PREVIEW_ROWS, MAX_SITE_PAGES, toSameOriginPath, type BridgeReadOp } from './allowlist';

/**
 * Wire formats of the Browser Bridge. The injected reader produces the minimized result inside the SharePoint tab;
 * the companion validates it again with these schemas (it never forwards anything it did not parse and cap), and
 * Studio validates once more. All three layers use the same caps.
 */
export const MAX_RAW_RESPONSE_BYTES = 5 * 1024 * 1024;
export const MAX_MINIMIZED_BYTES = 1024 * 1024;
export const MAX_CELL_CHARS = 2000;
export const MAX_SCHEMA_XML_CHARS = 2000;
const FORBIDDEN_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

/** Studio (via the companion) asks for work; the extension re-validates every field before it touches the tab. */
export const BridgeJobSchema = z.object({
  jobId: z.string().regex(/^[A-Za-z0-9_-]{16,64}$/),
  op: z.enum(BRIDGE_READ_OPS),
  /** Site server-relative path ("/" for the root site). */
  sitePath: z.string().min(1).max(300),
  /** Allow-listed plan path (see allowlist.ts). */
  plan: z.string().min(1).max(1500),
  personFields: z.array(z.string().regex(FIELD_NAME_RE)).max(8),
  lookupFields: z.array(z.string().regex(FIELD_NAME_RE)).max(8),
}).strict(); // unknown properties (method, headers, body, code...) are refused, not ignored
export type BridgeJob = z.infer<typeof BridgeJobSchema>;

/** Parses and fully validates a job; throws ConnectorError('invalid-input') for anything outside the policy. */
export function validateJob(input: unknown): BridgeJob {
  const r = BridgeJobSchema.safeParse(input);
  if (!r.success) throw new ConnectorError('invalid-input', 'The bridge job is not valid.');
  const job = r.data;
  assertPlanForOp(job.op, job.plan);
  toSameOriginPath(job.sitePath, job.plan); // throws on a bad site path
  for (const f of [...job.personFields, ...job.lookupFields]) if (FORBIDDEN_KEYS.has(f)) throw new ConnectorError('invalid-input', 'The bridge job is not valid.');
  return job;
}

const ListRow = z.object({
  Id: z.string().max(80),
  Title: z.string().max(255),
  ItemCount: z.number().int().optional(),
  Hidden: z.boolean().optional(),
  BaseTemplate: z.number().int().optional(),
  RootFolder: z.object({ ServerRelativeUrl: z.string().max(500).optional() }).optional(),
});

const Person = z.object({ Title: z.string().max(255) });
const Lookup = z.object({ displayValue: z.string().max(255), hasId: z.boolean() });
const Cell = z.union([z.string().max(MAX_CELL_CHARS), z.number(), z.boolean(), z.null(), Person, Lookup, z.array(z.union([Person, Lookup, z.string().max(MAX_CELL_CHARS), z.number()])).max(50)]);

export const ItemsData = z.object({
  value: z.array(z.record(z.string(), Cell)).max(MAX_PREVIEW_ROWS),
  truncated: z.boolean(),
});

const FieldRow = NativeFieldSchema.extend({ SchemaXml: z.string().max(MAX_SCHEMA_XML_CHARS).optional() });

const Sep = z.string().min(1).max(3);
/** Only the approved regional properties; strict: anything else in a result is refused, not dropped. */
export const RegionalSettingsData = z
  .object({ LocaleId: z.number().int().min(0).max(100000).optional(), DateFormat: z.number().int().min(0).max(100).optional(), DateSeparator: Sep.optional(), TimeSeparator: Sep.optional(), Time24: z.boolean().optional(), DecimalSeparator: Sep.optional(), ThousandSeparator: Sep.optional(), DigitGrouping: z.string().max(20).optional(), NegativeSign: Sep.optional() })
  .strict();
export const TimeZoneData = z
  .object({ Id: z.number().int().min(-1).max(100000).optional(), Description: z.string().max(120).optional(), Information: z.object({ Bias: z.number().int().min(-1440).max(1440).optional(), StandardBias: z.number().int().min(-1440).max(1440).optional(), DaylightBias: z.number().int().min(-1440).max(1440).optional() }).strict().optional() })
  .strict();

/** A page path SharePoint returned: server-relative, an .aspx or .html file, no traversal, no scheme, no control characters. */
export const SITE_PAGE_REF_RE = /^\/(?!\/)[^\\?#]{1,394}\.(?:aspx|html)$/i;
export function isSitePageRef(v: string): boolean {
  if (v.length > 400 || !SITE_PAGE_REF_RE.test(v) || v.includes('//') || /%2e%2e|%2f|%5c/i.test(v)) return false;
  for (let i = 0; i < v.length; i++) {
    const c = v.charCodeAt(i);
    if (c < 32 || c === 127) return false;
  }
  return !v.split('/').some((s) => s === '..' || s === '.');
}
/** SITE_PAGES (D-049): only page titles and paths survive the tab; strict, so an Author/Editor key is refused. */
export const SitePagesData = z
  .object({ value: z.array(z.object({ Title: z.string().max(255).optional(), FileRef: z.string().max(400).refine(isSitePageRef) }).strict()).max(MAX_SITE_PAGES) })
  .strict();

export const MinimizedSchemas = {
  LISTS: z.object({ value: z.array(ListRow).max(MAX_LISTS) }),
  LIST_METADATA: ListRow,
  LIST_FIELDS: z.object({ value: z.array(FieldRow).max(MAX_FIELDS) }),
  LIST_ITEMS_PREVIEW: ItemsData,
  REGIONAL_SETTINGS: RegionalSettingsData,
  TIME_ZONE: TimeZoneData,
  SITE_PAGES: SitePagesData,
} as const satisfies Record<BridgeReadOp, z.ZodTypeAny>;

export type ResultFailureCode = 'http-error' | 'response-too-large' | 'malformed-json' | 'network' | 'session-expired' | 'tab-mismatch' | 'timeout';

export const BridgeResultSchema = z.discriminatedUnion('ok', [
  z.object({ ok: z.literal(true), jobId: z.string(), op: z.enum(BRIDGE_READ_OPS), status: z.number().int(), data: z.unknown() }),
  z.object({ ok: z.literal(false), jobId: z.string(), op: z.enum(BRIDGE_READ_OPS), code: z.enum(['http-error', 'response-too-large', 'malformed-json', 'network', 'session-expired', 'tab-mismatch', 'timeout']), status: z.number().int().optional() }),
]);
export type BridgeResult = z.infer<typeof BridgeResultSchema>;

/** Validates and re-caps a result for a given job. Returns only what the schema kept. Throws malformed/too-large. */
export function validateResult(job: Pick<BridgeJob, 'jobId' | 'op'>, text: string): BridgeResult {
  if (text.length > MAX_MINIMIZED_BYTES + 4096) throw new ConnectorError('response-too-large', 'The minimized result is larger than the bridge allows.');
  let json: unknown;
  try {
    json = JSON.parse(text);
  } catch {
    throw new ConnectorError('malformed-output', 'The bridge returned unreadable data.');
  }
  const env = BridgeResultSchema.safeParse(json);
  if (!env.success || env.data.jobId !== job.jobId || env.data.op !== job.op) throw new ConnectorError('malformed-output', 'The bridge returned unreadable data.');
  if (!env.data.ok) return env.data;
  const data = MinimizedSchemas[job.op].safeParse(env.data.data);
  if (!data.success) throw new ConnectorError('malformed-output', 'The bridge returned data in an unexpected shape.');
  const rows = job.op === 'LIST_ITEMS_PREVIEW' ? sanitizeRows(data.data as z.infer<typeof ItemsData>) : data.data;
  const out: BridgeResult = { ok: true, jobId: env.data.jobId, op: job.op, status: env.data.status, data: rows };
  if (JSON.stringify(out).length > MAX_MINIMIZED_BYTES) throw new ConnectorError('response-too-large', 'The minimized result is larger than the bridge allows.');
  return out;
}

function sanitizeRows(d: z.infer<typeof ItemsData>): z.infer<typeof ItemsData> {
  return {
    truncated: d.truncated,
    value: d.value.map((row) => Object.fromEntries(Object.entries(row).filter(([k]) => !FORBIDDEN_KEYS.has(k) && (FIELD_NAME_RE.test(k) || k === 'Id' || k === 'ID')))),
  };
}
