import { z } from 'zod';
import { maskIdentity, maskId } from '../../sharepoint/mask';
import { NativeFieldSchema, type NativeSharePointField } from '../../sharepoint/native';
import { normalizeGuid, parseSharePointTarget, siteUrlOf } from '../../sharepoint/url';
import { ConnectorError, type ConnectionIdentity, type ConnectorErrorCode, type SharePointListSummary } from '../types';

/**
 * Typed, allow-listed operations for the CLI for Microsoft 365. There is no free-form command anywhere: the UI,
 * the companion HTTP API and the process runner all speak only this vocabulary, and `buildCliArgs` is the single
 * place an argument array is produced. Commands and flags come from the official CLI docs (see
 * docs/connectors/m365-cli.md); all operations are read-only.
 */
declare const brand: unique symbol;
export type ValidatedSharePointUrl = string & { readonly [brand]: 'sharepoint-site-url' };
export type ValidatedGuid = string & { readonly [brand]: 'guid' };

export const MAX_PREVIEW_ITEMS = 50;
export const MAX_FIELDS_PER_REQUEST = 40;
const FIELD_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]{0,59}$/;

export function validateSiteUrl(input: string): ValidatedSharePointUrl {
  const r = parseSharePointTarget(input);
  if (!r.ok) throw new ConnectorError('invalid-input', r.message);
  return siteUrlOf(r.target) as ValidatedSharePointUrl;
}

export function validateGuid(input: string): ValidatedGuid {
  const g = normalizeGuid(input);
  if (!g) throw new ConnectorError('invalid-input', 'The list identifier is not a valid GUID.');
  return g as ValidatedGuid;
}

export const CliOperationSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('version') }),
  z.object({ type: z.literal('status') }),
  z.object({ type: z.literal('web-get'), siteUrl: z.string().max(2048) }),
  z.object({ type: z.literal('lists'), siteUrl: z.string().max(2048) }),
  z.object({ type: z.literal('list-get'), siteUrl: z.string().max(2048), listId: z.string().max(80) }),
  z.object({ type: z.literal('fields'), siteUrl: z.string().max(2048), listId: z.string().max(80) }),
  z.object({
    type: z.literal('items-preview'),
    siteUrl: z.string().max(2048),
    listId: z.string().max(80),
    top: z.number().int().min(1).max(MAX_PREVIEW_ITEMS + 1),
    fields: z.array(z.string().max(60)).min(1).max(MAX_FIELDS_PER_REQUEST),
  }),
]);
export type CliOperation = z.infer<typeof CliOperationSchema>;

/** Parse untrusted JSON into an operation or throw ConnectorError('invalid-input'). Re-validates every value. */
export function validateCliOperation(input: unknown): CliOperation {
  const r = CliOperationSchema.safeParse(input);
  if (!r.success) throw new ConnectorError('invalid-input', 'The operation is not allowed.');
  const op = r.data;
  if (op.type === 'version' || op.type === 'status') return op;
  const siteUrl = validateSiteUrl(op.siteUrl);
  if (op.type === 'web-get' || op.type === 'lists') return { type: op.type, siteUrl };
  const listId = validateGuid(op.listId);
  if (op.type === 'items-preview') {
    for (const f of op.fields) if (!FIELD_NAME_RE.test(f)) throw new ConnectorError('invalid-input', 'A field name is not valid.');
    return { type: 'items-preview', siteUrl, listId, top: op.top, fields: [...new Set(op.fields)] };
  }
  return { type: op.type, siteUrl, listId };
}

const LIST_PROPS = 'Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl';

/** The only producer of argument arrays. Values are validated first and passed as separate array elements. */
export function buildCliArgs(opIn: CliOperation): string[] {
  const op = validateCliOperation(opIn);
  switch (op.type) {
    case 'version':
      return ['version', '--output', 'json'];
    case 'status':
      return ['status', '--output', 'json'];
    case 'web-get':
      return ['spo', 'web', 'get', '--url', op.siteUrl, '--output', 'json'];
    case 'lists':
      return ['spo', 'list', 'list', '--webUrl', op.siteUrl, '--properties', LIST_PROPS, '--output', 'json'];
    case 'list-get':
      return ['spo', 'list', 'get', '--webUrl', op.siteUrl, '--id', op.listId, '--properties', LIST_PROPS, '--output', 'json'];
    case 'fields':
      return ['spo', 'field', 'list', '--webUrl', op.siteUrl, '--listId', op.listId, '--output', 'json'];
    case 'items-preview':
      return ['spo', 'listitem', 'list', '--webUrl', op.siteUrl, '--listId', op.listId, '--fields', op.fields.join(','), '--pageSize', String(op.top), '--pageNumber', '0', '--output', 'json'];
  }
}

/** Characters allowed in any argument when a shell is unavoidable (Windows .cmd shims). No metacharacters. */
export const SHELL_SAFE_ARG = /^[A-Za-z0-9_\-.,:/@~]+$/;

export interface CliRawResult {
  exitCode: number | null;
  stdout: string;
  stderr: string;
  timedOut?: boolean;
  cancelled?: boolean;
  outputTruncated?: boolean;
  notInstalled?: boolean;
}
export interface CliRunOptions {
  timeoutMs: number;
  maxOutputBytes: number;
  signal?: AbortSignal;
}
export interface CliOperationRunner {
  execute(op: CliOperation, options: CliRunOptions): Promise<CliRawResult>;
}

/** Remove anything that could identify a person, tenant or credential from CLI stderr before it is shown or logged. */
export function sanitizeStderr(text: string): string {
  return text
    .replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '[user]')
    .replace(/https?:\/\/[^\s"')]+/gi, '[url]')
    .replace(/eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]*/g, '[token]')
    .replace(/\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi, '[id]')
    .replace(/(bearer|authorization|access_token|refresh_token|password|secret)\s*[:=]?\s*\S+/gi, '$1 [redacted]')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 200);
}

/** Never turns a 403 into "not found". */
export function classifyCliFailure(raw: CliRawResult): ConnectorErrorCode {
  if (raw.notInstalled) return 'cli-not-installed';
  if (raw.cancelled) return 'cancelled';
  if (raw.timedOut) return 'timeout';
  if (raw.outputTruncated) return 'output-too-large';
  if (/unsupported characters in an argument/i.test(raw.stderr)) return 'invalid-input';
  const e = raw.stderr;
  if (/AADSTS53003|AADSTS50076|AADSTS50079|AADSTS50158|conditional access|multi-?factor|interaction[_ ]required/i.test(e)) return 'conditional-access';
  if (/not (logged|signed) in|please (log|sign) in|login first|no (active )?connection|run .?m365 login/i.test(e)) return 'cli-signed-out';
  if (/\b403\b|access denied|forbidden|unauthorized access|not have permission|AADSTS65001|insufficient privileges/i.test(e)) return 'access-denied';
  if (/\b404\b|does not exist|not found|can't be found|cannot be found/i.test(e)) return 'list-not-found';
  return 'unknown';
}

function parseJson(stdout: string): unknown {
  try {
    return JSON.parse(stdout.trim());
  } catch {
    throw new ConnectorError('malformed-output', 'The CLI returned output that is not JSON.');
  }
}

export interface CliStatus {
  connected: boolean;
  identity?: ConnectionIdentity;
}

/** `m365 status` prints `false` when signed out, otherwise an object with connectedAs/authType/cloudType. */
export function parseCliStatus(stdout: string): CliStatus {
  const body = stdout.trim();
  if (body === '' || body === 'false') return { connected: false };
  const j = parseJson(body);
  if (j === false || j === null) return { connected: false };
  if (typeof j !== 'object') throw new ConnectorError('malformed-output', 'Unexpected status output.');
  const o = j as Record<string, unknown>;
  const connectedAs = typeof o.connectedAs === 'string' ? o.connectedAs : undefined;
  const tenant = typeof o.appTenant === 'string' ? o.appTenant : undefined;
  return {
    connected: true,
    identity: {
      connector: 'm365-cli',
      displayNameMasked: maskIdentity(connectedAs),
      ...(tenant ? { tenantAliasMasked: maskId(tenant) } : {}),
      authenticated: true,
      permissionMode: 'delegated',
    },
  };
}

const ListSummarySchema = z.object({
  Id: z.string().max(80),
  Title: z.string().max(255),
  ItemCount: z.number().int().optional(),
  Hidden: z.boolean().optional(),
  BaseTemplate: z.number().int().optional(),
  RootFolder: z.object({ ServerRelativeUrl: z.string().max(500).optional() }).optional(),
});

export function parseLists(stdout: string): SharePointListSummary[] {
  const j = parseJson(stdout);
  if (!Array.isArray(j)) throw new ConnectorError('malformed-output', 'Expected a list of lists.');
  const out: SharePointListSummary[] = [];
  for (const x of j.slice(0, 1000)) {
    const r = ListSummarySchema.safeParse(x);
    if (!r.success) continue;
    out.push({
      id: r.data.Id.toLowerCase(),
      title: r.data.Title,
      ...(r.data.RootFolder?.ServerRelativeUrl ? { serverRelativeUrl: r.data.RootFolder.ServerRelativeUrl } : {}),
      ...(r.data.ItemCount !== undefined ? { itemCount: r.data.ItemCount } : {}),
      hidden: r.data.Hidden === true,
      ...(r.data.BaseTemplate !== undefined ? { baseTemplate: r.data.BaseTemplate } : {}),
    });
  }
  return out;
}

export function parseListGet(stdout: string): SharePointListSummary {
  const r = ListSummarySchema.safeParse(parseJson(stdout));
  if (!r.success) throw new ConnectorError('malformed-output', 'The list description could not be read.');
  return {
    id: r.data.Id.toLowerCase(),
    title: r.data.Title,
    ...(r.data.RootFolder?.ServerRelativeUrl ? { serverRelativeUrl: r.data.RootFolder.ServerRelativeUrl } : {}),
    ...(r.data.ItemCount !== undefined ? { itemCount: r.data.ItemCount } : {}),
    hidden: r.data.Hidden === true,
    ...(r.data.BaseTemplate !== undefined ? { baseTemplate: r.data.BaseTemplate } : {}),
  };
}

export function parseFields(stdout: string): { fields: NativeSharePointField[]; skipped: number } {
  const j = parseJson(stdout);
  if (!Array.isArray(j)) throw new ConnectorError('malformed-output', 'Expected a list of columns.');
  const fields: NativeSharePointField[] = [];
  let skipped = 0;
  for (const x of j.slice(0, 1000)) {
    const r = NativeFieldSchema.safeParse(x);
    if (r.success) fields.push(r.data);
    else skipped += 1;
  }
  return { fields, skipped };
}

export function parseItems(stdout: string): Record<string, unknown>[] {
  const j = parseJson(stdout);
  if (!Array.isArray(j)) throw new ConnectorError('malformed-output', 'Expected a list of items.');
  return j.filter((x): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x));
}
