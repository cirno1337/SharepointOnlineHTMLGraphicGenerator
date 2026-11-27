import { normalizeGuid, parseSharePointTarget, siteUrlOf, type SharePointTarget } from '../../sharepoint/url';
import type { NativeSharePointListSchema } from '../../sharepoint/native';
import {
  ConnectorError,
  ERROR_MESSAGES,
  type ConnectionIdentity,
  type ConnectorProbeResult,
  type NativeSharePointPreview,
  type PreviewOptions,
  type SharePointConnection,
  type SharePointConnectionRequest,
  type SharePointDiscoveryConnector,
  type SharePointListIdentity,
  type SharePointListSummary,
  type SharePointSiteIdentity,
} from '../types';
import {
  MAX_PREVIEW_ITEMS,
  classifyCliFailure,
  parseCliStatus,
  parseFields,
  parseItems,
  parseListGet,
  parseLists,
  sanitizeStderr,
  type CliOperation,
  type CliOperationRunner,
  type CliRawResult,
} from './operations';

const TIMEOUT_MS = 15_000;
const MAX_OUTPUT = 2_000_000;

/**
 * CLI for Microsoft 365 connector. It never signs in, never reads the CLI's token cache or connection files and
 * never accepts a free-form command: it asks a runner to execute typed operations and parses the JSON answers.
 */
export class M365CliConnector implements SharePointDiscoveryConnector {
  readonly kind = 'm365-cli' as const;
  readonly securityMode = 'delegated-cli-session' as const;
  private connection: SharePointConnection | null = null;

  constructor(private readonly runner: CliOperationRunner) {}

  private async run(op: CliOperation, signal?: AbortSignal): Promise<string> {
    let raw: CliRawResult;
    try {
      raw = await this.runner.execute(op, { timeoutMs: TIMEOUT_MS, maxOutputBytes: MAX_OUTPUT, ...(signal ? { signal } : {}) });
    } catch (e) {
      if (e instanceof ConnectorError) throw e;
      throw new ConnectorError('unknown', ERROR_MESSAGES.unknown);
    }
    const failed = raw.notInstalled || raw.cancelled || raw.timedOut || raw.outputTruncated || raw.exitCode !== 0;
    if (failed) {
      const code = classifyCliFailure(raw);
      // stderr is sanitized and short; it is for diagnostics, not for display of identifiers.
      throw new ConnectorError(code, `${ERROR_MESSAGES[code]}${raw.stderr ? ` (${sanitizeStderr(raw.stderr)})` : ''}`);
    }
    return raw.stdout;
  }

  async probe(): Promise<ConnectorProbeResult> {
    try {
      await this.run({ type: 'version' });
    } catch (e) {
      const code = e instanceof ConnectorError ? e.code : 'unknown';
      return { available: false, reason: code, detail: e instanceof Error ? e.message : undefined };
    }
    try {
      const status = parseCliStatus(await this.run({ type: 'status' }));
      if (!status.connected) return { available: false, reason: 'cli-signed-out', detail: 'Sign in yourself with: m365 login (device code or browser). Studio never signs in for you.' };
      return { available: true, ...(status.identity ? { identity: status.identity } : {}) };
    } catch (e) {
      const code = e instanceof ConnectorError ? e.code : 'unknown';
      return { available: false, reason: code, detail: e instanceof Error ? e.message : undefined };
    }
  }

  async connect(request: SharePointConnectionRequest): Promise<SharePointConnection> {
    const p = await this.probe();
    if (!p.available || !p.identity) throw new ConnectorError(p.reason ?? 'unknown', p.detail ?? ERROR_MESSAGES[p.reason ?? 'unknown']);
    if (request.expectIdentityMasked && request.expectIdentityMasked !== p.identity.displayNameMasked) {
      throw new ConnectorError('identity-mismatch', ERROR_MESSAGES['identity-mismatch']);
    }
    this.connection = { connector: 'm365-cli', identity: p.identity };
    return this.connection;
  }

  get identity(): ConnectionIdentity | null {
    return this.connection?.identity ?? null;
  }

  resolveUrl(input: string): Promise<SharePointTarget> {
    const r = parseSharePointTarget(input);
    return r.ok ? Promise.resolve(r.target) : Promise.reject(new ConnectorError('invalid-input', r.message));
  }

  private requireConnection(): void {
    if (!this.connection) throw new ConnectorError('cli-signed-out', 'Connect to the CLI session first.');
  }

  private siteUrl(site: SharePointSiteIdentity): string {
    return siteUrlOf(site);
  }

  async listLists(site: SharePointSiteIdentity): Promise<SharePointListSummary[]> {
    this.requireConnection();
    return parseLists(await this.run({ type: 'lists', siteUrl: this.siteUrl(site) }));
  }

  async getListSchema(target: SharePointListIdentity): Promise<NativeSharePointListSchema> {
    this.requireConnection();
    const siteUrl = this.siteUrl(target.site);
    const listId = normalizeGuid(target.listId);
    if (!listId) throw new ConnectorError('invalid-input', 'The list identifier is not a valid GUID.');
    const list = parseListGet(await this.run({ type: 'list-get', siteUrl, listId }));
    const { fields, skipped } = parseFields(await this.run({ type: 'fields', siteUrl, listId }));
    if (fields.length === 0 && skipped > 0) throw new ConnectorError('partial-schema', ERROR_MESSAGES['partial-schema']);
    return {
      list: { Id: list.id, Title: list.title, ...(list.itemCount !== undefined ? { ItemCount: list.itemCount } : {}), ...(list.baseTemplate !== undefined ? { BaseTemplate: list.baseTemplate } : {}), Hidden: list.hidden, ...(list.serverRelativeUrl ? { RootFolderServerRelativeUrl: list.serverRelativeUrl } : {}) },
      fields,
    };
  }

  async previewItems(target: SharePointListIdentity, options: PreviewOptions): Promise<NativeSharePointPreview> {
    this.requireConnection();
    const top = Math.max(1, Math.min(MAX_PREVIEW_ITEMS, Math.floor(options.top)));
    if (options.fields.length === 0) throw new ConnectorError('invalid-input', 'Choose at least one field for the preview, or use schema only.');
    const listId = normalizeGuid(target.listId);
    if (!listId) throw new ConnectorError('invalid-input', 'The list identifier is not a valid GUID.');
    // ask for one extra row so truncation is known exactly; never page further
    let out: string;
    try {
      out = await this.run({ type: 'items-preview', siteUrl: this.siteUrl(target.site), listId, top: top + 1, fields: options.fields }, options.signal);
    } catch (e) {
      // the schema was readable, so a denied item read is a sample problem, not a missing list
      if (e instanceof ConnectorError && e.code === 'access-denied') throw new ConnectorError('schema-loaded-sample-denied', ERROR_MESSAGES['schema-loaded-sample-denied']);
      throw e;
    }
    const items = parseItems(out);
    return { items: items.slice(0, top), partial: items.length > top };
  }

  disconnect(): Promise<void> {
    // Deliberately does NOT call `m365 logout`: Studio never changes the user's CLI session.
    this.connection = null;
    return Promise.resolve();
  }
}
