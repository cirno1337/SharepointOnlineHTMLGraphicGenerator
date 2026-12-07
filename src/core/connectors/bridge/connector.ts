import { z } from 'zod';
import { maskId } from '../../sharepoint/mask';
import { NativeFieldSchema, type NativeSharePointListSchema, type StudioFieldLike } from '../../sharepoint/native';
import { maskHost, parseSharePointTarget, type SharePointTarget } from '../../sharepoint/url';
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
  type SiteRegionalSettings,
  type SitePageRef,
} from '../types';

import { assertReadOnlyRelativeGet, MAX_PREVIEW_ROWS, restPlan, SITE_PAGES_BASE_TEMPLATE, toSameOriginPath, MAX_URL_LENGTH } from '../../bridge/allowlist';
import { RegionalSettingsData, SitePagesData, TimeZoneData } from '../../bridge/minimized';
export { assertReadOnlyRelativeGet, restPlan, toSameOriginPath, MAX_URL_LENGTH };
export type { RestPlan } from '../../bridge/allowlist';

export interface BridgeTransport {
  /** Whether a paired SharePoint tab is connected and which host/identity it is signed in as (masked by the bridge). */
  status(): Promise<{ connected: boolean; tabHost?: string; identityMasked?: string; installed: boolean }>;
  /** Same-origin GET of an allow-listed relative URL from the connected tab. Returns parsed JSON only. */
  get(relativeUrl: string, signal?: AbortSignal, context?: BridgeGetContext): Promise<{ status: number; json: unknown }>;
}

/** What a relay needs besides the plan path: the validated site path and which expanded fields are people or lookups. */
export interface BridgeGetContext {
  siteServerRelativeUrl: string;
  personFields: string[];
  lookupFields: string[];
}

const ListRowSchema = z.object({
  Id: z.string().max(80),
  Title: z.string().max(255),
  ItemCount: z.number().int().optional(),
  Hidden: z.boolean().optional(),
  BaseTemplate: z.number().int().optional(),
  RootFolder: z.object({ ServerRelativeUrl: z.string().max(500).optional() }).optional(),
});

function ctxOf(site: SharePointSiteIdentity): BridgeGetContext {
  return { siteServerRelativeUrl: site.siteServerRelativeUrl, personFields: [], lookupFields: [] };
}

function unwrap(json: unknown): unknown {
  // Accept nometadata (array/object), `value` and the verbose `d.results` wrappers.
  const j = json as { value?: unknown; d?: { results?: unknown } } | null;
  return j && typeof j === 'object' && 'value' in j ? j.value : j?.d && typeof j.d === 'object' && 'results' in j.d ? j.d.results : json;
}

export class BridgeConnector implements SharePointDiscoveryConnector {
  readonly kind = 'browser-bridge' as const;
  readonly securityMode = 'same-origin-browser-session' as const;
  private connection: SharePointConnection | null = null;
  private tenantHost: string | null = null;

  constructor(private readonly transport: BridgeTransport) {}

  async probe(): Promise<ConnectorProbeResult> {
    const s = await this.transport.status();
    if (!s.installed) return { available: false, reason: 'bridge-not-installed' };
    if (!s.connected) return { available: false, reason: 'no-connected-tab' };
    const identity: ConnectionIdentity = { connector: 'browser-bridge', ...(s.identityMasked ? { displayNameMasked: s.identityMasked } : {}), ...(s.tabHost ? { hostMasked: maskHost(s.tabHost) } : {}), authenticated: true, permissionMode: 'delegated' };
    return { available: true, identity };
  }

  async connect(request: SharePointConnectionRequest): Promise<SharePointConnection> {
    const p = await this.probe();
    if (!p.available || !p.identity) throw new ConnectorError(p.reason ?? 'unknown', ERROR_MESSAGES[p.reason ?? 'unknown']);
    if (request.expectIdentityMasked && request.expectIdentityMasked !== p.identity.displayNameMasked) throw new ConnectorError('identity-mismatch', ERROR_MESSAGES['identity-mismatch']);
    this.tenantHost = (await this.transport.status()).tabHost?.toLowerCase() ?? null;
    this.connection = { connector: 'browser-bridge', identity: p.identity };
    return this.connection;
  }

  resolveUrl(input: string): Promise<SharePointTarget> {
    const r = parseSharePointTarget(input, this.tenantHost ? { expectedTenantHost: this.tenantHost } : {});
    if (!r.ok) return Promise.reject(new ConnectorError(r.code === 'tenant-mismatch' ? 'wrong-tenant-tab' : 'invalid-input', r.message));
    return Promise.resolve(r.target);
  }

  private async get(url: string, signal: AbortSignal | undefined, context: BridgeGetContext): Promise<unknown> {
    if (!this.connection) throw new ConnectorError('no-connected-tab', ERROR_MESSAGES['no-connected-tab']);
    assertReadOnlyRelativeGet(url);
    const r = await this.transport.get(url, signal, context);
    if (r.status === 401 || r.status === 403) throw new ConnectorError(url.includes('/items') ? 'schema-loaded-sample-denied' : url.includes('/lists(') ? 'list-access-denied' : 'site-access-denied', ERROR_MESSAGES[url.includes('/lists(') ? 'list-access-denied' : 'site-access-denied']);
    if (r.status === 404) throw new ConnectorError('list-not-found', ERROR_MESSAGES['list-not-found']);
    if (r.status < 200 || r.status >= 300) throw new ConnectorError('unknown', ERROR_MESSAGES.unknown);
    return r.json;
  }

  private requireSite(site: SharePointSiteIdentity): void {
    if (this.tenantHost && site.tenantHost.toLowerCase() !== this.tenantHost) throw new ConnectorError('wrong-tenant-tab', ERROR_MESSAGES['wrong-tenant-tab']);
  }

  async listLists(site: SharePointSiteIdentity): Promise<SharePointListSummary[]> {
    this.requireSite(site);
    const rows = unwrap(await this.get(restPlan.lists(), undefined, ctxOf(site)));
    if (!Array.isArray(rows)) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const out: SharePointListSummary[] = [];
    for (const x of rows.slice(0, 1000)) {
      const r = ListRowSchema.safeParse(x);
      if (r.success) out.push({ id: r.data.Id.toLowerCase(), title: r.data.Title, hidden: r.data.Hidden === true, ...(r.data.ItemCount !== undefined ? { itemCount: r.data.ItemCount } : {}), ...(r.data.BaseTemplate !== undefined ? { baseTemplate: r.data.BaseTemplate } : {}), ...(r.data.RootFolder?.ServerRelativeUrl ? { serverRelativeUrl: r.data.RootFolder.ServerRelativeUrl } : {}) });
    }
    return out;
  }

  async getListSchema(target: SharePointListIdentity): Promise<NativeSharePointListSchema> {
    this.requireSite(target.site);
    const list = ListRowSchema.safeParse(unwrap(await this.get(restPlan.list(target.listId), undefined, ctxOf(target.site))));
    if (!list.success) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const rows = unwrap(await this.get(restPlan.fields(target.listId), undefined, ctxOf(target.site)));
    if (!Array.isArray(rows)) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const fields = rows.flatMap((x) => {
      const r = NativeFieldSchema.safeParse(x);
      return r.success ? [r.data] : [];
    });
    if (fields.length === 0) throw new ConnectorError('partial-schema', ERROR_MESSAGES['partial-schema']);
    return { list: { Id: list.data.Id.toLowerCase(), Title: list.data.Title, ...(list.data.ItemCount !== undefined ? { ItemCount: list.data.ItemCount } : {}), ...(list.data.BaseTemplate !== undefined ? { BaseTemplate: list.data.BaseTemplate } : {}), Hidden: list.data.Hidden === true, ...(list.data.RootFolder?.ServerRelativeUrl ? { RootFolderServerRelativeUrl: list.data.RootFolder.ServerRelativeUrl } : {}) }, fields };
  }

  /** `options.fieldTypes` supplies the Studio type of each requested field so person/lookup fields are expanded. */
  async previewItems(target: SharePointListIdentity, options: PreviewOptions & { fieldTypes?: StudioFieldLike[] }): Promise<NativeSharePointPreview> {
    this.requireSite(target.site);
    const top = Math.max(1, Math.min(MAX_PREVIEW_ROWS, Math.floor(options.top)));
    const fields = options.fieldTypes ?? options.fields.map((internalName) => ({ internalName, type: 'text' as const }));
    const raw = await this.get(restPlan.items(target.listId, top + 1, fields), options.signal, {
      ...ctxOf(target.site),
      personFields: fields.filter((f) => f.type === 'person' || f.type === 'multi-person').map((f) => f.internalName),
      lookupFields: fields.filter((f) => f.type === 'lookup' || f.type === 'multi-lookup').map((f) => f.internalName),
    });
    const rows = unwrap(raw);
    if (!Array.isArray(rows)) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const items = rows.filter((x): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x));
    const truncatedByTab = !!raw && typeof raw === 'object' && (raw as { truncated?: unknown }).truncated === true;
    return { items: items.slice(0, top), partial: truncatedByTab || items.length > top };
  }

  /** The two approved, fixed regional GETs. The tab already minimized both; the wire schemas re-validate them. */
  async getRegionalSettings(site: SharePointSiteIdentity): Promise<SiteRegionalSettings> {
    this.requireSite(site);
    const rs = RegionalSettingsData.safeParse(await this.get(restPlan.regionalSettings(), undefined, ctxOf(site)));
    if (!rs.success) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    let timeZone: Record<string, unknown> | null = null;
    try {
      const tz = TimeZoneData.safeParse(await this.get(restPlan.timeZone(), undefined, ctxOf(site)));
      if (tz.success) timeZone = tz.data;
    } catch {
      timeZone = null; // the time zone is metadata only: its absence never blocks the profile
    }
    return { settings: rs.data, timeZone };
  }

  /** SITE_PAGES (D-049): one fixed GET per Site Pages library; the tab already dropped folders and every other field. */
  async listSitePages(site: SharePointSiteIdentity, list: SharePointListSummary): Promise<SitePageRef[]> {
    this.requireSite(site);
    if (list.baseTemplate !== SITE_PAGES_BASE_TEMPLATE) throw new ConnectorError('invalid-input', 'Only a Site Pages library can be read for page links.');
    const r = SitePagesData.safeParse(await this.get(restPlan.sitePages(list.id), undefined, ctxOf(site)));
    if (!r.success) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    return r.data.value.map((p) => ({ fileRef: p.FileRef, ...(p.Title ? { title: p.Title } : {}) }));
  }

  disconnect(): Promise<void> {
    this.connection = null;
    this.tenantHost = null;
    return Promise.resolve();
  }
}

export { maskId };
