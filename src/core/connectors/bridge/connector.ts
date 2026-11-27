import { z } from 'zod';
import { maskId } from '../../sharepoint/mask';
import { NativeFieldSchema, type NativeSharePointListSchema, type StudioFieldLike } from '../../sharepoint/native';
import { maskHost, normalizeGuid, parseSharePointTarget, type SharePointTarget } from '../../sharepoint/url';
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

/**
 * Browser Bridge connector (M4: architecture and security tests only; no extension is shipped yet).
 *
 * It speaks to a `BridgeTransport`, which the extension would implement by running SAME-ORIGIN, GET-ONLY requests
 * from the connected SharePoint tab and returning only parsed JSON. The request plan below is the complete,
 * allow-listed set of relative URLs. Documented endpoints are used where the Microsoft Learn pages confirm them;
 * the GET form of the fields collection and the RootFolder expansion are marked UNVERIFIED in
 * docs/research/sharepoint-list-discovery.md and are checked in the controlled tenant discovery (M6).
 */
export const MAX_URL_LENGTH = 1500;
const MAX_EXPANDS = 8;
const FIELD_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]{0,59}$/;
const LIST_SELECT = 'Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl';

const G = String.raw`guid'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'`;
const SEL = String.raw`[A-Za-z0-9_,/]{1,1200}`;
/** The complete allow-list of requests the bridge may issue: exact shapes, GET only, relative, no write verbs. */
const ALLOWED_GETS: RegExp[] = [
  new RegExp(String.raw`^/_api/web/lists\?\$select=[A-Za-z0-9_,/]{1,300}&\$expand=RootFolder&\$top=\d{1,3}$`),
  new RegExp(String.raw`^/_api/web/lists\(${G}\)\?\$select=[A-Za-z0-9_,/]{1,300}&\$expand=RootFolder$`),
  new RegExp(String.raw`^/_api/web/lists\(${G}\)/fields\?\$top=\d{1,4}$`),
  new RegExp(String.raw`^/_api/web/lists\(${G}\)/items\?\$top=\d{1,2}&\$select=${SEL}(&\$expand=[A-Za-z0-9_,]{1,300})?$`),
];

export function assertReadOnlyRelativeGet(url: string): void {
  if (typeof url !== 'string' || url.length > MAX_URL_LENGTH || !ALLOWED_GETS.some((re) => re.test(url))) {
    throw new ConnectorError('invalid-input', 'The request is not an allowed read-only SharePoint GET.');
  }
}
/**
 * Builds the ONLY value the in-tab executor may fetch: a same-origin path (never an absolute URL, never a host)
 * made of a validated site path plus an allow-listed plan path. The site path comes from the URL parser (dot
 * segments, slashes and control characters already rejected); it is checked again here.
 */
export function toSameOriginPath(siteServerRelativeUrl: string, plan: string): string {
  assertReadOnlyRelativeGet(plan);
  const site = siteServerRelativeUrl === '/' ? '' : siteServerRelativeUrl.replace(/\/+$/, '');
  const segments = site === '' ? [] : site.slice(1).split('/');
  const ok = (site === '' || site.startsWith('/')) && !site.startsWith('//') && segments.every((s) => s !== '' && s !== '.' && s !== '..' && /^[A-Za-z0-9%._~!$'()*+,;=:@-]+$/.test(s) && !/%2e|%2f|%5c/i.test(s));
  if (!ok) throw new ConnectorError('invalid-input', 'The site path is not valid for a same-origin request.');
  return `${site}${plan}`;
}

export interface RestPlan {
  lists(): string;
  list(listId: string): string;
  fields(listId: string): string;
  items(listId: string, top: number, fields: StudioFieldLike[]): string;
}

export const restPlan: RestPlan = {
  lists: () => `/_api/web/lists?$select=${LIST_SELECT}&$expand=RootFolder&$top=500`,
  list: (id) => `/_api/web/lists(guid'${requireGuid(id)}')?$select=${LIST_SELECT}&$expand=RootFolder`,
  fields: (id) => `/_api/web/lists(guid'${requireGuid(id)}')/fields?$top=1000`,
  items: (id, top, fields) => {
    const t = Math.max(1, Math.min(51, Math.floor(top)));
    const sel: string[] = [];
    const exp: string[] = [];
    for (const f of fields) {
      if (!FIELD_NAME_RE.test(f.internalName)) continue;
      if (['person', 'multi-person', 'lookup', 'multi-lookup', 'taxonomy'].includes(f.type) && exp.length < MAX_EXPANDS && f.type !== 'taxonomy') {
        sel.push(`${f.internalName}/Title`);
        exp.push(f.internalName);
      } else if (f.type !== 'attachments') sel.push(f.internalName);
    }
    if (sel.length === 0) throw new ConnectorError('invalid-input', 'Choose at least one field for the preview, or use schema only.');
    return `/_api/web/lists(guid'${requireGuid(id)}')/items?$top=${t}&$select=${sel.join(',')}${exp.length ? `&$expand=${exp.join(',')}` : ''}`;
  },
};

function requireGuid(id: string): string {
  const g = normalizeGuid(id);
  if (!g) throw new ConnectorError('invalid-input', 'The list identifier is not a valid GUID.');
  return g;
}

export interface BridgeTransport {
  /** Whether a paired SharePoint tab is connected and which host/identity it is signed in as (masked by the bridge). */
  status(): Promise<{ connected: boolean; tabHost?: string; identityMasked?: string; installed: boolean }>;
  /** Same-origin GET of an allow-listed relative URL from the connected tab. Returns parsed JSON only. */
  get(relativeUrl: string, signal?: AbortSignal): Promise<{ status: number; json: unknown }>;
}

const ListRowSchema = z.object({
  Id: z.string().max(80),
  Title: z.string().max(255),
  ItemCount: z.number().int().optional(),
  Hidden: z.boolean().optional(),
  BaseTemplate: z.number().int().optional(),
  RootFolder: z.object({ ServerRelativeUrl: z.string().max(500).optional() }).optional(),
});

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

  private async get(url: string, signal?: AbortSignal): Promise<unknown> {
    if (!this.connection) throw new ConnectorError('no-connected-tab', ERROR_MESSAGES['no-connected-tab']);
    assertReadOnlyRelativeGet(url);
    const r = await this.transport.get(url, signal);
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
    const rows = unwrap(await this.get(restPlan.lists()));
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
    const list = ListRowSchema.safeParse(unwrap(await this.get(restPlan.list(target.listId))));
    if (!list.success) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const rows = unwrap(await this.get(restPlan.fields(target.listId)));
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
    const top = Math.max(1, Math.min(50, Math.floor(options.top)));
    const fields = options.fieldTypes ?? options.fields.map((internalName) => ({ internalName, type: 'text' as const }));
    const rows = unwrap(await this.get(restPlan.items(target.listId, top + 1, fields), options.signal));
    if (!Array.isArray(rows)) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const items = rows.filter((x): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x));
    return { items: items.slice(0, top), partial: items.length > top };
  }

  disconnect(): Promise<void> {
    this.connection = null;
    this.tenantHost = null;
    return Promise.resolve();
  }
}

export { maskId };
