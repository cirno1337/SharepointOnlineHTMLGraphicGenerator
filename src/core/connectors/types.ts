import type { NativeItem, NativeSharePointListSchema, StudioFieldLike } from '../sharepoint/native';
import type { SharePointTarget } from '../sharepoint/url';

/**
 * Discovery connector contract. Every connector is READ-ONLY and runs with the current user's delegated access.
 * Connectors live on the Studio side of the boundary: nothing here, and no connector state, is ever exported.
 */
export type ConnectorKind = 'browser-bridge' | 'm365-cli' | 'schema-import';
export type SecurityMode = 'same-origin-browser-session' | 'delegated-cli-session' | 'offline-import';

export interface ConnectionIdentity {
  connector: ConnectorKind;
  /** Masked display (a***@example.com). The full UPN is never stored. */
  displayNameMasked?: string;
  tenantAliasMasked?: string;
  hostMasked?: string;
  authenticated: boolean;
  permissionMode: 'delegated' | 'offline';
}

export interface ConnectorProbeResult {
  available: boolean;
  /** Why not, in user terms. */
  reason?: ConnectorErrorCode;
  detail?: string;
  identity?: ConnectionIdentity;
}

export interface SharePointConnectionRequest {
  /** When set, the connector must be signed in as this masked identity or the connection is refused. */
  expectIdentityMasked?: string;
}
export interface SharePointConnection {
  connector: ConnectorKind;
  identity: ConnectionIdentity;
}

export interface SharePointSiteIdentity {
  tenantHost: string;
  siteServerRelativeUrl: string;
}
export interface SharePointListSummary {
  id: string;
  title: string;
  serverRelativeUrl?: string;
  itemCount?: number;
  hidden: boolean;
  baseTemplate?: number;
}
export interface SharePointListIdentity {
  site: SharePointSiteIdentity;
  listId: string;
  title?: string;
}
export interface PreviewOptions {
  /** 1..50 (default 25). */
  top: number;
  /** Internal names to read. Selected fields only. */
  fields: string[];
  /** Studio type of each requested field (lets a connector expand people and lookups). Optional. */
  fieldTypes?: StudioFieldLike[];
  signal?: AbortSignal;
}
export interface NativeSharePointPreview {
  items: NativeItem[];
  /** True when more rows existed than were returned. */
  partial: boolean;
}

export interface SharePointDiscoveryConnector {
  readonly kind: ConnectorKind;
  readonly securityMode: SecurityMode;
  probe(): Promise<ConnectorProbeResult>;
  connect(request: SharePointConnectionRequest): Promise<SharePointConnection>;
  resolveUrl(input: string): Promise<SharePointTarget>;
  listLists(site: SharePointSiteIdentity): Promise<SharePointListSummary[]>;
  getListSchema(target: SharePointListIdentity): Promise<NativeSharePointListSchema>;
  previewItems(target: SharePointListIdentity, options: PreviewOptions): Promise<NativeSharePointPreview>;
  /**
   * Site regional settings and time zone (Browser Bridge REGIONAL_SETTINGS / TIME_ZONE, fixed read-only GETs, minimized
   * in the tab). Optional: connectors without an approved shape do not implement it.
   */
  getRegionalSettings?(site: SharePointSiteIdentity): Promise<SiteRegionalSettings>;
  /**
   * Page titles and paths of one Site Pages library (Browser Bridge SITE_PAGES, D-049; `list.baseTemplate` must be 119).
   * Used only for the same-site link picker; the result is never stored. Optional like getRegionalSettings.
   */
  listSitePages?(site: SharePointSiteIdentity, list: SharePointListSummary): Promise<SitePageRef[]>;
  disconnect(): Promise<void>;
}

/** One page of a Site Pages library, as minimized in the tab: a server-relative .aspx or .html path and its title. */
export interface SitePageRef {
  title?: string;
  fileRef: string;
}

/** Minimized site regional facts as SharePoint returned them (approved properties only). */
export interface SiteRegionalSettings {
  settings: Record<string, unknown>;
  /** null when the time zone could not be read (the profile then has no time zone metadata) */
  timeZone: Record<string, unknown> | null;
}

/** Distinct failure categories. A 403 is never reported as "not found". */
export type ConnectorErrorCode =
  | 'bridge-not-installed'
  | 'no-connected-tab'
  | 'wrong-tenant-tab'
  | 'site-access-denied'
  | 'list-access-denied'
  | 'access-denied'
  | 'list-not-found'
  | 'cli-not-installed'
  | 'cli-signed-out'
  | 'conditional-access'
  | 'schema-loaded-sample-denied'
  | 'unsupported-field-type'
  | 'partial-schema'
  | 'preview-truncated'
  | 'timeout'
  | 'identity-mismatch'
  | 'cancelled'
  | 'output-too-large'
  | 'malformed-output'
  | 'unsupported-operation'
  | 'invalid-input'
  | 'pairing-expired'
  | 'replay'
  | 'companion-unavailable'
  | 'session-expired'
  | 'extension-not-connected'
  | 'extension-paused'
  | 'tab-mismatch'
  | 'sharepoint-session-expired'
  | 'response-too-large'
  | 'bridge-busy'
  | 'unknown';

export class ConnectorError extends Error {
  constructor(
    readonly code: ConnectorErrorCode,
    message: string,
  ) {
    super(message);
    this.name = 'ConnectorError';
  }
}

export const ERROR_MESSAGES: Record<ConnectorErrorCode, string> = {
  'bridge-not-installed': 'The Browser Bridge is not installed.',
  'no-connected-tab': 'No SharePoint tab is connected. Open the list in Edge and connect the tab.',
  'wrong-tenant-tab': 'The connected tab belongs to a different tenant than the requested address.',
  'site-access-denied': 'The signed-in user cannot access this site.',
  'list-access-denied': 'The signed-in user can open the site but not this list.',
  'access-denied': 'Access was denied for the signed-in user.',
  'list-not-found': 'The list was not found at this site.',
  'cli-not-installed': 'The CLI for Microsoft 365 (m365) is not installed.',
  'cli-signed-out': 'The CLI for Microsoft 365 is not signed in.',
  'conditional-access': 'A Conditional Access or MFA policy requires an interactive sign-in. Sign in with the CLI yourself, then retry.',
  'schema-loaded-sample-denied': 'The schema loaded but the sample rows were denied.',
  'unsupported-field-type': 'Some column types are not supported.',
  'partial-schema': 'Only part of the schema could be read.',
  'preview-truncated': 'The preview was truncated at the configured limit.',
  timeout: 'The request timed out.',
  'identity-mismatch': 'The signed-in identity differs from the identity of the current connection.',
  cancelled: 'The operation was cancelled.',
  'output-too-large': 'The response was larger than the allowed size.',
  'malformed-output': 'The response could not be read.',
  'unsupported-operation': 'This connector does not support that operation.',
  'invalid-input': 'The request was not valid.',
  'pairing-expired': 'The pairing window passed. Restart the companion and pair again.',
  replay: 'This pairing was already used by another Studio page. Restart the companion and pair again.',
  'companion-unavailable': 'The local companion is not reachable. Start it and check the port.',
  'session-expired': 'The bridge session ended (idle timeout, maximum session length, or disconnected). Start a new pairing.',
  'extension-not-connected': 'The browser extension is not connected. Open the SharePoint tab, click the extension and connect it with the pairing code.',
  'extension-paused': 'Edge paused the SharePoint connection. Click the extension on the SharePoint tab to reconnect.',
  'tab-mismatch': 'This tab does not match the SharePoint site requested by Studio.',
  'sharepoint-session-expired': 'The SharePoint session in the connected tab has expired, or SharePoint could not be reached. Reload the tab, sign in and connect again.',
  'response-too-large': 'SharePoint returned more data than the bridge allows. Choose fewer fields or a smaller list.',
  'bridge-busy': 'The bridge is still working on a previous request. Wait a moment and try again.',
  unknown: 'The operation failed.',
};
