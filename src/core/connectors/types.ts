import type { NativeItem, NativeSharePointListSchema } from '../sharepoint/native';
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
  disconnect(): Promise<void>;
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
  unknown: 'The operation failed.',
};
