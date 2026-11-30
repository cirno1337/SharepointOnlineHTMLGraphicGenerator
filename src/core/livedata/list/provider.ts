import type { DataSource } from '../../data/types';
import { LIST_EXPOSURE_NOTICE, LIST_LIVE_ACKNOWLEDGEMENT, LIST_LIVE_CONTRACT_REVISION, LIST_LIVE_WARNING, LIST_PERMISSION_NOTICE, LIST_PROJECTION_NOTICE, LIST_SPITEMURL_PREFIX, LIST_VOLUME_NOTICE } from './constants';

/**
 * EXPERIMENTAL SharePointListLiveProvider (contract observed-2026-11-list-r1, TENANT_OBSERVED_ONCE). Transport plus
 * a manifest compiler: it never calls SharePoint, REST or Graph. OFF unless the build sets
 * VITE_EXPERIMENTAL_LIST_LIVE=true. Emits only the minimum observed manifest entry: kind, spItemUrl, webUrl, listId.
 * No label, no authoring marker, no sharing link, no credentials.
 */
export interface ListManifestEntry {
  kind: 'list';
  spItemUrl: string;
  webUrl: string;
  listId: string;
}

export interface SharePointListLiveSource {
  kind: 'sharepoint-list-livedata';
  capability: 'experimental';
  contractRevision: typeof LIST_LIVE_CONTRACT_REVISION;
  dataSourceId: string;
  webUrl: string;
  listId: string;
  spItemUrl: string;
  approvedFieldInternalNames: string[];
  lastValidatedAt?: string;
}

export interface ListLiveIssue {
  severity: 'error' | 'warning';
  code: string;
  message: string;
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const WEB_URL = /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/(?:sites|teams)\/[A-Za-z0-9_.~%-]+(?:\/[A-Za-z0-9_.~%-]+){0,4}$/i;

export function isListLiveEnabled(env: { VITE_EXPERIMENTAL_LIST_LIVE?: string } | undefined): boolean {
  return env?.VITE_EXPERIMENTAL_LIST_LIVE === 'true';
}

/** The observed key shape: `list:<webUrl>/<listId>` (webUrl without a trailing slash, list id lower-case). */
export function listSpItemUrl(webUrl: string, listId: string): string {
  return `${LIST_SPITEMURL_PREFIX}${webUrl.replace(/\/+$/, '')}/${listId.toLowerCase()}`;
}

export function isValidListManifestEntry(e: unknown): e is ListManifestEntry {
  if (!e || typeof e !== 'object' || Array.isArray(e)) return false;
  const o = e as Record<string, unknown>;
  if (Object.keys(o).sort().join(',') !== 'kind,listId,spItemUrl,webUrl') return false;
  if (o.kind !== 'list' || typeof o.webUrl !== 'string' || typeof o.listId !== 'string' || typeof o.spItemUrl !== 'string') return false;
  return WEB_URL.test(o.webUrl) && GUID.test(o.listId) && o.spItemUrl === listSpItemUrl(o.webUrl, o.listId);
}

export function compileListManifestEntry(source: DataSource): ListManifestEntry | null {
  const l = source.live;
  if (!l || !WEB_URL.test(l.webUrl) || !GUID.test(l.listId)) return null;
  const webUrl = l.webUrl.replace(/\/+$/, '');
  const listId = l.listId.toLowerCase();
  return { kind: 'list', spItemUrl: listSpItemUrl(webUrl, listId), webUrl, listId };
}

export function toListLiveSource(source: DataSource, approved: string[]): SharePointListLiveSource | null {
  const e = compileListManifestEntry(source);
  if (!e) return null;
  return { kind: 'sharepoint-list-livedata', capability: 'experimental', contractRevision: LIST_LIVE_CONTRACT_REVISION, dataSourceId: source.id, webUrl: e.webUrl, listId: e.listId, spItemUrl: e.spItemUrl, approvedFieldInternalNames: [...approved], ...(source.live?.lastValidatedAt ? { lastValidatedAt: source.live.lastValidatedAt } : {}) };
}

/** Diagnostics never show the tenant host, site path or list id in full. */
export function maskListLive(webUrl: string, listId: string): string {
  const host = /^https:\/\/([^/]+)/.exec(webUrl)?.[1] ?? '';
  const masked = host ? `${host.slice(0, 3)}***.sharepoint.com` : '***';
  return `${masked}/…/${listId.slice(0, 4)}…`;
}

export function validateListLiveSource(source: DataSource): ListLiveIssue[] {
  const out: ListLiveIssue[] = [];
  const l = source.live;
  if (!l) return [{ severity: 'error', code: 'list-live-not-configured', message: `The data source "${source.displayName}" is not configured for List LiveData.` }];
  if (!WEB_URL.test(l.webUrl)) out.push({ severity: 'error', code: 'list-live-web-url', message: 'The site address must be https://<tenant>.sharepoint.com/sites/<name>.' });
  if (!GUID.test(l.listId)) out.push({ severity: 'error', code: 'list-live-list-id', message: 'The list id must be a GUID.' });
  if (!l.acknowledgedExperimental) out.push({ severity: 'error', code: 'list-live-unacknowledged', message: `Acknowledge the List LiveData statement in the data source settings before exporting: ${LIST_LIVE_ACKNOWLEDGEMENT}` });
  out.push({ severity: 'warning', code: 'list-live-experimental', message: LIST_LIVE_WARNING });
  out.push({ severity: 'warning', code: 'list-live-projection', message: LIST_PROJECTION_NOTICE });
  out.push({ severity: 'warning', code: 'list-live-exposure', message: LIST_EXPOSURE_NOTICE });
  out.push({ severity: 'warning', code: 'list-live-volume', message: LIST_VOLUME_NOTICE });
  out.push({ severity: 'warning', code: 'list-live-permissions', message: LIST_PERMISSION_NOTICE });
  out.push({ severity: 'warning', code: 'list-live-identifiers', message: 'The site address and list id are written into the exported page and the project file. Treat both as tenant-sensitive.' });
  return out;
}
