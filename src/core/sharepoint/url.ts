/**
 * Defensive SharePoint Online URL parser (design time). It never navigates, never fetches and never
 * calls `new URL(relative, base)` with an unvalidated base (that pattern threw "Invalid base URL").
 * Every failure is a typed result, never an exception.
 */
export interface SharePointTarget {
  kind: 'site' | 'list' | 'library';
  tenantHost: string;
  /** "/" for the root site, otherwise "/sites/x" (possibly with sub-site segments before /Lists/). */
  siteServerRelativeUrl: string;
  listServerRelativeUrl?: string;
  listTitleCandidate?: string;
  viewIdCandidate?: string;
  listIdCandidate?: string;
}

export type UrlErrorCode =
  | 'empty'
  | 'too-long'
  | 'invalid-url'
  | 'unsupported-scheme'
  | 'credentials-in-url'
  | 'unsupported-host'
  | 'lookalike-host'
  | 'unsupported-port'
  | 'malformed-path'
  | 'unsafe-path'
  | 'needs-site-context'
  | 'unresolvable-redirect'
  | 'tenant-mismatch';

export type ParseResult = { ok: true; target: SharePointTarget } | { ok: false; code: UrlErrorCode; message: string };

export interface ParseOptions {
  /** Needed for server-relative input such as "/sites/x/Lists/Issues". */
  siteContext?: { tenantHost: string };
  /** When set, a different tenant host is an error (no silent cross-tenant switch). */
  expectedTenantHost?: string;
}

const MAX_URL = 2048;
/** tenant.sharepoint.com plus the national clouds. Exactly one DNS label before the suffix. */
const HOST_RE = /^([a-z0-9][a-z0-9-]{0,62})(?:-admin|-my)?\.(sharepoint\.com|sharepoint\.us|sharepoint-mil\.us|sharepoint\.cn|sharepoint\.de)$/;
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const STOP_SEGMENTS = new Set(['forms', '_layouts', '_api', 'sitepages', '_vti_bin']);

const fail = (code: UrlErrorCode, message: string): ParseResult => ({ ok: false, code, message });

export function isSharePointHost(host: string): boolean {
  return HOST_RE.test(host.toLowerCase());
}

export function isGuid(s: string): boolean {
  return GUID_RE.test(s);
}

/** Normalises "{GUID}" / "%7BGUID%7D" / bare GUID to a lower-case bare GUID, or null. */
export function normalizeGuid(raw: string): string | null {
  let s = raw.trim();
  try {
    s = decodeURIComponent(s);
  } catch {
    return null;
  }
  s = s.replace(/^\{/, '').replace(/\}$/, '');
  return GUID_RE.test(s) ? s.toLowerCase() : null;
}

function decodeSegments(path: string): string[] | null {
  const out: string[] = [];
  for (const raw of path.split('/')) {
    if (raw === '') continue;
    let seg: string;
    try {
      seg = decodeURIComponent(raw);
    } catch {
      return null;
    }
    out.push(seg);
  }
  return out;
}

function unsafeSegment(seg: string): boolean {
  // eslint-disable-next-line no-control-regex
  return seg === '.' || seg === '..' || /[\\/\u0000-\u001f\u007f]/.test(seg);
}

function buildFromPath(tenantHost: string, pathname: string, search: URLSearchParams): ParseResult {
  const segs = decodeSegments(pathname);
  if (!segs) return fail('malformed-path', 'The path contains a malformed percent-encoding.');
  if (segs.some(unsafeSegment)) return fail('unsafe-path', 'The path contains dot segments, slashes or control characters.');

  const viewRaw = search.get('View') ?? search.get('view') ?? search.get('viewid') ?? search.get('ViewId');
  const listRaw = search.get('List') ?? search.get('list') ?? search.get('ListId') ?? search.get('listid');
  const viewIdCandidate = viewRaw ? (normalizeGuid(viewRaw) ?? undefined) : undefined;
  const listIdCandidate = listRaw ? (normalizeGuid(listRaw) ?? undefined) : undefined;

  const lower = segs.map((s) => s.toLowerCase());
  const enc = (parts: string[]) => (parts.length ? `/${parts.map(encodeURIComponent).join('/')}` : '/');
  const rootSite = (parts: string[]): string[] => (parts.length >= 2 && (lower[0] === 'sites' || lower[0] === 'teams') ? parts.slice(0, 2) : []);

  const listsAt = lower.indexOf('lists');
  if (listsAt >= 0 && segs[listsAt + 1] !== undefined && !STOP_SEGMENTS.has(lower[listsAt + 1] as string)) {
    const siteParts = segs.slice(0, listsAt);
    const title = segs[listsAt + 1] as string;
    return {
      ok: true,
      target: {
        kind: 'list',
        tenantHost,
        siteServerRelativeUrl: enc(siteParts),
        listServerRelativeUrl: enc([...siteParts, 'Lists', title]),
        listTitleCandidate: title,
        ...(viewIdCandidate ? { viewIdCandidate } : {}),
        ...(listIdCandidate ? { listIdCandidate } : {}),
      },
    };
  }

  const formsAt = lower.indexOf('forms');
  if (formsAt > 0) {
    // Document library view: .../<Library>/Forms/AllItems.aspx (the sub-site boundary cannot be known: first two segments for /sites and /teams)
    const lib = segs[formsAt - 1] as string;
    const base = rootSite(segs);
    const siteParts = base.length && formsAt - 1 >= base.length ? base : [];
    return {
      ok: true,
      target: {
        kind: 'library',
        tenantHost,
        siteServerRelativeUrl: enc(siteParts),
        listServerRelativeUrl: enc(segs.slice(0, formsAt)),
        listTitleCandidate: lib,
        ...(viewIdCandidate ? { viewIdCandidate } : {}),
        ...(listIdCandidate ? { listIdCandidate } : {}),
      },
    };
  }

  // Site URL, optionally followed by a page (".aspx") or a layouts path: keep only the site part.
  let end = segs.length;
  for (let i = 0; i < segs.length; i++) {
    if (STOP_SEGMENTS.has(lower[i] as string) || /\.aspx$/i.test(segs[i] as string)) {
      end = i;
      break;
    }
  }
  const siteParts = segs.slice(0, end);
  return {
    ok: true,
    target: {
      kind: 'site',
      tenantHost,
      siteServerRelativeUrl: enc(siteParts),
      ...(listIdCandidate ? { listIdCandidate } : {}),
    },
  };
}

export function parseSharePointTarget(input: string, options: ParseOptions = {}): ParseResult {
  if (typeof input !== 'string') return fail('invalid-url', 'Enter a SharePoint site or list URL.');
  const text = input.trim();
  if (text === '') return fail('empty', 'Enter a SharePoint site or list URL.');
  if (text.length > MAX_URL) return fail('too-long', 'The URL is too long.');
  // eslint-disable-next-line no-control-regex
  if (/[\u0000-\u001f\u007f\s]/.test(text)) return fail('invalid-url', 'The URL contains spaces or control characters. Use percent-encoding.');

  // Server-relative path: needs a known tenant host. Never resolved against an unvalidated base.
  if (text.startsWith('/') && !text.startsWith('//')) {
    const host = options.siteContext?.tenantHost?.toLowerCase();
    if (!host) return fail('needs-site-context', 'A server-relative path needs a site URL for context. Paste the full URL instead.');
    if (!isSharePointHost(host)) return fail('unsupported-host', 'The site context is not a SharePoint Online host.');
    const q = text.indexOf('?');
    const h = text.indexOf('#');
    const cut = Math.min(q < 0 ? text.length : q, h < 0 ? text.length : h);
    const search = new URLSearchParams(q >= 0 ? text.slice(q + 1, h >= 0 && h > q ? h : text.length) : '');
    return checkTenant(buildFromPath(host, text.slice(0, cut), search), options);
  }

  if (!/^[a-z][a-z0-9+.-]*:/i.test(text)) {
    return fail('invalid-url', 'This is not a URL. Paste a full https:// SharePoint address or a server-relative path.');
  }
  let url: URL;
  try {
    url = new URL(text); // absolute input only: no base argument is ever used
  } catch {
    return fail('invalid-url', 'The URL could not be parsed.');
  }
  if (url.protocol !== 'https:') return fail('unsupported-scheme', 'Only https:// addresses are supported.');
  if (url.username !== '' || url.password !== '') return fail('credentials-in-url', 'The URL must not contain a user name or password.');
  if (url.port !== '' && url.port !== '443') return fail('unsupported-port', 'Only the default HTTPS port is supported.');

  const host = url.hostname.toLowerCase();
  if (host.endsWith('.')) return fail('lookalike-host', 'The host name must not end with a dot.');
  if (host.includes('xn--') || /[^a-z0-9.-]/.test(host)) return fail('lookalike-host', 'The host name uses non-ASCII or encoded characters.');
  if (host === 'lists.live.com' || host.endsWith('.lists.microsoft.com')) {
    return fail('unresolvable-redirect', 'Microsoft Lists links cannot be resolved without navigating. Open the list from SharePoint and paste that address.');
  }
  if (!isSharePointHost(host)) {
    const looksLike = /sharepoint\./.test(host);
    return fail(looksLike ? 'lookalike-host' : 'unsupported-host', 'This is not a SharePoint Online host (for example tenant.sharepoint.com).');
  }
  if (/^\/:[a-z]:\//i.test(url.pathname)) {
    return fail('unresolvable-redirect', 'Sharing short links cannot be resolved without navigating. Open the list and paste its address bar URL.');
  }
  return checkTenant(buildFromPath(host, url.pathname, url.searchParams), options);
}

function checkTenant(r: ParseResult, options: ParseOptions): ParseResult {
  if (!r.ok) return r;
  const expected = options.expectedTenantHost?.toLowerCase();
  if (expected && r.target.tenantHost !== expected) {
    return fail('tenant-mismatch', 'This address belongs to a different tenant than the current connection. Reconnect explicitly to use it.');
  }
  return r;
}

/** Canonical https URL of the site. Built only from a validated target. */
export function siteUrlOf(target: Pick<SharePointTarget, 'tenantHost' | 'siteServerRelativeUrl'>): string {
  return `https://${target.tenantHost}${target.siteServerRelativeUrl === '/' ? '' : target.siteServerRelativeUrl}`;
}

/** Masked host for logs and reports: "con***.sharepoint.com". */
export function maskHost(host: string): string {
  const m = HOST_RE.exec(host.toLowerCase());
  if (!m) return '***';
  const label = m[1] as string;
  return `${label.slice(0, 3)}***.${m[2]}`;
}
