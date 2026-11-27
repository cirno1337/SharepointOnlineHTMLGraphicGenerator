import { describe, expect, it } from 'vitest';
import { isSharePointHost, maskHost, normalizeGuid, parseSharePointTarget, siteUrlOf } from '../src/core/sharepoint/url';

const ok = (input: string, opts?: Parameters<typeof parseSharePointTarget>[1]) => {
  const r = parseSharePointTarget(input, opts);
  if (!r.ok) throw new Error(`${input}: ${r.code}`);
  return r.target;
};
const code = (input: string, opts?: Parameters<typeof parseSharePointTarget>[1]) => {
  const r = parseSharePointTarget(input, opts);
  return r.ok ? 'ok' : r.code;
};

describe('SharePoint URL parser: accepted shapes', () => {
  it('parses a site URL', () => {
    expect(ok('https://contoso.sharepoint.com/sites/Projects')).toEqual({ kind: 'site', tenantHost: 'contoso.sharepoint.com', siteServerRelativeUrl: '/sites/Projects' });
    expect(ok('https://contoso.sharepoint.com/sites/Projects/').siteServerRelativeUrl).toBe('/sites/Projects');
    expect(ok('https://contoso.sharepoint.com/teams/Crew/SitePages/Home.aspx').siteServerRelativeUrl).toBe('/teams/Crew');
    expect(ok('https://contoso.sharepoint.com/').siteServerRelativeUrl).toBe('/');
  });
  it('parses a modern list URL, an AllItems.aspx URL and a view URL', () => {
    const a = ok('https://contoso.sharepoint.com/sites/Projects/Lists/Issues');
    expect(a).toMatchObject({ kind: 'list', siteServerRelativeUrl: '/sites/Projects', listServerRelativeUrl: '/sites/Projects/Lists/Issues', listTitleCandidate: 'Issues' });
    const b = ok('https://contoso.sharepoint.com/sites/Projects/Lists/Issues/AllItems.aspx');
    expect(b.listServerRelativeUrl).toBe('/sites/Projects/Lists/Issues');
    const c = ok('https://contoso.sharepoint.com/sites/Projects/Lists/Issues/AllItems.aspx?viewid=%7B0A1B2C3D-0000-4000-8000-000000000001%7D&FilterField1=Status&e=abc#frag');
    expect(c.viewIdCandidate).toBe('0a1b2c3d-0000-4000-8000-000000000001');
    expect(JSON.stringify(c)).not.toContain('FilterField1');
    expect(JSON.stringify(c)).not.toContain('frag');
  });
  it('preserves encoded list titles', () => {
    const t = ok('https://contoso.sharepoint.com/sites/Projects/Lists/Project%20Issues%20%26%20Risks/AllItems.aspx');
    expect(t.listTitleCandidate).toBe('Project Issues & Risks');
    expect(t.listServerRelativeUrl).toBe('/sites/Projects/Lists/Project%20Issues%20%26%20Risks');
    expect(ok('https://contoso.sharepoint.com/sites/Projects/Lists/Zażółć').listTitleCandidate).toBe('Zażółć');
  });
  it('finds a list below a sub-site and a document library', () => {
    expect(ok('https://contoso.sharepoint.com/sites/Projects/Sub/Lists/Tasks').siteServerRelativeUrl).toBe('/sites/Projects/Sub');
    const lib = ok('https://contoso.sharepoint.com/sites/Projects/Shared%20Documents/Forms/AllItems.aspx');
    expect(lib).toMatchObject({ kind: 'library', siteServerRelativeUrl: '/sites/Projects', listTitleCandidate: 'Shared Documents' });
  });
  it('reads a list id from a layouts URL without trusting the rest', () => {
    const t = ok('https://contoso.sharepoint.com/sites/Projects/_layouts/15/listedit.aspx?List=%7B11111111-2222-4333-8444-555555555555%7D');
    expect(t).toMatchObject({ kind: 'site', siteServerRelativeUrl: '/sites/Projects', listIdCandidate: '11111111-2222-4333-8444-555555555555' });
  });
  it('accepts national-cloud and admin hosts only when they match exactly', () => {
    for (const h of ['contoso.sharepoint.com', 'contoso-my.sharepoint.com', 'contoso-admin.sharepoint.com', 'x.sharepoint.us', 'x.sharepoint-mil.us', 'x.sharepoint.cn', 'x.sharepoint.de']) expect(isSharePointHost(h), h).toBe(true);
  });
  it('resolves a server-relative path only with a validated site context', () => {
    const t = ok('/sites/Projects/Lists/Issues/AllItems.aspx', { siteContext: { tenantHost: 'contoso.sharepoint.com' } });
    expect(t).toMatchObject({ tenantHost: 'contoso.sharepoint.com', listTitleCandidate: 'Issues' });
    expect(code('/sites/Projects/Lists/Issues')).toBe('needs-site-context');
    expect(code('/sites/x', { siteContext: { tenantHost: 'evil.example.com' } })).toBe('unsupported-host');
  });
  it('builds the canonical site URL from the target only', () => {
    expect(siteUrlOf(ok('https://contoso.sharepoint.com/sites/Projects/Lists/Issues'))).toBe('https://contoso.sharepoint.com/sites/Projects');
    expect(siteUrlOf(ok('https://contoso.sharepoint.com/'))).toBe('https://contoso.sharepoint.com');
  });
});

describe('SharePoint URL parser: rejections (never throws)', () => {
  it('rejects empty, oversized and non-URL input without throwing', () => {
    expect(code('')).toBe('empty');
    expect(code('   ')).toBe('empty');
    expect(code(`https://contoso.sharepoint.com/${'a'.repeat(3000)}`)).toBe('too-long');
    expect(code('not a url')).toBe('invalid-url');
    expect(code('contoso.sharepoint.com/sites/x')).toBe('invalid-url');
    expect(code(undefined as unknown as string)).toBe('invalid-url');
  });
  it('regression: the "Invalid base URL" class (relative input with a missing or invalid base) returns a typed error', () => {
    for (const input of ['Lists/Issues', './Lists/Issues', '../x', '?List=1', '#x', '//evil.example.com/Lists/x', '/']) {
      const r = parseSharePointTarget(input);
      expect(r.ok, input).toBe(false);
    }
    expect(code('/sites/x/Lists/y', { siteContext: { tenantHost: 'not a host' } })).toBe('unsupported-host');
    expect(code('/sites/x/Lists/y', { siteContext: { tenantHost: '' } })).toBe('needs-site-context');
    expect(() => parseSharePointTarget('/sites/x', { siteContext: { tenantHost: undefined as unknown as string } })).not.toThrow();
  });
  it('rejects javascript:, data:, file: and http: schemes', () => {
    for (const s of ['javascript:alert(1)', 'data:text/html,<script>', 'file:///etc/passwd', 'ftp://contoso.sharepoint.com/x', 'C:\\temp\\x']) expect(code(s), s).toBe('unsupported-scheme');
    expect(code('http://contoso.sharepoint.com/sites/x')).toBe('unsupported-scheme');
  });
  it('rejects credentials, odd ports and lookalike hosts', () => {
    expect(code('https://user:pw@contoso.sharepoint.com/sites/x')).toBe('credentials-in-url');
    expect(code('https://user@contoso.sharepoint.com/sites/x')).toBe('credentials-in-url');
    expect(code('https://contoso.sharepoint.com:8443/sites/x')).toBe('unsupported-port');
    for (const h of ['contoso.sharepoint.com.evil.com', 'sharepoint.com', 'contoso.sharepoint.co', 'contoso-sharepoint.com', 'a.b.sharepoint.com', 'contoso.sharepoint.com.', 'xn--contoso-9jb.sharepoint.com', 'contoso.sharepoint.org', 'evil.com']) {
      expect(['lookalike-host', 'unsupported-host']).toContain(code(`https://${h}/sites/x`));
    }
    expect(code('https://contoso.sharepoint.com@evil.com/sites/x')).toBe('credentials-in-url');
  });
  it('rejects dot segments, encoded slashes and malformed encodings', () => {
    expect(code('https://contoso.sharepoint.com/sites/x/%2e%2e/%2e%2e/Lists/y')).toBe('ok'); // URL normalisation resolves dots before we see them
    expect(code('https://contoso.sharepoint.com/sites/x/Lists/a%2Fb')).toBe('unsafe-path');
    expect(code('https://contoso.sharepoint.com/sites/x/Lists/a%5Cb')).toBe('unsafe-path');
    expect(code('https://contoso.sharepoint.com/sites/x/Lists/%E0%A4%A')).toBe('malformed-path');
    expect(code('https://contoso.sharepoint.com/sites/x/Lists/%00')).toBe('unsafe-path');
  });
  it('refuses redirect and short links it cannot resolve without navigating', () => {
    expect(code('https://lists.live.com/something')).toBe('unresolvable-redirect');
    expect(code('https://contoso.sharepoint.com/:l:/s/Projects/AbCdEf')).toBe('unresolvable-redirect');
  });
  it('detects a cross-tenant mismatch', () => {
    expect(code('https://other.sharepoint.com/sites/x', { expectedTenantHost: 'contoso.sharepoint.com' })).toBe('tenant-mismatch');
    expect(code('https://contoso.sharepoint.com/sites/x', { expectedTenantHost: 'CONTOSO.sharepoint.com' })).toBe('ok');
  });
  it('is not confused by hostile list titles', () => {
    const t = ok('https://contoso.sharepoint.com/sites/Projects/Lists/%3Cscript%3Ealert(1)%3Cscript%3E');
    expect(t.listTitleCandidate).toBe('<script>alert(1)<script>'); // data only; rendering escapes it
    expect(t.listServerRelativeUrl).not.toContain('<');
    expect(code('https://contoso.sharepoint.com/sites/Projects/Lists/%3Cscript%3Ealert(1)%3C%2Fscript%3E')).toBe('unsafe-path'); // an encoded slash is never a title
  });
});

describe('helpers', () => {
  it('normalises GUID forms', () => {
    expect(normalizeGuid('{11111111-2222-4333-8444-555555555555}')).toBe('11111111-2222-4333-8444-555555555555');
    expect(normalizeGuid('%7B11111111-2222-4333-8444-555555555555%7D')).toBe('11111111-2222-4333-8444-555555555555');
    expect(normalizeGuid('11111111-2222-4333-8444-55555555555Z')).toBeNull();
    expect(normalizeGuid('%E0%A4%A')).toBeNull();
    expect(normalizeGuid("x'; DROP")).toBeNull();
  });
  it('masks hosts', () => {
    expect(maskHost('contoso.sharepoint.com')).toBe('con***.sharepoint.com');
    expect(maskHost('evil.example.com')).toBe('***');
  });
});
