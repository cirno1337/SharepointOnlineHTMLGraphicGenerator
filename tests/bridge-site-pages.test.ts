import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import { readOpOf, restPlan, SITE_PAGES_BASE_TEMPLATE } from '../src/core/bridge/allowlist';
import { isSitePageRef, validateJob, validateResult } from '../src/core/bridge/minimized';
import { ConnectorError, type SharePointListSummary } from '../src/core/connectors/types';
import { isSafeHref } from '../src/core/project';
import { buildSiteLinks, linkableLibraries, sitePagesLibraries } from '../src/core/sharepoint/siteLinks';
import { FIXTURE_HOST } from './dataFixtures';
import { closeAll, makeExtension, makeStudio, runReader, startCompanion } from './bridgeHarness';

/** Browser Bridge SITE_PAGES (v0.7, D-049): one fixed, read-only GET per Site Pages library, minimized in the tab. */
afterEach(closeAll);
const GUID = '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0';
const PLAN = `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType&$top=200`;
const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
const pagesLib: SharePointListSummary = { id: GUID, title: 'Site Pages', hidden: false, baseTemplate: SITE_PAGES_BASE_TEMPLATE, serverRelativeUrl: '/sites/Projects/SitePages' };
const job = (op: string, plan: string, extra: Record<string, unknown> = {}) => ({ jobId: 'job_abcdefghijklmnop', op, sitePath: '/sites/Projects', plan, personFields: [], lookupFields: [], ...extra });
const refused = (f: () => unknown) => {
  try {
    f();
    return false;
  } catch (e) {
    return e instanceof ConnectorError && e.code === 'invalid-input';
  }
};

/** A full SharePoint items response: pages, a folder, a non-page file, hostile paths and people fields. */
const ITEMS = {
  value: [
    { Title: 'Home', FileRef: '/sites/Projects/SitePages/Home.aspx', FSObjType: 0, Author: { Title: 'Pat', EMail: 'pat@example.com' }, EditorId: 7, Id: 1, Modified: '2026-12-01' },
    { Title: 'Team news', FileRef: '/sites/Projects/SitePages/Team News.aspx', FSObjType: 0, AuthorId: 3 },
    { Title: 'Templates', FileRef: '/sites/Projects/SitePages/Templates', FSObjType: 1 },
    { Title: 'Logo', FileRef: '/sites/Projects/SitePages/logo.png', FSObjType: 0 },
    { Title: 'Traversal', FileRef: '/sites/Projects/SitePages/../../Other/x.aspx', FSObjType: 0 },
    { Title: 'Encoded', FileRef: '/sites/Projects/SitePages/%2e%2e/x.aspx', FSObjType: 0 },
    { Title: 'Absolute', FileRef: 'https://evil.example/x.aspx', FSObjType: 0 },
    { Title: 'Protocol-relative', FileRef: '//evil.example/x.aspx', FSObjType: 0 },
    { Title: 'Query', FileRef: '/sites/Projects/SitePages/a.aspx?x=1', FSObjType: 0 },
    { Title: 'Studio report', FileRef: '/sites/Projects/SitePages/studio-report.html', FSObjType: 0, Editor: { EMail: 'pat@example.com' } },
    { Title: 'Board', FileRef: '/sites/Projects/SitePages/BOARD.HTML', FSObjType: 0 },
    { Title: 'Old', FileRef: '/sites/Projects/SitePages/old.htm', FSObjType: 0 },
    { Title: 'Script', FileRef: '/sites/Projects/SitePages/x.html.js', FSObjType: 0 },
    { Title: 'Archive', FileRef: '/sites/Projects/SitePages/archive.html', FSObjType: 1 },
    { FileRef:'/sites/Projects/SitePages/Untitled.aspx', FSObjType: '0', UserPrincipalName: 'pat@example.com' },
  ],
};

const EXPECTED_PAGES: { fileRef: string; title?: string }[] = [
  { fileRef: '/sites/Projects/SitePages/Home.aspx', title: 'Home' },
  { fileRef: '/sites/Projects/SitePages/Team News.aspx', title: 'Team news' },
  { fileRef: '/sites/Projects/SitePages/studio-report.html', title: 'Studio report' },
  { fileRef: '/sites/Projects/SitePages/BOARD.HTML', title: 'Board' },
  { fileRef: '/sites/Projects/SitePages/Untitled.aspx' },
];

describe('allow-list: one fixed shape around a list GUID', () => {
  it('restPlan builds exactly the approved string and readOpOf maps it to SITE_PAGES only', () => {
    expect(restPlan.sitePages(GUID.toUpperCase())).toBe(PLAN);
    expect(readOpOf(PLAN)).toBe('SITE_PAGES');
    expect(validateJob(job('SITE_PAGES', PLAN)).op).toBe('SITE_PAGES');
    expect(refused(() => validateJob(job('LIST_ITEMS_PREVIEW', PLAN)))).toBe(true);
    expect(refused(() => validateJob(job('SITE_PAGES', PLAN, { method: 'POST' })))).toBe(true);
    expect(refused(() => restPlan.sitePages('not-a-guid'))).toBe(true);
  });

  it('rejects every variant: other fields, $expand, $filter, other $top, GUID forms, absolute URLs, encoding tricks', () => {
    const bad = [
      `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType,Author/EMail&$top=200`,
      `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType&$top=200&$expand=Author`,
      `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType&$top=200&$filter=FSObjType eq 0`,
      `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType&$top=5000`,
      `/_api/web/lists(guid'${GUID}')/items?$select=*&$top=200`,
      `/_api/web/lists(guid'${GUID}')/items?$top=200&$select=Title,FileRef,FSObjType`,
      `/_api/web/lists(guid'${GUID.toUpperCase()}')/items?$select=Title,FileRef,FSObjType&$top=200`,
      `/_api/web/lists('${GUID}')/items?$select=Title,FileRef,FSObjType&$top=200`,
      `/_api/web/lists/getbytitle('Site Pages')/items?$select=Title,FileRef,FSObjType&$top=200`,
      `https://contoso.sharepoint.com${PLAN}`,
      `//contoso.sharepoint.com${PLAN}`,
      `${PLAN}&x=1`,
      `${PLAN}%26$expand=Author`,
      PLAN.replace('/_api/web/', '/_api/web/%2e%2e/web/'),
      `/_api/web/lists(guid'${GUID}')/items?$select=Title,FileRef,FSObjType&$top=200/../../currentuser`,
    ];
    for (const u of bad) expect(readOpOf(u), u).toBeNull();
  });
});

describe('minimization in the tab and re-validation', () => {
  it('keeps only .aspx and .html files with safe server-relative paths and their titles; people and ids stay in the tab', async () => {
    const page = { calls: [] as { path: string; init: RequestInit | undefined }[], respond: () => ({ status: 200, body: ITEMS }) };
    const out = JSON.parse(await runReader(page, { jobId: 'job_abcdefghijklmnop', op: 'SITE_PAGES', path: `/sites/Projects${PLAN}`, personFields: [], lookupFields: [] })) as { ok: boolean; data: { value: Record<string, unknown>[] } };
    expect(out.ok).toBe(true);
    expect(out.data.value).toEqual(EXPECTED_PAGES.map((p) => (p.title ? { FileRef: p.fileRef, Title: p.title } : { FileRef: p.fileRef })));
    const text = JSON.stringify(out);
    for (const leak of ['pat@example.com', 'Pat', 'Author', 'Editor', 'Modified', 'logo.png', 'evil.example', '..', '%2e', 'old.htm', 'x.html.js', 'archive.html']) expect(text, leak).not.toContain(leak);
    for (const c of page.calls) expect(c.init).toMatchObject({ method: 'GET', credentials: 'same-origin', redirect: 'error' });
  });

  it('the wire schema is strict: an Author/Editor key, a folder path or a traversal path is refused', () => {
    const j = { jobId: 'job_abcdefghijklmnop', op: 'SITE_PAGES' as const };
    const send = (data: unknown) => validateResult(j, JSON.stringify({ ok: true, jobId: j.jobId, op: j.op, status: 200, data }));
    expect(send({ value: [{ FileRef: '/sites/P/SitePages/Home.aspx', Title: 'Home' }] })).toMatchObject({ ok: true });
    expect(send({ value: [{ FileRef: '/sites/P/SitePages/report.html', Title: 'Report' }] })).toMatchObject({ ok: true });
    expect(isSitePageRef('/sites/P/SitePages/report.html')).toBe(true);
    expect(isSitePageRef('/sites/P/SitePages/Report.HTML')).toBe(true);
    expect(isSitePageRef('/sites/P/SitePages/old.htm')).toBe(false);
    expect(isSitePageRef('/sites/P/SitePages/x.html.js')).toBe(false);
    for (const bad of [
      { value: [{ FileRef: '/sites/P/SitePages/old.htm' }] },
      { value: [{ FileRef: '/sites/P/SitePages/x.html.js' }] },
      { value: [{ FileRef: '/sites/P/SitePages/Home.aspx', Author: 'pat@example.com' }] },
      { value: [{ FileRef: '/sites/P/SitePages/Home.aspx', EditorId: 3 }] },
      { value: [{ FileRef: '/sites/P/SitePages/Folder' }] },
      { value: [{ FileRef: '/sites/P/../x.aspx' }] },
      { value: [{ FileRef: 'https://evil.example/x.aspx' }] },
      { value: [], extra: 1 },
      { value: Array.from({ length: 201 }, (_, i) => ({ FileRef: `/sites/P/SitePages/p${i}.aspx` })) },
    ])
      expect(() => send(bad)).toThrow(ConnectorError);
    expect(isSitePageRef('/sites/P/SitePages/a\u0007.aspx')).toBe(false);
  });
});

describe('site links for the editor', () => {
  it('encodes paths, suggests document libraries (101) by their AllItems view only, omits the Site Pages root, dedupes, and every href passes isSafeHref', () => {
    const lists: SharePointListSummary[] = [
      pagesLib,
      { id: 'a', title: 'Documents', hidden: false, baseTemplate: 101, serverRelativeUrl: '/sites/Projects/Shared Documents' },
      { id: 'b', title: 'Issues', hidden: false, baseTemplate: 100, serverRelativeUrl: '/sites/Projects/Lists/Issues' },
      { id: 'c', title: 'Style Library', hidden: true, baseTemplate: 101, serverRelativeUrl: '/sites/Projects/Style Library' },
    ];
    expect(sitePagesLibraries(lists).map((l) => l.id)).toEqual([GUID]);
    expect(linkableLibraries(lists).map((l) => l.title)).toEqual(['Documents']);
    const links = buildSiteLinks(lists, [
      { fileRef: '/sites/Projects/SitePages/studio report.html', title: 'Studio report' },
      { fileRef: '/sites/Projects/SitePages/Team News.aspx', title: 'Team news' },
      { fileRef: '/sites/Projects/SitePages/Home.aspx', title: 'Home' },
      { fileRef: '/sites/Projects/SitePages/Home.aspx', title: 'Duplicate' },
      { fileRef: '/sites/P/../x.aspx' },
    ]);
    expect(links).toEqual([
      { kind: 'page', label: 'Home', href: '/sites/Projects/SitePages/Home.aspx' },
      { kind: 'page', label: 'Studio report', href: '/sites/Projects/SitePages/studio%20report.html' },
      { kind: 'page', label: 'Team news', href: '/sites/Projects/SitePages/Team%20News.aspx' },
      { kind: 'library', label: 'Documents', href: '/sites/Projects/Shared%20Documents/Forms/AllItems.aspx' },
    ]);
    for (const l of links) expect(isSafeHref(l.href)).toBe(true);
    const hrefs = links.map((l) => l.href);
    for (const root of ['/sites/Projects/SitePages', '/sites/Projects/Shared%20Documents']) expect(hrefs).not.toContain(root);
  });
});

describe('end to end through the companion and the extension', () => {
  it('Studio receives page titles and paths only; a non-Site-Pages list is refused before any request', async () => {
    const comp = await startCompanion({ pollHoldMs: 150, jobTimeoutMs: 3000 });
    const ext = makeExtension(comp, { page: { calls: [], respond: (p: string) => (p.includes('FSObjType') ? { status: 200, body: ITEMS } : undefined) } });
    expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
    const studio = makeStudio(comp);
    await studio.connector.connect({});
    const pages = await studio.connector.listSitePages(site, pagesLib);
    expect(pages).toEqual(EXPECTED_PAGES);
    expect(ext.page.calls.map((c) => c.path)).toEqual([`/sites/Projects${PLAN}`]);
    let code = '';
    try {
      await studio.connector.listSitePages(site, { ...pagesLib, baseTemplate: 100 });
    } catch (e) {
      code = e instanceof ConnectorError ? e.code : 'other';
    }
    expect(code).toBe('invalid-input');
    expect(ext.page.calls).toHaveLength(1);
    await ext.session.disconnect();
  });
});

describe('extension manifest unchanged (M5-RB-10)', () => {
  it('permissions stay activeTab, scripting and http://127.0.0.1/* only', () => {
    const m = JSON.parse(readFileSync('browser-bridge-extension/public/manifest.json', 'utf8')) as { permissions?: string[]; host_permissions?: string[]; content_scripts?: unknown; externally_connectable?: unknown };
    expect(m.permissions).toEqual(['activeTab', 'scripting']);
    expect(m.host_permissions).toEqual(['http://127.0.0.1/*']);
    expect(m.content_scripts).toBeUndefined();
    expect(m.externally_connectable).toBeUndefined();
  });
});
