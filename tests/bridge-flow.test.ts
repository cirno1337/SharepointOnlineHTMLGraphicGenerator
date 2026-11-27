import { afterEach, describe, expect, it } from 'vitest';
import { createPairing, STUDIO_OPERATIONS } from '../src/core/bridge/protocol';
import { ConnectorError } from '../src/core/connectors/types';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { TAB_MISMATCH_MESSAGE } from '../browser-bridge-extension/src/bridgeSession';
import { FIXTURE_HOST, FIXTURE_LIST_ID } from './dataFixtures';
import { closeAll, EXT_ORIGIN, makeExtension, makeStudio, nodeFetch, startCompanion, STUDIO_ORIGIN, tick, TAB_URL, servers } from './bridgeHarness';

afterEach(closeAll);

const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
const target = { site, listId: FIXTURE_LIST_ID };

async function connected(o: Parameters<typeof makeExtension>[1] = {}, c?: Parameters<typeof startCompanion>[0]) {
  const comp = await startCompanion({ pollHoldMs: 150, jobTimeoutMs: 3000, ...(c ?? {}) });
  const ext = makeExtension(comp, o);
  const r = await ext.session.connect(comp.code, 1);
  return { comp, ext, r, studio: makeStudio(comp) };
}

async function code(p: Promise<unknown>): Promise<string> {
  try {
    await p;
    return 'no-error';
  } catch (e) {
    return e instanceof ConnectorError ? e.code : `other:${String(e)}`;
  }
}

describe('Browser Bridge end to end (real companion, real injected reader in a sandbox, fake SharePoint)', () => {
  it('reads lists, schema and a 25 row preview through the extension, minimized, GET only, same origin', async () => {
    const { ext, r, studio } = await connected();
    expect(r).toEqual({ ok: true });
    const { connector } = studio;
    const probe = await connector.connect({});
    expect(probe.identity).toMatchObject({ connector: 'browser-bridge', hostMasked: 'con***.sharepoint.com', permissionMode: 'delegated' });

    const lists = await connector.listLists(site);
    expect(lists.map((l) => l.title)).toEqual(['Issues', 'Hidden list']);
    const native = await connector.getListSchema(target);
    const schema = normalizeListSchema(native, { connectionAlias: 'edge', now: () => '2026-11-27T00:00:00.000Z' });
    expect(schema.fields.length).toBeGreaterThan(10);
    const inc = schema.fields.filter((f) => !f.system && !f.hidden).map((f) => f.internalName);
    const prev = await connector.previewItems(target, { top: 25, fields: inc, fieldTypes: schema.fields.filter((f) => inc.includes(f.internalName)) });
    expect(prev.items).toHaveLength(25);
    expect(prev.partial).toBe(true);
    const { records } = normalizeItems(prev.items, schema, inc, 25);
    expect(records).toHaveLength(25);
    expect(records[0]!.values.Author).toBe('Alex Example');

    // everything the tab did: GET, same origin (a path), JSON Accept, session credentials only
    expect(ext.page.calls.length).toBe(4);
    for (const c of ext.page.calls) {
      expect(c.path.startsWith('/sites/Projects/_api/')).toBe(true);
      expect(c.path).not.toMatch(/^[a-z]+:|^\/\//i);
      expect(c.init).toMatchObject({ method: 'GET', credentials: 'same-origin', redirect: 'error', headers: { Accept: 'application/json;odata=nometadata' } });
      expect(c.init).not.toHaveProperty('body');
    }
    // nothing outside the minimized contract reached Studio
    const all = JSON.stringify({ lists, native, prev });
    for (const leak of ['secret description', 'pat@example.com', 'CustomFormatter', 'private note', 'not requested', 'EffectiveBasePermissions', 'odata.etag']) expect(all).not.toContain(leak);
    await ext.session.disconnect();
  });

  it('reports an extension that is not connected without any request reaching SharePoint', async () => {
    const comp = await startCompanion({ pollHoldMs: 100 });
    const { connector, transport } = makeStudio(comp);
    expect(await code(connector.connect({}))).toBe('no-connected-tab');
    // first signed Studio request establishes the Studio side; then a job without an extension is refused
    await transport.sessionStatus();
    expect(await code(transport.get("/_api/web/lists?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=500", undefined, { siteServerRelativeUrl: '/sites/Projects', personFields: [], lookupFields: [] }))).toBe('extension-not-connected');
  });

  it('refuses a tab on another SharePoint site or a lookalike host and never injects', async () => {
    for (const url of ['https://fabrikam.sharepoint.com/sites/x/SitePages/Home.aspx', 'https://contoso.sharepoint.com.evil.example/sites/x', 'https://user:pw@contoso.sharepoint.com/sites/x', 'http://contoso.sharepoint.com/sites/x', 'https://evil.example/contoso.sharepoint.com', 'about:blank']) {
      const comp = await startCompanion({ pollHoldMs: 100 });
      const ext = makeExtension(comp, { tabUrl: url });
      const r = await ext.session.connect(comp.code, 1);
      expect(r.ok).toBe(false);
      expect(ext.executed).toHaveLength(0);
      expect(ext.page.calls).toHaveLength(0);
      expect(comp.broker.status().extensionConnected).toBe(false);
    }
    const comp = await startCompanion();
    const ext = makeExtension(comp, { tabUrl: 'https://fabrikam.sharepoint.com/sites/x/SitePages/Home.aspx' });
    expect(await ext.session.connect(comp.code, 1)).toEqual({ ok: false, message: TAB_MISMATCH_MESSAGE });
  });

  it('stops using a tab that navigated to another host after the grant', async () => {
    const { ext, studio } = await connected();
    await studio.connector.connect({});
    ext.tabUrl.current = 'https://fabrikam.sharepoint.com/sites/Other/SitePages/Home.aspx';
    expect(await code(studio.connector.listLists(site))).toBe('tab-mismatch');
    expect(ext.executed).toHaveLength(0);
    ext.tabUrl.current = undefined;
    expect(await code(studio.connector.listLists(site))).toBe('tab-mismatch');
    await ext.session.disconnect();
  });

  it('maps SharePoint and tab failures to distinct errors (no indefinite retries)', async () => {
    const cases: [string, NonNullable<Parameters<typeof makeExtension>[1]>['page'], string][] = [
      ['401 session expired', { calls: [], respond: () => ({ status: 401 }) }, 'sharepoint-session-expired'],
      ['redirect / network failure', { calls: [], respond: () => ({ status: 0, throws: true }) }, 'sharepoint-session-expired'],
      ['403 site', { calls: [], respond: () => ({ status: 403 }) }, 'site-access-denied'],
      ['404 list', { calls: [], respond: () => ({ status: 404 }) }, 'list-not-found'],
      ['malformed JSON', { calls: [], respond: () => ({ status: 200, text: '{not json' }) }, 'malformed-output'],
      ['raw response over the limit', { calls: [], respond: () => ({ status: 200, body: {}, headers: { 'content-length': String(6 * 1024 * 1024) } }) }, 'response-too-large'],
    ];
    for (const [name, page, expected] of cases) {
      const { ext, studio } = await connected({ page });
      await studio.connector.connect({});
      const got = await code(expected === 'list-not-found' ? studio.connector.getListSchema(target) : studio.connector.listLists(site));
      expect({ name, got }).toEqual({ name, got: expected });
      expect(ext.page.calls).toHaveLength(1);
      await ext.session.disconnect();
    }
  });

  it('keeps schema when the sample is denied (schema-loaded-sample-denied) and refuses an oversized minimized preview', async () => {
    const denied = await connected({ page: { calls: [], respond: (p) => (/\/items\?/.test(p) ? { status: 403 } : undefined) } });
    await denied.studio.connector.connect({});
    const native = await denied.studio.connector.getListSchema(target);
    expect(native.fields.length).toBeGreaterThan(10);
    expect(await code(denied.studio.connector.previewItems(target, { top: 25, fields: ['Title'] }))).toBe('schema-loaded-sample-denied');
    await denied.ext.session.disconnect();

    const names = Array.from({ length: 40 }, (_, i) => `F${i}`);
    const big = await connected({ page: { calls: [], respond: (p) => (/\/items\?/.test(p) ? { status: 200, body: { value: Array.from({ length: 30 }, () => Object.fromEntries(names.map((n) => [n, 'x'.repeat(3000)]))) } } : undefined) } });
    await big.studio.connector.connect({});
    expect(await code(big.studio.connector.previewItems(target, { top: 25, fields: names }))).toBe('response-too-large');
    await big.ext.session.disconnect();
  });

  it('ends the session on Studio disconnect and on extension disconnect', async () => {
    const a = await connected();
    await a.studio.connector.connect({});
    await a.studio.transport.disconnect();
    expect(await code(a.studio.connector.listLists(site))).toBe('session-expired');
    await tick(300);
    expect(a.ext.session.getStatus().state).toBe('ended');

    const b = await connected();
    await b.studio.connector.connect({});
    await b.ext.session.disconnect();
    expect(await code(b.studio.transport.status())).toBe('session-expired');
  });

  it('enforces idle (30 min) and absolute (2 h) lifetimes', async () => {
    let t = Date.now();
    const now = () => t;
    const comp = await startCompanion({ now, pollHoldMs: 100, jobTimeoutMs: 2000 });
    const ext = makeExtension(comp, { now });
    expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
    const { connector, transport } = makeStudio(comp, { now });
    await connector.connect({});
    t += 29 * 60_000;
    await tick(300);
    expect((await transport.sessionStatus()).ended).toBeNull();
    // activity keeps the idle window alive, but the 2 h maximum still ends the session
    for (let i = 0; i < 4; i++) {
      t += 25 * 60_000;
      await tick(300);
      await connector.listLists(site).catch(() => undefined);
    }
    t += 25 * 60_000; // 29 + 125 minutes since the start
    await tick(300);
    expect(await code(connector.listLists(site))).toBe('session-expired');
    expect(comp.broker.endedReason).toBe('max-age');
    expect(await code(transport.sessionStatus())).toBe('session-expired');

    const idle = await startCompanion({ now, pollHoldMs: 100 });
    const ext2 = makeExtension(idle, { now });
    await ext2.session.connect(idle.code, 1);
    const s2 = makeStudio(idle, { now });
    await s2.transport.sessionStatus();
    await s2.connector.connect({});
    t += 31 * 60_000;
    await tick(300);
    expect(await code(s2.connector.listLists(site))).toBe('session-expired');
  });

  it('serializes concurrent Studio requests (no replay errors) and refuses a second Studio page while one runs', async () => {
    const { ext, studio, comp } = await connected({ page: { calls: [], respond: () => ({ status: 200, body: { value: [] }, delayMs: 200 }) } });
    await studio.connector.connect({});
    const [a, b] = await Promise.all([code(studio.connector.listLists(site)), code(studio.connector.listLists(site))]);
    expect([a, b]).toEqual(['no-error', 'no-error']);
    expect(ext.page.calls).toHaveLength(2);
    // a second page with its own counter is refused as a replay: one pairing serves one Studio page
    const other = makeStudio(comp);
    expect(await code(other.transport.get("/_api/web/lists?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=500", undefined, { siteServerRelativeUrl: '/sites/Projects', personFields: [], lookupFields: [] }))).toBe('replay');
    await ext.session.disconnect();
  });
  it('a fake companion that does not know the pairing nonce cannot give the extension work', async () => {
    const { createServer } = await import('node:http');
    const fake = createServer((req, res) => {
      req.resume();
      req.on('end', () => {
        const payload = JSON.stringify({ connected: true, job: { jobId: 'a'.repeat(20), op: 'LISTS', sitePath: '/sites/Projects', plan: "/_api/web/lists?$select=Id&$expand=RootFolder&$top=5", personFields: [], lookupFields: [] } });
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify({ ok: true, payload, request: { pairingId: 'x', requestId: 1, expiresAt: Date.now() + 1000, operation: 'job', host: FIXTURE_HOST, origin: 'http://127.0.0.1:1', payloadHash: 'x', mac: 'x' } }));
      });
    });
    await new Promise<void>((r) => fake.listen(0, '127.0.0.1', r));
    servers.push(fake);
    const port = (fake.address() as { port: number }).port;
    const real = createPairing({ host: FIXTURE_HOST, origin: STUDIO_ORIGIN, allowedOperations: STUDIO_OPERATIONS });
    const fakeCode = `${real.pairingId}.${real.nonce}.${port}.${FIXTURE_HOST}`;
    const comp = await startCompanion();
    const ext = makeExtension(comp);
    const r = await ext.session.connect(fakeCode, 1);
    expect(r.ok).toBe(false);
    expect(ext.executed).toHaveLength(0);
    expect(EXT_ORIGIN).toContain('chrome-extension://');
  });

  it('ends the extension session after repeated companion failures instead of retrying forever', async () => {
    const { comp, ext } = await connected();
    expect(ext.session.getStatus().state).toBe('connected');
    servers.pop()?.close();
    void comp;
    for (let i = 0; i < 30 && ext.session.getStatus().state === 'connected'; i++) await tick(100);
    expect(ext.session.getStatus()).toMatchObject({ state: 'ended', endedReason: 'companion-unavailable' });
  });

  it('reports an expired pairing', async () => {
    const challenge = createPairing({ host: FIXTURE_HOST, origin: STUDIO_ORIGIN, allowedOperations: STUDIO_OPERATIONS, now: Date.now() - 300_000 });
    const comp = await startCompanion({ challenge });
    const ext = makeExtension(comp);
    const r = await ext.session.connect(comp.code, 1);
    expect(r).toEqual({ ok: false, message: 'The pairing code has expired. Restart the companion and pair again.' });
    void TAB_URL;
    void nodeFetch;
  });
});
