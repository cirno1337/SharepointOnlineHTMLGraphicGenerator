import { readFileSync } from 'node:fs';
import { request } from 'node:http';
import { afterEach, describe, expect, it } from 'vitest';
import { connectRefusal } from '../browser-bridge-extension/src/bridgeSession';
import { BridgeBroker, LIVENESS_GRACE_MS } from '../src/core/bridge/broker';
import { parseBridgeCode, formatBridgeCode, deriveResumeKey, signRequest, SESSION_MAX_MS, MAX_SESSION_MS } from '../src/core/bridge/protocol';
import { ConnectorError } from '../src/core/connectors/types';
import { edgeConnectionState, formatDuration } from '../src/editor/DataSourcesPanel';
import { FIXTURE_HOST } from './dataFixtures';
import { closeAll, EXT_ORIGIN, killableFetch, makeExtension, makeStudio, startCompanion, tick, type Companion } from './bridgeHarness';

/*
 * M4.1 (finding B1): MV3 service-worker lifecycle. "Killing" a worker below destroys its in-flight requests and drops
 * its in-memory session, which is what Edge's termination does to it. This is a simulation: it shows the bridge's
 * reaction to that event, not that Edge behaves this way (see the controlled retest M4.1-RB-01).
 */

afterEach(closeAll);

const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
const LISTS = "/_api/web/lists?$select=Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=500";
const CTX = { siteServerRelativeUrl: '/sites/Projects', personFields: [], lookupFields: [] };

async function code(p: Promise<unknown>): Promise<string> {
  try {
    await p;
    return 'no-error';
  } catch (e) {
    return e instanceof ConnectorError ? e.code : `other:${String(e)}`;
  }
}

/** A worker (BridgeSession) whose network can be terminated. */
function worker(comp: Companion, o: { tabUrl?: string } = {}) {
  const k = killableFetch(EXT_ORIGIN);
  const ext = makeExtension(comp, { fetchImpl: k.fetchImpl, ...(o.tabUrl ? { tabUrl: o.tabUrl } : {}) });
  return { ...ext, kill: k.kill };
}

async function until(f: () => boolean, ms = 2000): Promise<void> {
  const end = Date.now() + ms;
  while (!f()) {
    if (Date.now() > end) throw new Error('condition not reached');
    await tick(10);
  }
}

async function pairedAndConnected(c: Parameters<typeof startCompanion>[0] = {}) {
  const comp = await startCompanion({ pollHoldMs: 5000, jobTimeoutMs: 30_000, ...c });
  const studio = makeStudio(comp);
  await studio.transport.sessionStatus();
  const w1 = worker(comp);
  expect(await w1.session.connect(comp.code, 1)).toEqual({ ok: true });
  await until(() => comp.broker.status().extension === 'connected');
  await tick(100); // the worker's first long poll is held now
  return { comp, studio, w1 };
}

/** Raw signed extension request (to replay old-epoch traffic). */
function rawExt(port: number, route: string, body: string): Promise<{ status: number; json: Record<string, unknown> }> {
  return new Promise((resolve, reject) => {
    const req = request({ host: '127.0.0.1', port, path: `/v1/bridge/${route}`, method: 'POST', headers: { origin: EXT_ORIGIN, 'content-type': 'application/json' } }, (res) => {
      let b = '';
      res.on('data', (c: Buffer) => (b += c.toString()));
      res.on('end', () => resolve({ status: res.statusCode ?? 0, json: JSON.parse(b) as Record<string, unknown> }));
    });
    req.on('error', reject);
    req.end(body);
  });
}

describe('M4.1 worker lifecycle: liveness, fast failure, reconnect with a new worker epoch', () => {
  it('1. an active worker completes an operation', async () => {
    const { studio, w1 } = await pairedAndConnected();
    await studio.connector.connect({});
    expect((await studio.connector.listLists(site)).length).toBe(2);
    expect(w1.page.calls).toHaveLength(1);
  });

  it('2, 3, 7, 8, 9. a terminated worker shows PAUSED at once, a job fails fast with extension-paused, the companion session survives', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    w1.kill(); // Edge terminated the suspended worker: its held poll closes
    await until(() => comp.broker.status().extension === 'paused', 1000);
    const s = await studio.transport.sessionStatus();
    expect(s.extension).toBe('paused');
    expect(s.extensionConnected).toBe(false);
    expect(s.ended).toBeNull(); // 9: the session (and the companion) survive
    const t0 = Date.now();
    expect(await code(studio.transport.get(LISTS, undefined, CTX))).toBe('extension-paused');
    expect(Date.now() - t0).toBeLessThan(1000); // not a 30 s timeout
    expect(w1.page.calls).toHaveLength(0);
    expect(edgeConnectionState(s, null, Date.now())).toBe('PAUSED');
  });

  it('7, 8. a worker that stops polling without closing anything is PAUSED after the grace window and a queued job fails within the pickup grace', async () => {
    let t = 1_000_000;
    const b = new BridgeBroker({ now: () => t, pickupGraceMs: 50 });
    b.extensionConnect();
    expect(b.extensionState()).toBe('connected');
    t += LIVENESS_GRACE_MS + 1;
    expect(b.extensionState()).toBe('paused');
    expect(() => b.submit({ jobId: 'j'.repeat(20), op: 'LISTS', sitePath: '/sites/Projects', plan: LISTS, personFields: [], lookupFields: [] })).toThrow(/paused/);
    // just within the window but no poll ever comes: pickup grace fails the job instead of a 30 s timeout
    const b2 = new BridgeBroker({ pickupGraceMs: 50 });
    b2.extensionConnect();
    const p = b2.submit({ jobId: 'k'.repeat(20), op: 'LISTS', sitePath: '/sites/Projects', plan: LISTS, personFields: [], lookupFields: [] }, 30_000);
    const t0 = Date.now();
    await expect(p).rejects.toMatchObject({ code: 'extension-paused' });
    expect(Date.now() - t0).toBeLessThan(1000);
    expect(b2.extensionState()).toBe('paused');
  });

  it('4, 6, 10. reconnect: a fresh worker uses a one-time reconnect code, starts epoch 2 and the operation continues without re-pairing', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    await studio.connector.connect({});
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    const parsed = parseBridgeCode(rc.code);
    expect(parsed?.resumeSalt).toBeTruthy();
    expect(parsed?.nonce).not.toBe(comp.challenge.nonce); // the reconnect code never carries the pairing nonce
    expect(rc.code).not.toContain(comp.challenge.nonce);
    expect(edgeConnectionState(await studio.transport.sessionStatus(), rc, Date.now())).toBe('RECONNECTING');
    const w2 = worker(comp); // new worker: empty memory, request ids start at 1 again
    expect(await w2.session.connect(rc.code, 1)).toEqual({ ok: true });
    await until(() => comp.broker.status().extension === 'connected');
    expect(comp.broker.workerEpoch).toBe(2);
    expect((await studio.connector.listLists(site)).length).toBe(2);
    expect(w2.page.calls).toHaveLength(1);
    expect(w1.page.calls).toHaveLength(0);
    await w2.session.disconnect();
  });

  it('5. no reconnect code while the extension is live, or before it ever connected', async () => {
    const comp = await startCompanion({ pollHoldMs: 5000 });
    const studio = makeStudio(comp);
    expect(await code(studio.transport.reconnectCode())).toBe('extension-not-connected');
    const w1 = worker(comp);
    await w1.session.connect(comp.code, 1);
    await until(() => comp.broker.status().extension === 'connected');
    await tick(100);
    expect(await code(studio.transport.reconnectCode())).toBe('invalid-input');
    w1.kill();
  });

  it('11. traffic of the previous epoch is rejected after the new epoch started (replay and old worker resuming)', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    const w2 = worker(comp);
    await w2.session.connect(rc.code, 1);
    // the old worker comes back with the pairing nonce and a high request id: MAC of the old epoch fails
    const payload = '{}';
    const old = await signRequest(comp.challenge.nonce, { pairingId: comp.challenge.pairingId, requestId: 10_000, expiresAt: Date.now() + 20_000, operation: 'poll', host: FIXTURE_HOST, origin: EXT_ORIGIN }, payload);
    const r = await rawExt(comp.port, 'poll', JSON.stringify({ request: old, payload }));
    expect(r.status).toBe(401);
    expect(r.json.reason).toBe('bad-mac');
    // the same reconnect code cannot start another epoch (single use), even with a fresh worker
    const w3 = worker(comp);
    expect(await w3.session.connect(rc.code, 1)).toEqual({ ok: false, message: connectRefusal('resume-unknown') });
    expect(comp.broker.workerEpoch).toBe(2);
    await w2.session.disconnect();
  });

  it('races: two fresh workers with the same reconnect code, only one wins; a newer code replaces the older one', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const first = await studio.transport.reconnectCode();
    const second = await studio.transport.reconnectCode();
    const a = worker(comp);
    expect(await a.session.connect(first.code, 1)).toEqual({ ok: false, message: connectRefusal('resume-unknown') });
    const b = worker(comp);
    const c = worker(comp);
    const [rb, rc] = await Promise.all([b.session.connect(second.code, 1), c.session.connect(second.code, 1)]);
    expect([rb.ok, rc.ok].filter(Boolean)).toHaveLength(1);
    expect(comp.broker.workerEpoch).toBe(2);
    b.kill();
    c.kill();
  });

  it('stolen or forged reconnect codes: another extension, a wrong key, an expired code and a code without the nonce are refused', async () => {
    const { comp, studio, w1 } = await pairedAndConnected({ resumeTtlMs: 200 });
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    const p = parseBridgeCode(rc.code)!;
    // another extension (different origin) cannot use it: the companion pinned the first extension
    const otherOrigin = 'chrome-extension://ponmlkjihgfedcbaponmlkjihgfedcba';
    const k = killableFetch(otherOrigin);
    const other = makeExtension(comp, { fetchImpl: k.fetchImpl });
    expect((await other.session.connect(rc.code, 1)).ok).toBe(false);
    // a guessed key for the issued salt (attacker without the pairing nonce)
    const forged = formatBridgeCode({ ...p, nonce: await deriveResumeKey('x'.repeat(43), p.pairingId, p.resumeSalt!) });
    expect(await worker(comp).session.connect(forged, 1)).toEqual({ ok: false, message: connectRefusal('bad-mac') });
    await tick(250);
    expect(await worker(comp).session.connect(rc.code, 1)).toEqual({ ok: false, message: connectRefusal('resume-expired') });
    expect(comp.broker.workerEpoch).toBe(1);
  });

  it('19. a new worker (browser or extension restart) cannot reuse the original pairing code; it is told to use the reconnect code', async () => {
    const { comp, w1 } = await pairedAndConnected();
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    expect(await worker(comp).session.connect(comp.code, 1)).toEqual({ ok: false, message: connectRefusal('replay') });
    expect(connectRefusal('replay')).toContain('reconnect code');
  });

  it('12. a woken worker on another tenant or a lookalike tab is refused before any request', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    for (const url of ['https://fabrikam.sharepoint.com/sites/x/SitePages/Home.aspx', 'https://contoso.sharepoint.com.evil.example/sites/x']) {
      const w = worker(comp, { tabUrl: url });
      expect((await w.session.connect(rc.code, 1)).ok).toBe(false);
      expect(w.executed).toHaveLength(0);
    }
    expect(comp.broker.status().extension).toBe('paused'); // the code was not consumed by a refused tab
    const ok = worker(comp);
    expect((await ok.session.connect(rc.code, 1)).ok).toBe(true);
    await ok.session.disconnect();
  });

  it('13. navigation to another site after the reconnect is refused per job, before any fetch', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    await studio.connector.connect({});
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    const w2 = worker(comp);
    await w2.session.connect(rc.code, 1);
    w2.tabUrl.current = 'https://fabrikam.sharepoint.com/sites/x/SitePages/Home.aspx';
    expect(await code(studio.connector.listLists(site))).toBe('tab-mismatch');
    expect(w2.executed).toHaveLength(0);
    await w2.session.disconnect();
  });

  it('14, 15, 18. an idle-expired, max-aged or disconnected session cannot be resumed', async () => {
    let t = Date.now();
    const now = () => t;
    const { comp, studio, w1 } = await pairedAndConnected({ now, broker: { idleMs: 60_000, maxMs: 120_000 } });
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    t += 61_000;
    expect(await code(studio.transport.reconnectCode())).toBe('session-expired');
    expect(comp.broker.endedReason).toBe('idle-timeout');

    const b = await pairedAndConnected();
    b.w1.kill();
    await until(() => b.comp.broker.status().extension === 'paused');
    const rc = await b.studio.transport.reconnectCode();
    await b.studio.transport.disconnect();
    expect((await worker(b.comp).session.connect(rc.code, 1)).ok).toBe(false);
    expect(await code(b.studio.transport.reconnectCode())).toBe('session-expired');

    let t2 = Date.now();
    const c = await pairedAndConnected({ now: () => t2, broker: { idleMs: 3_600_000, maxMs: 120_000 } });
    c.w1.kill();
    await until(() => c.comp.broker.status().extension === 'paused');
    t2 += 121_000;
    expect(await code(c.studio.transport.reconnectCode())).toBe('session-expired');
    expect(c.comp.broker.endedReason).toBe('max-age');
  });

  it('16, 17. Studio shows the negotiated session timing: default 2 hours, 8 hours when chosen; invalid lengths are refused by the companion CLI', async () => {
    const d = await startCompanion();
    const ds = await makeStudio(d).transport.sessionStatus();
    expect(ds.maxMs).toBe(SESSION_MAX_MS);
    expect(formatDuration(ds.maxMs)).toBe('2 hours');
    expect(formatDuration(ds.idleMs)).toBe('30 minutes');
    const e = await startCompanion({ broker: { maxMs: MAX_SESSION_MS } });
    const es = await makeStudio(e).transport.sessionStatus();
    expect(formatDuration(es.maxMs)).toBe('8 hours');
    expect(formatDuration(3_600_000)).toBe('1 hour');
    expect(formatDuration(null)).toBe('unknown');
    const main = readFileSync('companion/main.ts', 'utf8');
    expect(main).toContain("limit('session-hours', 3_600_000, SESSION_MAX_MS, MAX_SESSION_MS)");
    expect(main).toContain('resumeTtlMs: pairingMs');
  });

  it('audit M1: a reconnect code stops working as soon as the live worker polls again (false pause); a live session cannot be taken over', async () => {
    const { comp, studio, w1 } = await pairedAndConnected({ pollHoldMs: 150 });
    await studio.connector.connect({});
    comp.broker.extensionLost(); // a blip: the broker believes the worker is gone, but it is alive
    const rc = await studio.transport.reconnectCode();
    await tick(400); // the live worker re-polls with its current-epoch key
    expect(comp.broker.status().extension).toBe('connected');
    const attacker = worker(comp);
    expect((await attacker.session.connect(rc.code, 1)).ok).toBe(false);
    expect(comp.broker.workerEpoch).toBe(1);
    expect((await studio.connector.listLists(site)).length).toBe(2);
    expect(w1.page.calls).toHaveLength(1);
    await w1.session.disconnect();
  });

  it('audit M2: a job handed to a worker that then dies, or still held by the previous epoch, fails fast instead of timing out', async () => {
    const job = (id: string) => ({ jobId: id.repeat(20), op: 'LISTS', sitePath: '/sites/Projects', plan: LISTS, personFields: [], lookupFields: [] });
    const b = new BridgeBroker();
    b.extensionConnect();
    const held = b.poll(5000);
    const p = b.submit(job('a'), 30_000);
    const got = await held;
    b.dispatchLost(got!.jobId);
    await expect(p).rejects.toMatchObject({ code: 'extension-paused' });
    expect(b.extensionState()).toBe('paused');
    const b2 = new BridgeBroker();
    b2.extensionConnect();
    const held2 = b2.poll(5000);
    const p2 = b2.submit(job('b'), 30_000);
    await held2;
    b2.extensionConnect(); // a resumed worker epoch can never answer the old epoch's job
    await expect(p2).rejects.toMatchObject({ code: 'extension-paused' });
    expect(b2.status().busy).toBe(false);
  });

  it('audit L6, L9: the original code after a resumed epoch points to the reconnect code; a connected worker refuses a second connect', async () => {
    const { comp, studio, w1 } = await pairedAndConnected();
    expect(await w1.session.connect(comp.code, 1)).toEqual({ ok: false, message: 'Already connected. Disconnect first to connect another tab.' });
    w1.kill();
    await until(() => comp.broker.status().extension === 'paused');
    const rc = await studio.transport.reconnectCode();
    const w2 = worker(comp);
    await w2.session.connect(rc.code, 1);
    await tick(100);
    w2.kill();
    await until(() => comp.broker.status().extension === 'paused');
    expect(await worker(comp).session.connect(comp.code, 1)).toEqual({ ok: false, message: connectRefusal('replay') });
  });

  it('20. the manifest gained no permission, host permission, storage or wake-up surface', () => {
    const m = JSON.parse(readFileSync('browser-bridge-extension/dist/manifest.json', 'utf8')) as Record<string, unknown>;
    expect(m.permissions).toEqual(['activeTab', 'scripting']);
    expect(m.host_permissions).toEqual(['http://127.0.0.1/*']);
    for (const k of ['optional_permissions', 'optional_host_permissions', 'content_scripts', 'externally_connectable', 'web_accessible_resources']) expect(m).not.toHaveProperty(k);
    const src = ['browser-bridge-extension/src/bridgeSession.ts', 'browser-bridge-extension/src/background.ts', 'browser-bridge-extension/src/popup.ts'].map((f) => readFileSync(f, 'utf8')).join('\n');
    expect(src).not.toMatch(/chrome\.(storage|alarms|offscreen)|setInterval|indexedDB|caches\./);
  });
});
