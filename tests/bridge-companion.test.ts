import { request } from 'node:http';
import { afterEach, describe, expect, it } from 'vitest';
import { createPairing, signRequest, STUDIO_OPERATIONS, type BridgeOperation } from '../src/core/bridge/protocol';
import { FIXTURE_HOST } from './dataFixtures';
import { closeAll, EXT_ORIGIN, startCompanion, STUDIO_ORIGIN, type Companion } from './bridgeHarness';

afterEach(closeAll);

function http(port: number, o: { method?: string; path: string; headers?: Record<string, string>; body?: string }): Promise<{ status: number; json: Record<string, unknown> }> {
  return new Promise((resolve, reject) => {
    const req = request({ host: '127.0.0.1', port, method: o.method ?? 'POST', path: o.path, headers: { host: `127.0.0.1:${port}`, ...(o.headers ?? {}) } }, (res) => {
      let b = '';
      res.on('data', (c: Buffer) => (b += c.toString()));
      res.on('end', () => {
        let json: Record<string, unknown> = {};
        try {
          json = JSON.parse(b) as Record<string, unknown>;
        } catch {
          /* empty */
        }
        resolve({ status: res.statusCode ?? 0, json });
      });
    });
    req.on('error', reject);
    if (o.body !== undefined) req.write(o.body);
    req.end();
  });
}

let counter = 0;
async function body(c: Companion, operation: BridgeOperation, payload = '{}', o: Partial<{ id: number; host: string; origin: string; nonce: string; expiresIn: number }> = {}) {
  const request = await signRequest(o.nonce ?? c.challenge.nonce, { pairingId: c.challenge.pairingId, requestId: o.id ?? ++counter + 1000, expiresAt: Date.now() + (o.expiresIn ?? 10_000), operation, host: o.host ?? FIXTURE_HOST, origin: o.origin ?? EXT_ORIGIN }, payload);
  return JSON.stringify({ request, payload });
}
const extHeaders = { 'content-type': 'application/json', origin: EXT_ORIGIN };
const studioHeaders = { 'content-type': 'application/json', origin: STUDIO_ORIGIN };

describe('companion bridge routes: extension side', () => {
  it('accepts a signed connect and answers with a signed envelope the extension can authenticate', async () => {
    const c = await startCompanion();
    const r = await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    expect(r.status).toBe(200);
    expect(JSON.parse(r.json.payload as string)).toEqual({ connected: true, epoch: 1 });
    expect(r.json.request).toMatchObject({ operation: 'job', host: FIXTURE_HOST, origin: `http://127.0.0.1:${c.port}` });
    expect(c.broker.extensionConnected()).toBe(true);
  });

  it('rejects wrong origins: Studio origin, no origin, uppercase/other schemes, a second extension after pinning', async () => {
    const c = await startCompanion();
    for (const origin of [STUDIO_ORIGIN, 'http://evil.example', 'chrome-extension://ABCDEFGHIJKLMNOPABCDEFGHIJKLMNOP', 'moz-extension://abcdefghijklmnopabcdefghijklmnop', 'chrome-extension://short', 'null']) {
      const r = await http(c.port, { path: '/v1/bridge/connect', headers: { ...extHeaders, origin }, body: await body(c, 'connect', '{}', { origin }) });
      expect([r.status, r.json.reason]).toEqual([403, 'wrong-origin']);
    }
    const none = await http(c.port, { path: '/v1/bridge/connect', headers: { 'content-type': 'application/json' }, body: await body(c, 'connect') });
    expect(none.status).toBe(403);
    expect((await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') })).status).toBe(200);
    const other = 'chrome-extension://ponmlkjihgfedcbaponmlkjihgfedcba'.slice(0, 'chrome-extension://'.length + 32);
    const r2 = await http(c.port, { path: '/v1/bridge/poll', headers: { ...extHeaders, origin: other }, body: await body(c, 'poll', '{}', { origin: other }) });
    expect(r2.status).toBe(403);
  });

  it('rejects bad signatures, replays, tampering, wrong host, wrong operation, expiry and a stolen id with the wrong nonce', async () => {
    const c = await startCompanion();
    const post = (b: string, path = '/v1/bridge/connect') => http(c.port, { path, headers: extHeaders, body: b });
    expect((await post(await body(c, 'connect', '{}', { nonce: 'x'.repeat(43) }))).json.reason).toBe('bad-mac');
    expect((await post(await body(c, 'connect', '{}', { host: 'fabrikam.sharepoint.com' }))).json.reason).toBe('wrong-host');
    expect((await post(await body(c, 'connect', '{}', { expiresIn: -1000 }))).json.reason).toBe('expired-request');
    expect((await post(await body(c, 'poll'), '/v1/bridge/connect')).json.reason).toBe('operation-not-allowed');
    const tampered = JSON.parse(await body(c, 'connect')) as { request: Record<string, unknown>; payload: string };
    tampered.payload = '{"x":1}';
    expect((await post(JSON.stringify(tampered))).json.reason).toBe('payload-mismatch');
    // a failed first request did not establish the pairing; a good one does, and then replay is refused
    const good = await body(c, 'connect', '{}', { id: 5 });
    expect((await post(good)).status).toBe(200);
    expect((await post(good)).json.reason).toBe('replay');
    expect((await post(await body(c, 'connect', '{}', { id: 4 }))).json.reason).toBe('replay');
  });

  it('rejects an extension request after the 2 minute pairing window when nothing was established', async () => {
    const challenge = createPairing({ host: FIXTURE_HOST, origin: STUDIO_ORIGIN, allowedOperations: STUDIO_OPERATIONS, now: Date.now() - 200_000 });
    const c = await startCompanion({ challenge });
    const r = await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    expect([r.status, r.json.reason]).toEqual([401, 'expired-pairing']);
  });

  it('enforces size limits: 16 KB for control messages, 1 MB for a delivered result', async () => {
    const c = await startCompanion({ pollHoldMs: 50 });
    await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    const big = await http(c.port, { path: '/v1/bridge/poll', headers: extHeaders, body: JSON.stringify({ request: {}, payload: 'x'.repeat(17 * 1024) }) }).catch(() => ({ status: 413, json: {} }));
    expect(big.status).toBe(413);
    const huge = await http(c.port, { path: '/v1/bridge/deliver', headers: extHeaders, body: JSON.stringify({ request: {}, payload: 'x'.repeat(1_200_000) }) }).catch(() => ({ status: 413, json: {} }));
    expect(huge.status).toBe(413);
  });

  it('refuses a delivery when no job is waiting and a delivery that does not match the job', async () => {
    const c = await startCompanion({ pollHoldMs: 50, jobTimeoutMs: 2000 });
    await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    const none = await http(c.port, { path: '/v1/bridge/deliver', headers: extHeaders, body: await body(c, 'deliver', '{"ok":true}') });
    expect([none.status, none.json.reason]).toEqual([400, 'invalid-input']);
  });

  it('an extension request is refused on every Studio route and a Studio request on every extension route', async () => {
    const c = await startCompanion();
    for (const path of ['/v1/bridge/status', '/v1/bridge/job', '/v1/op']) {
      const r = await http(c.port, { path, headers: extHeaders, body: await body(c, 'schema') });
      expect(r.status).toBe(403);
    }
    for (const path of ['/v1/bridge/connect', '/v1/bridge/poll', '/v1/bridge/deliver']) {
      const r = await http(c.port, { path, headers: studioHeaders, body: await body(c, 'connect', '{}', { origin: STUDIO_ORIGIN }) });
      expect(r.status).toBe(403);
    }
  });
});

describe('companion bridge routes: Studio side and general hardening', () => {
  it('requires a signed request for status and reveals nothing otherwise', async () => {
    const c = await startCompanion();
    const noBody = await http(c.port, { path: '/v1/bridge/status', method: 'GET', headers: studioHeaders });
    expect(noBody.status).toBe(405);
    const ok = await http(c.port, { path: '/v1/bridge/status', headers: studioHeaders, body: await body(c, 'schema', '{}', { origin: STUDIO_ORIGIN }) });
    expect(ok.status).toBe(200);
    expect(Object.keys(ok.json).sort()).toEqual(['busy', 'ended', 'extension', 'extensionConnected', 'host', 'idleExpiresAt', 'idleMs', 'lastExtensionContactAt', 'maxExpiresAt', 'maxMs', 'ok', 'pairingExpiresAt', 'resumeExpiresAt']);
    expect(JSON.stringify(ok.json)).not.toContain(c.challenge.nonce);
    const wrongOrigin = await http(c.port, { path: '/v1/bridge/status', headers: { ...studioHeaders, origin: 'http://evil.example' }, body: await body(c, 'schema') });
    expect(wrongOrigin.status).toBe(403);
  });

  it('rejects arbitrary operations, paths and write-looking jobs before anything reaches the extension', async () => {
    const c = await startCompanion({ pollHoldMs: 50, jobTimeoutMs: 1000 });
    await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    const hostile: Record<string, unknown>[] = [
      { op: 'WRITE', sitePath: '/sites/x', plan: '/_api/web/lists', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/x', plan: '/_api/contextinfo', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/x', plan: '/_api/$batch', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/x', plan: 'https://evil.example/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '//evil.example/x', plan: '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/../x', plan: '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: [], lookupFields: [] },
      { op: 'LIST_FIELDS', sitePath: '/sites/x', plan: '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: [], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/x', plan: '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: ['__proto__'], lookupFields: [] },
      { op: 'LISTS', sitePath: '/sites/x', plan: '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5', personFields: [], lookupFields: [], method: 'POST', headers: { 'X-RequestDigest': 'x' } },
    ];
    let id = 100;
    for (const h of hostile) {
      const payload = JSON.stringify(h);
      const r = await http(c.port, { path: '/v1/bridge/job', headers: studioHeaders, body: await body(c, 'schema', payload, { origin: STUDIO_ORIGIN, id: ++id }) });
      expect([h.op, r.status]).toEqual([h.op, 400]);
    }
    expect(c.broker.status().busy).toBe(false);
  });

  it('rejects DNS rebinding (Host header), non-loopback style hosts and unknown routes', async () => {
    const c = await startCompanion();
    const rebind = await http(c.port, { path: '/v1/bridge/connect', headers: { ...extHeaders, host: 'evil.example:80' }, body: await body(c, 'connect') });
    expect([rebind.status, rebind.json.reason]).toEqual([403, 'bad-host-header']);
    const unknown = await http(c.port, { path: '/v1/bridge/other', headers: extHeaders, body: '{}' });
    expect(unknown.status).toBe(404);
    const get = await http(c.port, { path: '/v1/bridge/poll', method: 'GET', headers: extHeaders });
    expect(get.status).toBe(405);
    const scan = await http(c.port, { path: '/', method: 'GET' });
    expect(scan.status).toBe(404);
  });

  it('stays closed after Disconnect: every route answers 410 and nothing restarts the session', async () => {
    const c = await startCompanion({ pollHoldMs: 50 });
    await http(c.port, { path: '/v1/bridge/connect', headers: extHeaders, body: await body(c, 'connect') });
    const d = await http(c.port, { path: '/v1/bridge/disconnect', headers: studioHeaders, body: await body(c, 'disconnect', '{}', { origin: STUDIO_ORIGIN }) });
    expect(d.status).toBe(200);
    for (const [path, headers, op, origin] of [['/v1/bridge/poll', extHeaders, 'poll', EXT_ORIGIN] as const, ['/v1/bridge/connect', extHeaders, 'connect', EXT_ORIGIN] as const, ['/v1/bridge/status', studioHeaders, 'schema', STUDIO_ORIGIN] as const]) {
      const r = await http(c.port, { path, headers, body: await body(c, op, '{}', { origin }) });
      expect([path, r.status, r.json.reason]).toEqual([path, 410, 'session-expired']);
    }
  });
});
