import { request, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { afterEach, describe, expect, it } from 'vitest';
import { createCompanionServer } from '../companion/server';
import { createPairing, signRequest, type PairingChallenge } from '../src/core/bridge/protocol';
import { CompanionCliRunner, bridgeOperationOf, parsePairingCode } from '../src/core/connectors/cli/companionClient';
import { M365CliConnector } from '../src/core/connectors/cli/connector';
import type { CliOperation, CliOperationRunner } from '../src/core/connectors/cli/operations';
import { FIXTURE_LIST_ID, FIXTURE_SITE_URL, fixtureNativeSchema } from './dataFixtures';

const ORIGIN = 'http://localhost:5173';
const HOST = 'contoso.sharepoint.com';
const servers: Server[] = [];
afterEach(() => {
  while (servers.length) servers.pop()?.close();
});

function recordingRunner(): CliOperationRunner & { calls: CliOperation[] } {
  const calls: CliOperation[] = [];
  return {
    calls,
    execute(op) {
      calls.push(op);
      const out: Record<string, string> = {
        version: '"v12.1.0"',
        status: JSON.stringify({ connectedAs: 'alice@example.com', authType: 'DeviceCode', appTenant: 'common' }),
        lists: JSON.stringify([{ Id: FIXTURE_LIST_ID, Title: 'Issues' }]),
        'list-get': JSON.stringify({ Id: FIXTURE_LIST_ID, Title: 'Issues' }),
        fields: JSON.stringify(fixtureNativeSchema().fields),
        'items-preview': JSON.stringify([{ ID: 1, Title: 'x' }]),
        'web-get': '{}',
      };
      return Promise.resolve({ exitCode: 0, stdout: out[op.type] ?? '{}', stderr: '' });
    },
  };
}

async function start(challenge?: PairingChallenge, runner: CliOperationRunner = recordingRunner(), now?: () => number) {
  const ch = challenge ?? createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema', 'preview'] });
  const server = createCompanionServer({ challenge: ch, runner, allowedOrigins: [ORIGIN], ...(now ? { now } : {}) });
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r));
  servers.push(server);
  return { ch, port: (server.address() as AddressInfo).port, runner };
}

function http(port: number, opts: { method?: string; path?: string; headers?: Record<string, string>; body?: string }): Promise<{ status: number; body: string; headers: Record<string, string | string[] | undefined> }> {
  return new Promise((resolve, reject) => {
    const req = request({ host: '127.0.0.1', port, method: opts.method ?? 'POST', path: opts.path ?? '/v1/op', headers: { host: `127.0.0.1:${port}`, ...(opts.headers ?? {}) } }, (res) => {
      let b = '';
      res.on('data', (c: Buffer) => (b += c.toString()));
      res.on('end', () => resolve({ status: res.statusCode ?? 0, body: b, headers: res.headers }));
    });
    req.on('error', reject);
    if (opts.body !== undefined) req.write(opts.body);
    req.end();
  });
}

async function signed(ch: PairingChallenge, id: number, op: CliOperation, extra: Partial<{ host: string; origin: string; operation: 'schema' | 'preview' }> = {}) {
  const payload = JSON.stringify(op);
  const request = await signRequest(ch.nonce, { pairingId: ch.pairingId, requestId: id, expiresAt: Date.now() + 10_000, operation: extra.operation ?? bridgeOperationOf(op), host: extra.host ?? HOST, origin: extra.origin ?? ORIGIN }, payload);
  return JSON.stringify({ request, payload });
}
const JSON_ORIGIN = { 'content-type': 'application/json', origin: ORIGIN };

describe('companion HTTP API', () => {
  it('answers /health with no sensitive detail', async () => {
    const { port } = await start();
    const r = await http(port, { method: 'GET', path: '/health' });
    expect(r.status).toBe(200);
    expect(JSON.parse(r.body)).toEqual({ status: 'ok' });
  });
  it('runs a signed, allow-listed operation', async () => {
    const { ch, port, runner } = await start();
    const r = await http(port, { headers: JSON_ORIGIN, body: await signed(ch, 1, { type: 'status' }) });
    expect(r.status).toBe(200);
    expect(JSON.parse(r.body)).toMatchObject({ ok: true, result: { exitCode: 0 } });
    expect(r.headers['access-control-allow-origin']).toBe(ORIGIN);
    expect((runner as ReturnType<typeof recordingRunner>).calls).toEqual([{ type: 'status' }]);
  });
  it('rejects unsigned, replayed, wrong-origin, wrong-host and bad-operation requests before running anything', async () => {
    const { ch, port, runner } = await start();
    const calls = () => (runner as ReturnType<typeof recordingRunner>).calls.length;
    const status = async (body: string, headers: Record<string, string> = JSON_ORIGIN) => (await http(port, { headers, body })).status;
    expect([401, 403]).toContain(await status(JSON.stringify({ request: { pairingId: ch.pairingId }, payload: '{"type":"status"}' })));
    const first = await signed(ch, 1, { type: 'status' });
    expect(await status(first)).toBe(200);
    expect(await status(first)).toBe(409); // replay
    expect(await status(await signed(ch, 2, { type: 'status' }), { 'content-type': 'application/json', origin: 'http://evil.example.com' })).toBe(403);
    expect(await status(await signed(ch, 3, { type: 'status' }), { 'content-type': 'application/json' })).toBe(403); // no Origin
    expect(await status(await signed(ch, 4, { type: 'lists', siteUrl: 'https://other.sharepoint.com/sites/x' }))).toBe(403); // changed tenant host
    expect(await status(await signed(ch, 5, { type: 'status' }, { operation: 'preview' }))).toBe(403); // op mismatch
    expect(await status(await signed(ch, 6, { type: 'status' }, { origin: 'http://localhost:9' }))).toBe(403);
    expect(calls()).toBe(1);
  });
  it('rejects operations outside the vocabulary even when correctly signed', async () => {
    const { ch, port, runner } = await start();
    for (const bad of [{ type: 'login' }, { type: 'request', url: 'https://graph.microsoft.com/v1.0/me' }, { type: 'lists', siteUrl: 'file:///c:/x' }, { type: 'items-preview', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID, top: 9999, fields: ['Title'] }]) {
      const payload = JSON.stringify(bad);
      const req = await signRequest(ch.nonce, { pairingId: ch.pairingId, requestId: 100, expiresAt: Date.now() + 5000, operation: 'schema', host: HOST, origin: ORIGIN }, payload);
      const r = await http(port, { headers: JSON_ORIGIN, body: JSON.stringify({ request: req, payload }) });
      expect([400, 403]).toContain(r.status);
    }
    expect((runner as ReturnType<typeof recordingRunner>).calls).toHaveLength(0);
  });
  it('rejects wrong methods, paths, content types, bad JSON and oversized bodies', async () => {
    const { port } = await start();
    expect((await http(port, { method: 'GET', path: '/v1/op', headers: { origin: ORIGIN } })).status).toBe(405);
    expect((await http(port, { method: 'POST', path: '/admin', headers: JSON_ORIGIN, body: '{}' })).status).toBe(404);
    expect((await http(port, { headers: { origin: ORIGIN, 'content-type': 'text/plain' }, body: '{}' })).status).toBe(415);
    expect((await http(port, { headers: JSON_ORIGIN, body: '{not json' })).status).toBe(400);
    expect((await http(port, { headers: JSON_ORIGIN, body: JSON.stringify({ payload: 'x'.repeat(20_000) }) }).catch(() => ({ status: 413 }))).status).toBe(413);
  });
  it('answers CORS preflight only for the paired origin', async () => {
    const { port } = await start();
    const ok = await http(port, { method: 'OPTIONS', headers: { origin: ORIGIN, 'access-control-request-method': 'POST' } });
    expect(ok.status).toBe(204);
    expect(ok.headers['access-control-allow-origin']).toBe(ORIGIN);
    expect((await http(port, { method: 'OPTIONS', headers: { origin: 'http://evil.example.com' } })).status).toBe(403);
  });
  it('rejects a DNS-rebinding style Host header', async () => {
    const { port } = await start();
    expect((await http(port, { method: 'GET', path: '/health', headers: { host: 'evil.example.com' } })).status).toBe(403);
  });
  it('rejects an expired pairing before it was ever established', async () => {
    let t = Date.now();
    const ch = createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema', 'preview'], now: t });
    const { port } = await start(ch, recordingRunner(), () => t);
    t += 121_000;
    expect((await http(port, { headers: JSON_ORIGIN, body: await signed(ch, 1, { type: 'status' }) })).status).toBe(401);
  });
  it('end to end: the Studio client and the CLI connector talk through the companion', async () => {
    const { ch, port } = await start();
    const code = parsePairingCode(`${ch.pairingId}.${ch.nonce}`);
    expect(code).not.toBeNull();
    const runner = new CompanionCliRunner({
      port,
      code: code!,
      host: HOST,
      origin: ORIGIN,
      fetchImpl: ((url: string, init: RequestInit) => http(port, { path: new URL(url).pathname, headers: JSON_ORIGIN, body: init.body as string }).then((r) => new Response(r.body, { status: r.status }))) as typeof fetch,
    });
    const c = new M365CliConnector(runner);
    const conn = await c.connect({});
    expect(conn.identity.displayNameMasked).toBe('a***@example.com');
    const site = { tenantHost: HOST, siteServerRelativeUrl: '/sites/Projects' };
    expect(await c.listLists(site)).toHaveLength(1);
    expect((await c.getListSchema({ site, listId: FIXTURE_LIST_ID })).fields.length).toBeGreaterThan(5);
    expect((await c.previewItems({ site, listId: FIXTURE_LIST_ID }, { top: 5, fields: ['Title'] })).items).toHaveLength(1);
  });
  it('parses pairing codes strictly', () => {
    expect(parsePairingCode('short.code')).toBeNull();
    expect(parsePairingCode('a'.repeat(16) + '.' + 'b'.repeat(32))).toEqual({ pairingId: 'a'.repeat(16), nonce: 'b'.repeat(32) });
    expect(parsePairingCode('a'.repeat(16) + '.' + 'b'.repeat(32) + ' --x')).toBeNull();
  });
});
