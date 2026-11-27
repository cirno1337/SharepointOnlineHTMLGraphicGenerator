import { describe, expect, it } from 'vitest';
import {
  MAX_PAYLOAD_BYTES,
  MAX_PAIRING_TTL_MS,
  PAIRING_TTL_MS,
  PairingVerifier,
  REQUEST_TTL_MS,
  createPairing,
  signRequest,
  type PairingChallenge,
  type SignedRequest,
} from '../src/core/bridge/protocol';
import { planConnectorSwitch } from '../src/core/connectors/select';
import type { ConnectionIdentity } from '../src/core/connectors/types';

const ORIGIN = 'http://localhost:5173';
const HOST = 'contoso.sharepoint.com';

function setup(over: Partial<Parameters<typeof createPairing>[0]> = {}) {
  let t = 1_000_000;
  const challenge = createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema', 'preview'], now: t, ...over });
  const verifier = new PairingVerifier(challenge, () => t);
  const sign = (id: number, payload = '{"op":"x"}', patch: Partial<Omit<SignedRequest, 'mac' | 'payloadHash'>> = {}, nonce = challenge.nonce) =>
    signRequest(nonce, { pairingId: challenge.pairingId, requestId: id, expiresAt: t + 10_000, operation: 'schema', host: HOST, origin: ORIGIN, ...patch }, payload);
  return { challenge, verifier, sign, advance: (ms: number) => (t += ms), now: () => t };
}

describe('pairing challenge', () => {
  it('is random, short-lived (at most 2 minutes) and bound to a host and origin', () => {
    const a = createPairing({ host: 'Contoso.SharePoint.com', origin: ORIGIN, allowedOperations: ['schema'], now: 0 });
    const b = createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema'], now: 0 });
    expect(a.pairingId).not.toBe(b.pairingId);
    expect(a.nonce).not.toBe(b.nonce);
    expect(a.nonce.length).toBeGreaterThanOrEqual(32);
    expect(a.host).toBe(HOST);
    expect(a.expiresAt).toBe(PAIRING_TTL_MS);
    expect(createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema'], now: 0, ttlMs: 600_000 }).expiresAt).toBe(600_000); // an explicit opt-in up to 10 minutes
    expect(createPairing({ host: HOST, origin: ORIGIN, allowedOperations: ['schema'], now: 0, ttlMs: 3_600_000 }).expiresAt).toBe(MAX_PAIRING_TTL_MS);
  });
});

describe('request verification', () => {
  it('accepts a correctly signed request', async () => {
    const s = setup();
    const req = await s.sign(1);
    expect(await s.verifier.verify(req, '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: true });
  });
  it('rejects a replayed request and any non-increasing request id', async () => {
    const s = setup();
    const r1 = await s.sign(1);
    expect((await s.verifier.verify(r1, '{"op":"x"}', ORIGIN, HOST)).ok).toBe(true);
    expect(await s.verifier.verify(r1, '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'replay' });
    expect((await s.verifier.verify(await s.sign(5), '{"op":"x"}', ORIGIN, HOST)).ok).toBe(true);
    expect(await s.verifier.verify(await s.sign(3), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'replay' });
    expect(await s.verifier.verify(await s.sign(0), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'replay' });
  });
  it('rejects an expired pairing before it is established and an expired or far-future request', async () => {
    const s = setup();
    s.advance(PAIRING_TTL_MS + 1);
    expect(await s.verifier.verify(await s.sign(1, '{"op":"x"}', { expiresAt: s.now() + 5000 }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'expired-pairing' });
    const t = setup();
    expect(await t.verifier.verify(await t.sign(1, '{"op":"x"}', { expiresAt: t.now() - 1 }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'expired-request' });
    expect(await t.verifier.verify(await t.sign(2, '{"op":"x"}', { expiresAt: t.now() + REQUEST_TTL_MS + 1000 }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'expired-request' });
  });
  it('keeps an established pairing usable after the first 2 minutes only with fresh signed requests', async () => {
    const s = setup();
    expect((await s.verifier.verify(await s.sign(1), '{"op":"x"}', ORIGIN, HOST)).ok).toBe(true);
    s.advance(PAIRING_TTL_MS * 5);
    expect((await s.verifier.verify(await s.sign(2, '{"op":"x"}', { expiresAt: s.now() + 5000 }), '{"op":"x"}', ORIGIN, HOST)).ok).toBe(true);
  });
  it('a failed first request does not establish the pairing', async () => {
    const s = setup();
    expect((await s.verifier.verify(await s.sign(1, '{"op":"x"}', {}, 'wrong-nonce-wrong-nonce-wrong-nonce'), '{"op":"x"}', ORIGIN, HOST)).ok).toBe(false);
    s.advance(PAIRING_TTL_MS + 1);
    expect(await s.verifier.verify(await s.sign(2, '{"op":"x"}', { expiresAt: s.now() + 5000 }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'expired-pairing' });
  });
  it('rejects the wrong origin, a changed SharePoint host and an operation outside the pairing', async () => {
    const s = setup();
    expect(await s.verifier.verify(await s.sign(1), '{"op":"x"}', 'http://localhost:9999', HOST)).toEqual({ ok: false, reason: 'wrong-origin' });
    expect(await s.verifier.verify(await s.sign(2, '{"op":"x"}', { origin: 'http://evil.example.com' }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'wrong-origin' });
    expect(await s.verifier.verify(await s.sign(3), '{"op":"x"}', ORIGIN, 'other.sharepoint.com')).toEqual({ ok: false, reason: 'wrong-host' });
    expect(await s.verifier.verify(await s.sign(4, '{"op":"x"}', { host: 'other.sharepoint.com' }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'wrong-host' });
    const narrow = setup({ allowedOperations: ['schema'] });
    expect(await narrow.verifier.verify(await narrow.sign(1, '{"op":"x"}', { operation: 'preview' }), '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'operation-not-allowed' });
  });
  it('rejects a bad MAC, a tampered request or payload, an unknown pairing and oversized payloads', async () => {
    const s = setup();
    const good = await s.sign(1);
    expect(await s.verifier.verify({ ...good, operation: 'preview' }, '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'bad-mac' });
    expect(await s.verifier.verify({ ...good, requestId: 9 }, '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'bad-mac' });
    expect(await s.verifier.verify(good, '{"op":"tampered"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'payload-mismatch' });
    expect(await s.verifier.verify({ ...good, pairingId: 'someone-else' }, '{"op":"x"}', ORIGIN, HOST)).toEqual({ ok: false, reason: 'unknown-pairing' });
    const big = 'x'.repeat(MAX_PAYLOAD_BYTES + 1);
    expect(await s.verifier.verify(await s.sign(2, big), big, ORIGIN, HOST)).toEqual({ ok: false, reason: 'payload-too-large' });
    expect((await s.verifier.verify(await s.sign(1, '{"op":"x"}', {}, 'wrong-nonce-wrong-nonce-wrong-nonce'), '{"op":"x"}', ORIGIN, HOST)).ok).toBe(false);
  });
  it('a verifier for one pairing never accepts another pairing’s requests', async () => {
    const a = setup();
    const b = setup();
    const req = await a.sign(1);
    expect(await b.verifier.verify(req, '{"op":"x"}', ORIGIN, HOST)).toMatchObject({ ok: false });
  });
  it('stores nothing persistent (no storage, cookie or network API is touched)', () => {
    const src = String(PairingVerifier) + String(createPairing) + String(signRequest);
    for (const banned of ['localStorage', 'sessionStorage', 'document.cookie', 'fetch(', 'indexedDB']) expect(src).not.toContain(banned);
  });
});

describe('connector identity and switching', () => {
  const id = (connector: ConnectionIdentity['connector'], masked?: string): ConnectionIdentity => ({ connector, ...(masked ? { displayNameMasked: masked } : {}), authenticated: connector !== 'schema-import', permissionMode: connector === 'schema-import' ? 'offline' : 'delegated' });
  const avail = (kind: ConnectionIdentity['connector'], available: boolean, masked?: string) => ({ kind, available, ...(available ? { identity: id(kind, masked) } : {}) });

  it('prefers Browser Bridge, then the CLI, then schema import', () => {
    expect(planConnectorSwitch(null, [avail('browser-bridge', true, 'a***@x.com'), avail('m365-cli', true, 'a***@x.com'), avail('schema-import', true)]).next).toBe('browser-bridge');
    expect(planConnectorSwitch(null, [avail('browser-bridge', false), avail('m365-cli', true, 'a***@x.com'), avail('schema-import', true)]).next).toBe('m365-cli');
    expect(planConnectorSwitch(null, [avail('browser-bridge', false), avail('m365-cli', false), avail('schema-import', true)]).next).toBe('schema-import');
    expect(planConnectorSwitch(null, [avail('browser-bridge', false)]).next).toBeNull();
  });
  it('never silently switches identity', () => {
    const plan = planConnectorSwitch(id('browser-bridge', 'a***@x.com'), [avail('browser-bridge', false), avail('m365-cli', true, 'b***@x.com')]);
    expect(plan).toMatchObject({ next: 'm365-cli', requiresConfirmation: true });
    expect(plan.prompt).toBe('Browser Bridge is unavailable. Continue using the Microsoft 365 CLI session signed in as b***@x.com?');
  });
  it('does not need confirmation when the masked identity matches, offline, or the connector is unchanged', () => {
    expect(planConnectorSwitch(id('browser-bridge', 'a***@x.com'), [avail('browser-bridge', false), avail('m365-cli', true, 'a***@x.com')]).requiresConfirmation).toBe(false);
    expect(planConnectorSwitch(id('m365-cli', 'a***@x.com'), [avail('schema-import', true), avail('browser-bridge', false), avail('m365-cli', false)]).requiresConfirmation).toBe(false);
    expect(planConnectorSwitch(id('m365-cli', 'a***@x.com'), [avail('m365-cli', true, 'z***@y.com')]).requiresConfirmation).toBe(false);
  });
  it('requires confirmation when an identity is unknown', () => {
    expect(planConnectorSwitch(id('browser-bridge'), [avail('browser-bridge', false), avail('m365-cli', true, 'a***@x.com')]).requiresConfirmation).toBe(true);
  });
});

export type { PairingChallenge };
