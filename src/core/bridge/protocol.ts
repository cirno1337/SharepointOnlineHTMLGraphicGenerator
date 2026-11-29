/**
 * Channel protocol shared by the local companion and the (not yet shipped) Browser Bridge. Pure functions over
 * WebCrypto so the same code runs in Node and in a browser. Security properties enforced here:
 *  - pairings expire (at most 2 minutes) and are single use;
 *  - every request is authenticated with an HMAC over its canonical form (pairing id, monotonic request id,
 *    expiry, operation, target host, origin and payload hash);
 *  - replays, expired requests, a wrong origin, a changed host, an operation outside the pairing's allow-list and
 *    oversized payloads are rejected before any work is done;
 *  - no secret is persisted by this module.
 */
export const PAIRING_TTL_MS = 120_000;
export const MAX_REQUEST_BYTES = 16 * 1024;
export const MAX_PAYLOAD_BYTES = 2 * 1024 * 1024;
export const REQUEST_TTL_MS = 30_000;

/**
 * `schema` and `preview` are Studio requests (read categories); `connect`, `poll` and `deliver` are the extension's
 * requests; `job` is the companion's signed answer to the extension (so a fake companion cannot feed it work);
 * `disconnect` ends the session (sent by either side); `reconnect` is Studio asking the companion for a one-time
 * resume challenge after the extension's worker was suspended (M4.1).
 */
export type BridgeOperation = 'schema' | 'preview' | 'connect' | 'poll' | 'deliver' | 'job' | 'disconnect' | 'reconnect';

export const STUDIO_OPERATIONS: BridgeOperation[] = ['schema', 'preview', 'disconnect', 'reconnect'];
export const EXTENSION_OPERATIONS: BridgeOperation[] = ['connect', 'poll', 'deliver', 'disconnect'];

/** Session lifetimes (F11): idle 30 min, absolute 2 h, pairing 2 min (above). */
export const SESSION_IDLE_MS = 30 * 60_000;
export const SESSION_MAX_MS = 2 * 60 * 60_000;
/** Hard ceilings for the opt-in companion flags (--pairing-minutes, --session-hours). Defaults above never change. */
export const MAX_PAIRING_TTL_MS = 10 * 60_000;
export const MAX_SESSION_MS = 8 * 60 * 60_000;

/**
 * `<pairingId>.<nonce>.<port>.<sharepointHost>`: what the companion prints for the Browser Bridge. Not persisted.
 * A reconnect code (M4.1) is `r.<resumeSalt>.<pairingId>.<epochKey>.<port>.<host>`: `nonce` then holds the epoch key
 * derived from the pairing nonce and a one-time salt issued by the companion, never the pairing nonce itself.
 */
export interface BridgeCode {
  pairingId: string;
  nonce: string;
  port: number;
  host: string;
  /** Present only in a reconnect code. */
  resumeSalt?: string;
}

export function formatBridgeCode(c: BridgeCode): string {
  const base = `${c.pairingId}.${c.nonce}.${c.port}.${c.host}`;
  return c.resumeSalt ? `r.${c.resumeSalt}.${base}` : base;
}

export function parseBridgeCode(text: string): BridgeCode | null {
  let rest = text.trim();
  let resumeSalt: string | undefined;
  const r = /^r\.([A-Za-z0-9_-]{16,64})\.(.+)$/.exec(rest);
  if (r) {
    resumeSalt = r[1] as string;
    rest = r[2] as string;
  }
  const m = /^([A-Za-z0-9_-]{16,64})\.([A-Za-z0-9_-]{32,128})\.(\d{2,5})\.([a-z0-9][a-z0-9.-]{3,120})$/.exec(rest);
  if (!m) return null;
  const port = Number(m[3]);
  if (port < 1024 || port > 65535) return null;
  return { pairingId: m[1] as string, nonce: m[2] as string, port, host: (m[4] as string).toLowerCase(), ...(resumeSalt ? { resumeSalt } : {}) };
}

export interface PairingChallenge {
  pairingId: string;
  nonce: string;
  expiresAt: number;
  /** Requested SharePoint hostname. */
  host: string;
  /** localhost origin the pairing is bound to. */
  origin: string;
  allowedOperations: BridgeOperation[];
}

const enc = new TextEncoder();

function b64url(bytes: Uint8Array): string {
  let s = '';
  for (const b of bytes) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

export function randomToken(bytes = 32): string {
  const a = new Uint8Array(bytes);
  crypto.getRandomValues(a);
  return b64url(a);
}

async function hmac(secret: string, message: string): Promise<string> {
  const key = await crypto.subtle.importKey('raw', enc.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  return b64url(new Uint8Array(await crypto.subtle.sign('HMAC', key, enc.encode(message))));
}

/**
 * Key of one resumed worker epoch: HMAC(pairing nonce, ["resume", pairingId, salt]). Only a holder of the pairing
 * nonce (Studio, the companion) can compute it, so a reconnect code never reveals the nonce, and a key is useless once
 * its salt is consumed, superseded or expired.
 */
export function deriveResumeKey(nonce: string, pairingId: string, salt: string): Promise<string> {
  return hmac(nonce, JSON.stringify(['resume', pairingId, salt]));
}

export async function sha256b64(text: string): Promise<string> {
  return b64url(new Uint8Array(await crypto.subtle.digest('SHA-256', enc.encode(text))));
}

export function timingSafeEqualStr(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let r = 0;
  for (let i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}

/** Studio side: create a short-lived challenge. */
export function createPairing(input: { host: string; origin: string; allowedOperations: BridgeOperation[]; now?: number; ttlMs?: number }): PairingChallenge {
  const now = input.now ?? Date.now();
  return {
    pairingId: randomToken(16),
    nonce: randomToken(32),
    expiresAt: now + Math.min(input.ttlMs ?? PAIRING_TTL_MS, MAX_PAIRING_TTL_MS),
    host: input.host.toLowerCase(),
    origin: input.origin,
    allowedOperations: [...input.allowedOperations],
  };
}

export interface SignedRequest {
  pairingId: string;
  requestId: number;
  expiresAt: number;
  operation: BridgeOperation;
  host: string;
  origin: string;
  payloadHash: string;
  mac: string;
}

function canonical(r: Omit<SignedRequest, 'mac'>): string {
  return JSON.stringify([r.pairingId, r.requestId, r.expiresAt, r.operation, r.host, r.origin, r.payloadHash]);
}

/** Bridge side: sign a request with the pairing nonce (the shared secret established by the user's confirmation). */
export async function signRequest(nonce: string, req: Omit<SignedRequest, 'mac' | 'payloadHash'>, payload: string): Promise<SignedRequest> {
  const payloadHash = await sha256b64(payload);
  const body = { ...req, host: req.host.toLowerCase(), payloadHash };
  return { ...body, mac: await hmac(nonce, canonical(body)) };
}

export type RejectReason =
  | 'unknown-pairing'
  | 'expired-pairing'
  | 'expired-request'
  | 'replay'
  | 'bad-mac'
  | 'wrong-origin'
  | 'wrong-host'
  | 'operation-not-allowed'
  | 'payload-too-large'
  | 'payload-mismatch';

export type Verdict = { ok: true } | { ok: false; reason: RejectReason };

/** Verifies requests for ONE pairing. Keeps only in-memory state (last request id). */
export class PairingVerifier {
  private lastRequestId = 0;
  private established = false;

  constructor(
    private readonly challenge: PairingChallenge,
    private readonly now: () => number = Date.now,
  ) {}

  async verify(req: SignedRequest, payload: string, origin: string, host: string): Promise<Verdict> {
    const c = this.challenge;
    if (req.pairingId !== c.pairingId) return { ok: false, reason: 'unknown-pairing' };
    const t = this.now();
    if (t > c.expiresAt && !this.established) return { ok: false, reason: 'expired-pairing' };
    if (enc.encode(payload).length > MAX_PAYLOAD_BYTES) return { ok: false, reason: 'payload-too-large' };
    if (origin !== c.origin || req.origin !== c.origin) return { ok: false, reason: 'wrong-origin' };
    if (host.toLowerCase() !== c.host || req.host.toLowerCase() !== c.host) return { ok: false, reason: 'wrong-host' };
    if (!c.allowedOperations.includes(req.operation)) return { ok: false, reason: 'operation-not-allowed' };
    if (req.expiresAt < t || req.expiresAt > t + REQUEST_TTL_MS) return { ok: false, reason: 'expired-request' };
    const expected = await hmac(c.nonce, canonical(req));
    if (!timingSafeEqualStr(expected, req.mac)) return { ok: false, reason: 'bad-mac' };
    if (req.payloadHash !== (await sha256b64(payload))) return { ok: false, reason: 'payload-mismatch' };
    if (!Number.isInteger(req.requestId) || req.requestId <= this.lastRequestId) return { ok: false, reason: 'replay' };
    this.lastRequestId = req.requestId;
    this.established = true; // only a correctly signed first request establishes the pairing
    return { ok: true };
  }
}
