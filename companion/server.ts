import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import { BridgeBroker } from '../src/core/bridge/broker';
import { MAX_MINIMIZED_BYTES } from '../src/core/bridge/minimized';
import { deriveResumeKey, EXTENSION_OPERATIONS, MAX_REQUEST_BYTES, PAIRING_TTL_MS, PairingVerifier, randomToken, REQUEST_TTL_MS, signRequest, timingSafeEqualStr, type BridgeOperation, type PairingChallenge, type RejectReason, type SignedRequest } from '../src/core/bridge/protocol';
import { bridgeOperationOf } from '../src/core/connectors/cli/companionClient';
import { validateCliOperation, type CliOperationRunner } from '../src/core/connectors/cli/operations';
import { ConnectorError } from '../src/core/connectors/types';
import { parseSharePointTarget } from '../src/core/sharepoint/url';

export interface CompanionServerOptions {
  challenge: PairingChallenge;
  runner: CliOperationRunner;
  /** Exact Studio origins allowed to call the companion (for example http://localhost:5173). */
  allowedOrigins: string[];
  now?: () => number;
  /** Session state shared with the process (idle 30 min / absolute 2 h / explicit disconnect). */
  broker?: BridgeBroker;
  /** How long an extension poll is held open. */
  pollHoldMs?: number;
  /** How long Studio waits for the tab's answer. */
  jobTimeoutMs?: number;
  /** How long a reconnect challenge stays valid (the companion's pairing window; default 2 minutes). */
  resumeTtlMs?: number;
}

const LOOPBACK = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1']);
const HOST_HEADER = /^(127\.0\.0\.1|localhost):\d{1,5}$/i;
/** Chromium extension origins only: 32 characters a-p. Pinned to the first extension that completes a signed connect. */
const EXTENSION_ORIGIN = /^chrome-extension:\/\/[a-p]{32}$/;

const STATUS_BY_CODE: Record<string, number> = {
  'session-expired': 410,
  'extension-not-connected': 409,
  'bridge-busy': 429,
  timeout: 504,
  'invalid-input': 400,
  'malformed-output': 502,
  'response-too-large': 502,
};

/**
 * Local companion HTTP API. It binds to 127.0.0.1 only (see main.ts) and accepts nothing privileged without a
 * signed request: HMAC over the canonical request, pairing expiry, monotonic request ids (replay), exact Origin,
 * exact Host header (DNS rebinding), SharePoint host binding and a 16 KB control-message limit (the one data
 * message, a minimized result, is capped at 1 MB and re-validated). `/health` returns no tenant or user detail.
 *
 * Studio routes (exact Studio origin, all signed): `/v1/op` (CLI), `/v1/bridge/status`, `/v1/bridge/job`, `/v1/bridge/disconnect`.
 * Extension routes (one pinned chrome-extension origin): `/v1/bridge/connect|poll|deliver|disconnect`, and every
 * answer to the extension is itself signed so a fake companion on the port cannot feed it work.
 */
export function createCompanionServer(options: CompanionServerOptions): Server {
  const now = options.now ?? Date.now;
  const broker = options.broker ?? new BridgeBroker({ now });
  const studioVerifier = new PairingVerifier(options.challenge, now);
  const allowed = new Set(options.allowedOrigins);
  /**
   * The pinned extension and its current worker epoch. Epoch 1 signs with the pairing nonce; every resumed epoch signs
   * with its own key derived from a one-time salt (see /v1/bridge/reconnect). Requests of an older epoch fail the MAC.
   */
  let ext: { origin: string; verifier: PairingVerifier; key: string; epoch: number } | null = null;
  /** At most one outstanding reconnect challenge: single use, short-lived, only while the extension is paused. */
  let resume: { salt: string; expiresAt: number } | null = null;
  /** The salt of a resume connect that is being verified right now (a concurrent attempt is told to retry). */
  let claiming: string | null = null;
  const resumeTtlMs = options.resumeTtlMs ?? PAIRING_TTL_MS;
  let respId = 0;

  const send = (res: ServerResponse, status: number, body: unknown, origin?: string) => {
    const headers: Record<string, string> = { 'content-type': 'application/json', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' };
    if (origin && (allowed.has(origin) || EXTENSION_ORIGIN.test(origin))) {
      headers['access-control-allow-origin'] = origin;
      headers.vary = 'Origin';
    }
    res.writeHead(status, headers);
    res.end(JSON.stringify(body));
  };
  const reject = (res: ServerResponse, status: number, reason: string, origin?: string) => send(res, status, { ok: false, reason }, origin);
  const failWith = (res: ServerResponse, e: unknown, origin?: string) => {
    const code = e instanceof ConnectorError ? e.code : 'internal-error';
    return reject(res, STATUS_BY_CODE[code] ?? 500, code, origin);
  };

  const readBody = (req: IncomingMessage, limit: number): Promise<string | null> =>
    new Promise((resolve) => {
      let size = 0;
      const chunks: Buffer[] = [];
      let over = false;
      req.on('data', (c: Buffer) => {
        size += c.length;
        if (size > limit) {
          over = true;
          req.destroy();
          return;
        }
        chunks.push(c);
      });
      req.on('end', () => resolve(over ? null : Buffer.concat(chunks).toString('utf8')));
      req.on('error', () => resolve(null));
      req.on('close', () => over && resolve(null));
    });

  /** A response to the extension that it can authenticate: a signed `job` envelope over the payload. */
  const signedAnswer = async (res: ServerResponse, localPort: number, body: unknown, origin: string) => {
    const payload = JSON.stringify(body);
    respId += 1;
    const request = await signRequest(ext?.key ?? options.challenge.nonce, { pairingId: options.challenge.pairingId, requestId: respId, expiresAt: now() + REQUEST_TTL_MS - 1000, operation: 'job', host: options.challenge.host, origin: `http://127.0.0.1:${localPort}` }, payload);
    // Host permission normally makes CORS unnecessary; the exact extension origin is echoed so a stricter browser also works.
    const headers = { 'content-type': 'application/json', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff', 'access-control-allow-origin': origin, vary: 'Origin' };
    res.writeHead(200, headers);
    res.end(JSON.stringify({ ok: true, payload, request }));
  };

  const parseEnvelope = (text: string): { request: SignedRequest; payload: string } | null => {
    try {
      const p = JSON.parse(text) as { request?: SignedRequest; payload?: string };
      if (!p || typeof p.payload !== 'string' || !p.request || typeof p.request !== 'object') return null;
      return { request: p.request, payload: p.payload };
    } catch {
      return null;
    }
  };

  return createServer((req, res) => {
    void (async () => {
      const origin = typeof req.headers.origin === 'string' ? req.headers.origin : undefined;
      if (!LOOPBACK.has(req.socket.remoteAddress ?? '')) return reject(res, 403, 'not-loopback');
      if (!HOST_HEADER.test(req.headers.host ?? '')) return reject(res, 403, 'bad-host-header');
      const url = (req.url ?? '').split('?')[0] ?? '';
      const localPort = req.socket.localPort ?? 0;

      if (req.method === 'GET' && url === '/health') return send(res, 200, { status: 'ok' });

      // ---- extension routes -------------------------------------------------------------------------------
      if (/^\/v1\/bridge\/(connect|poll|deliver)$/.test(url) || (url === '/v1/bridge/disconnect' && origin !== undefined && EXTENSION_ORIGIN.test(origin))) {
        if (!origin || !EXTENSION_ORIGIN.test(origin) || allowed.has(origin)) return reject(res, 403, 'wrong-origin');
        if (ext && ext.origin !== origin) return reject(res, 403, 'wrong-origin');
        if (req.method === 'OPTIONS') {
          // preflight carries no secret and grants nothing: the POST itself must still carry a valid signature
          res.writeHead(204, { 'access-control-allow-origin': origin, 'access-control-allow-methods': 'POST', 'access-control-allow-headers': 'content-type', 'access-control-max-age': '60', vary: 'Origin' });
          return res.end();
        }
        if (req.method !== 'POST') return reject(res, 405, 'method-not-allowed');
        if (!/^application\/json\b/i.test(req.headers['content-type'] ?? '')) return reject(res, 415, 'unsupported-media-type');
        const route = url.slice('/v1/bridge/'.length) as 'connect' | 'poll' | 'deliver' | 'disconnect';
        const text = await readBody(req, route === 'deliver' ? MAX_MINIMIZED_BYTES + 64 * 1024 : MAX_REQUEST_BYTES);
        if (text === null) return reject(res, 413, 'payload-too-large');
        const env = parseEnvelope(text);
        if (!env) return reject(res, 400, 'bad-request');
        if (env.request.operation !== route) return reject(res, 403, 'operation-not-allowed');
        try {
          broker.assertAlive();
        } catch (e) {
          resume = null;
          return failWith(res, e);
        }
        const salt = route === 'connect' ? resumeSaltOf(env.payload) : undefined;
        let verifier: PairingVerifier;
        let key = options.challenge.nonce;
        let claimed: { salt: string; expiresAt: number } | null = null;
        if (salt !== undefined) {
          // a restarted worker proving the session relationship with a fresh, single-use, unexpired challenge
          if (claiming !== null && timingSafeEqualStr(claiming, salt)) return reject(res, 409, 'resume-busy');
          if (!ext || !resume || !timingSafeEqualStr(resume.salt, salt)) return reject(res, 401, 'resume-unknown');
          if (now() > resume.expiresAt) return reject(res, 401, 'resume-expired');
          // audit M1: a reconnect is only for a paused extension; a live one invalidates any outstanding code
          if (broker.extensionState() !== 'paused') {
            resume = null;
            return reject(res, 409, 'extension-connected');
          }
          // claimed synchronously, before any await: a concurrent connect with the same code finds nothing to use
          claimed = resume;
          resume = null;
          claiming = salt;
          key = await deriveResumeKey(options.challenge.nonce, options.challenge.pairingId, salt);
          verifier = new PairingVerifier({ ...options.challenge, nonce: key, expiresAt: claimed.expiresAt, origin, allowedOperations: EXTENSION_OPERATIONS as BridgeOperation[] }, now);
        } else {
          verifier = ext?.verifier ?? new PairingVerifier({ ...options.challenge, origin, allowedOperations: EXTENSION_OPERATIONS as BridgeOperation[] }, now);
        }
        const verdict = await verifier.verify(env.request, env.payload, origin, options.challenge.host);
        if (claimed) claiming = null;
        if (!verdict.ok) {
          if (claimed && resume === null && broker.extensionState() === 'paused') resume = claimed; // a refused attempt does not burn the user's code
          return reject(res, statusFor(verdict.reason), verdict.reason);
        }
        // audit L3: a request verified under an epoch that was replaced while it was being checked is not acted on
        if (!claimed && ext && ext.verifier !== verifier) return reject(res, 401, 'stale-epoch');
        if (claimed && ext) ext = { origin, verifier, key, epoch: ext.epoch + 1 }; // the code is consumed for good
        // audit M1: a verified request of the current epoch proves the worker is live: no reconnect code stays usable
        else if (route === 'poll' || route === 'deliver') resume = null;
        ext ??= { origin, verifier, key, epoch: 1 };
        try {
          if (route === 'connect') {
            broker.extensionConnect();
            return await signedAnswer(res, localPort, { connected: true, epoch: ext.epoch }, origin);
          }
          if (route === 'poll') {
            const ac = new AbortController();
            let dispatched: string | null = null;
            // the held request closing before an answer means the worker was terminated: Studio sees "paused" at once
            res.on('close', () => {
              if (res.writableFinished) return;
              ac.abort();
              if (dispatched) broker.dispatchLost(dispatched); // audit M2: a job handed to a dead poll fails fast
            });
            // audit L4: the socket may already be gone (closed while the request was being verified)
            if (req.socket.destroyed || res.destroyed) {
              broker.extensionLost();
              return;
            }
            const job = await broker.poll(options.pollHoldMs ?? 25_000, ac.signal);
            if (ac.signal.aborted) {
              if (job) broker.dispatchLost(job.jobId);
              return;
            }
            dispatched = job?.jobId ?? null;
            return await signedAnswer(res, localPort, { job }, origin);
          }
          if (route === 'deliver') {
            broker.deliver(env.payload);
            return await signedAnswer(res, localPort, { delivered: true }, origin);
          }
          broker.disconnect();
          return await signedAnswer(res, localPort, { disconnected: true }, origin);
        } catch (e) {
          return failWith(res, e);
        }
      }

      // ---- Studio routes ------------------------------------------------------------------------------------
      if (url !== '/v1/op' && url !== '/v1/bridge/status' && url !== '/v1/bridge/job' && url !== '/v1/bridge/disconnect' && url !== '/v1/bridge/reconnect') return reject(res, 404, 'not-found');
      if (!origin || !allowed.has(origin)) return reject(res, 403, 'wrong-origin');
      if (req.method === 'OPTIONS') {
        res.writeHead(204, { 'access-control-allow-origin': origin, 'access-control-allow-methods': 'POST', 'access-control-allow-headers': 'content-type', 'access-control-max-age': '60', vary: 'Origin' });
        return res.end();
      }

      if (req.method !== 'POST') return reject(res, 405, 'method-not-allowed', origin);
      if (!/^application\/json\b/i.test(req.headers['content-type'] ?? '')) return reject(res, 415, 'unsupported-media-type', origin);

      const text = await readBody(req, MAX_REQUEST_BYTES);
      if (text === null) return reject(res, 413, 'payload-too-large', origin);
      const env = parseEnvelope(text);
      if (!env) return reject(res, 400, 'bad-request', origin);
      try {
        broker.assertAlive();
      } catch (e) {
        resume = null;
        return failWith(res, e, origin);
      }

      if (url === '/v1/bridge/status') {
        // Signed like every Studio request: it is the first request that establishes the pairing, and it reveals nothing to a caller without the code.
        if (env.request.operation !== 'schema') return reject(res, 403, 'operation-not-allowed', origin);
        const v = await studioVerifier.verify(env.request, env.payload, origin, options.challenge.host);
        if (!v.ok) return reject(res, statusFor(v.reason), v.reason, origin);
        broker.touch();
        const s = broker.status();
        return send(res, 200, { ok: true, host: options.challenge.host, extensionConnected: s.extensionConnected, extension: s.extension, lastExtensionContactAt: s.lastExtensionContactAt, busy: s.busy, ended: s.ended, idleExpiresAt: s.idleExpiresAt, maxExpiresAt: s.maxExpiresAt, idleMs: s.idleMs, maxMs: s.maxMs, pairingExpiresAt: options.challenge.expiresAt, resumeExpiresAt: resume && now() <= resume.expiresAt ? resume.expiresAt : null }, origin);
      }

      if (url === '/v1/bridge/reconnect') {
        if (env.request.operation !== 'reconnect') return reject(res, 403, 'operation-not-allowed', origin);
        const v = await studioVerifier.verify(env.request, env.payload, origin, options.challenge.host);
        if (!v.ok) return reject(res, statusFor(v.reason), v.reason, origin);
        broker.touch();
        const state = broker.status().extension;
        if (!ext || state === 'waiting') return reject(res, 409, 'extension-not-connected', origin);
        if (state === 'connected') return reject(res, 409, 'extension-connected', origin);
        // a fresh salt replaces any earlier one: only the newest reconnect code works
        resume = { salt: randomToken(16), expiresAt: now() + resumeTtlMs };
        return send(res, 200, { ok: true, resumeSalt: resume.salt, resumeExpiresAt: resume.expiresAt }, origin);
      }

      if (url === '/v1/bridge/disconnect') {
        if (env.request.operation !== 'disconnect') return reject(res, 403, 'operation-not-allowed', origin);
        const v = await studioVerifier.verify(env.request, env.payload, origin, options.challenge.host);
        if (!v.ok) return reject(res, statusFor(v.reason), v.reason, origin);
        resume = null;
        broker.disconnect();
        return send(res, 200, { ok: true }, origin);
      }

      if (url === '/v1/bridge/job') {
        let body: Record<string, unknown>;
        try {
          body = JSON.parse(env.payload) as Record<string, unknown>;
        } catch {
          return reject(res, 400, 'bad-json', origin);
        }
        const expectedOp: BridgeOperation = body.op === 'LIST_ITEMS_PREVIEW' ? 'preview' : 'schema';
        if (env.request.operation !== expectedOp) return reject(res, 403, 'operation-not-allowed', origin);
        const v = await studioVerifier.verify(env.request, env.payload, origin, options.challenge.host);
        if (!v.ok) return reject(res, statusFor(v.reason), v.reason, origin);
        try {
          const result = await broker.submit({ ...body, jobId: newJobId() }, options.jobTimeoutMs);
          return send(res, 200, { ok: true, result }, origin);
        } catch (e) {
          return failWith(res, e, origin);
        }
      }

      // /v1/op (CLI)
      let op;
      try {
        op = validateCliOperation(JSON.parse(env.payload));
      } catch (e) {
        return reject(res, 400, e instanceof ConnectorError ? 'operation-not-allowed' : 'bad-json', origin);
      }
      if (bridgeOperationOf(op) !== env.request.operation) return reject(res, 403, 'operation-not-allowed', origin);
      let host = options.challenge.host;
      if ('siteUrl' in op) {
        const t = parseSharePointTarget(op.siteUrl);
        if (!t.ok) return reject(res, 400, 'bad-site-url', origin);
        host = t.target.tenantHost;
      }
      const verdict = await studioVerifier.verify(env.request, env.payload, origin, host);
      if (!verdict.ok) return reject(res, statusFor(verdict.reason), verdict.reason, origin);
      try {
        broker.touch();
      } catch (e) {
        return failWith(res, e, origin);
      }
      const ac = new AbortController();
      res.on('close', () => ac.abort());
      const result = await options.runner.execute(op, { timeoutMs: 15_000, maxOutputBytes: 2_000_000, signal: ac.signal });
      return send(res, 200, { ok: true, result }, origin);
    })().catch(() => {
      if (!res.headersSent) reject(res, 500, 'internal-error');
    });
  });
}

/** The optional resume salt of an extension connect payload ({} or {"resumeSalt":"..."}). */
function resumeSaltOf(payload: string): string | undefined {
  try {
    const p = JSON.parse(payload) as { resumeSalt?: unknown } | null;
    return p && typeof p.resumeSalt === 'string' && /^[A-Za-z0-9_-]{16,64}$/.test(p.resumeSalt) ? p.resumeSalt : undefined;
  } catch {
    return undefined;
  }
}

function newJobId(): string {
  const a = new Uint8Array(18);
  crypto.getRandomValues(a);
  return Buffer.from(a).toString('base64url');
}

function statusFor(r: RejectReason): number {
  return r === 'replay' ? 409 : r === 'payload-too-large' ? 413 : r === 'wrong-origin' || r === 'wrong-host' || r === 'operation-not-allowed' ? 403 : 401;
}
