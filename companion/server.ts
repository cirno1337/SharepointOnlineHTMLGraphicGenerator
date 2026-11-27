import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import { MAX_REQUEST_BYTES, PairingVerifier, type PairingChallenge, type RejectReason, type SignedRequest } from '../src/core/bridge/protocol';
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
}

const LOOPBACK = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1']);
const HOST_HEADER = /^(127\.0\.0\.1|localhost):\d{1,5}$/i;

/**
 * Local companion HTTP API. It binds to 127.0.0.1 only (see main.ts), accepts exactly one authenticated operation
 * endpoint and nothing privileged without a signed request: HMAC over the canonical request, pairing expiry,
 * monotonic request ids (replay), exact Origin, exact Host header (DNS rebinding), SharePoint host binding and a
 * 16 KB body limit. `/health` returns no tenant or user detail.
 */
export function createCompanionServer(options: CompanionServerOptions): Server {
  const verifier = new PairingVerifier(options.challenge, options.now);
  const allowed = new Set(options.allowedOrigins);

  const send = (res: ServerResponse, status: number, body: unknown, origin?: string) => {
    const headers: Record<string, string> = { 'content-type': 'application/json', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' };
    if (origin && allowed.has(origin)) {
      headers['access-control-allow-origin'] = origin;
      headers.vary = 'Origin';
    }
    res.writeHead(status, headers);
    res.end(JSON.stringify(body));
  };
  const reject = (res: ServerResponse, status: number, reason: string, origin?: string) => send(res, status, { ok: false, reason }, origin);

  const readBody = (req: IncomingMessage): Promise<string | null> =>
    new Promise((resolve) => {
      let size = 0;
      const chunks: Buffer[] = [];
      let over = false;
      req.on('data', (c: Buffer) => {
        size += c.length;
        if (size > MAX_REQUEST_BYTES) {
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

  return createServer((req, res) => {
    void (async () => {
      const origin = typeof req.headers.origin === 'string' ? req.headers.origin : undefined;
      if (!LOOPBACK.has(req.socket.remoteAddress ?? '')) return reject(res, 403, 'not-loopback');
      if (!HOST_HEADER.test(req.headers.host ?? '')) return reject(res, 403, 'bad-host-header');
      const url = (req.url ?? '').split('?')[0];

      if (req.method === 'GET' && url === '/health') return send(res, 200, { status: 'ok' });
      if (url !== '/v1/op') return reject(res, 404, 'not-found');
      if (!origin || !allowed.has(origin)) return reject(res, 403, 'wrong-origin');
      if (req.method === 'OPTIONS') {
        res.writeHead(204, { 'access-control-allow-origin': origin, 'access-control-allow-methods': 'POST', 'access-control-allow-headers': 'content-type', 'access-control-max-age': '60', vary: 'Origin' });
        return res.end();
      }
      if (req.method !== 'POST') return reject(res, 405, 'method-not-allowed', origin);
      if (!/^application\/json\b/i.test(req.headers['content-type'] ?? '')) return reject(res, 415, 'unsupported-media-type', origin);

      const text = await readBody(req);
      if (text === null) return reject(res, 413, 'payload-too-large', origin);
      let parsed: { request?: SignedRequest; payload?: string };
      try {
        parsed = JSON.parse(text) as typeof parsed;
      } catch {
        return reject(res, 400, 'bad-json', origin);
      }
      if (!parsed || typeof parsed.payload !== 'string' || !parsed.request || typeof parsed.request !== 'object') return reject(res, 400, 'bad-request', origin);

      let op;
      try {
        op = validateCliOperation(JSON.parse(parsed.payload));
      } catch (e) {
        return reject(res, 400, e instanceof ConnectorError ? 'operation-not-allowed' : 'bad-json', origin);
      }
      if (bridgeOperationOf(op) !== parsed.request.operation) return reject(res, 403, 'operation-not-allowed', origin);
      let host = options.challenge.host;
      if ('siteUrl' in op) {
        const t = parseSharePointTarget(op.siteUrl);
        if (!t.ok) return reject(res, 400, 'bad-site-url', origin);
        host = t.target.tenantHost;
      }
      const verdict = await verifier.verify(parsed.request, parsed.payload, origin, host);
      if (!verdict.ok) return reject(res, statusFor(verdict.reason), verdict.reason, origin);
      const ac = new AbortController();
      res.on('close', () => ac.abort());
      const result = await options.runner.execute(op, { timeoutMs: 15_000, maxOutputBytes: 2_000_000, signal: ac.signal });
      return send(res, 200, { ok: true, result }, origin);
    })().catch(() => {
      if (!res.headersSent) reject(res, 500, 'internal-error');
    });
  });
}

function statusFor(r: RejectReason): number {
  return r === 'replay' ? 409 : r === 'payload-too-large' ? 413 : r === 'wrong-origin' || r === 'wrong-host' || r === 'operation-not-allowed' ? 403 : 401;
}
