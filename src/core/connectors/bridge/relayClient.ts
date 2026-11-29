import { readOpOf } from '../../bridge/allowlist';
import { BridgeResultSchema } from '../../bridge/minimized';
import { deriveResumeKey, formatBridgeCode, signRequest, type BridgeCode, type BridgeOperation } from '../../bridge/protocol';
import { ConnectorError, ERROR_MESSAGES, type ConnectorErrorCode } from '../types';
import type { BridgeGetContext, BridgeTransport } from './connector';

export interface RelayOptions {
  code: BridgeCode;
  /** The Studio origin (window.location.origin). */
  origin: string;
  fetchImpl?: typeof fetch;
  now?: () => number;
}

/** What the companion says about the extension: never connected yet, demonstrably live, or paused (worker gone). */
export type RelayExtensionState = 'waiting' | 'connected' | 'paused';

export interface RelaySessionStatus {
  host: string;
  extensionConnected: boolean;
  extension: RelayExtensionState;
  lastExtensionContactAt: number | null;
  busy: boolean;
  ended: string | null;
  idleExpiresAt: number | null;
  maxExpiresAt: number | null;
  /** The companion's negotiated idle timeout and maximum session length (B2: never hard-coded in Studio). */
  idleMs: number | null;
  maxMs: number | null;
  pairingExpiresAt: number;
  /** When the current reconnect code stops working, if one is outstanding. */
  resumeExpiresAt: number | null;
}

export interface ReconnectCode {
  /** `r.<salt>.<pairingId>.<epochKey>.<port>.<host>`: the extension popup accepts it like a pairing code. */
  code: string;
  expiresAt: number;
}

const COMPANION_CODES: Record<string, ConnectorErrorCode> = {
  'session-expired': 'session-expired',
  'extension-not-connected': 'extension-not-connected',
  'extension-paused': 'extension-paused',
  'bridge-busy': 'bridge-busy',
  timeout: 'timeout',
  replay: 'replay',
  'expired-pairing': 'pairing-expired',
  'response-too-large': 'response-too-large',
  'malformed-output': 'malformed-output',
  'invalid-input': 'invalid-input',
};

/**
 * Studio-side transport for the Browser Bridge: signed, typed requests to the local companion on 127.0.0.1, which
 * hands them to the extension. It sends no URL of its own: the plan path is the one `BridgeConnector` already
 * checked against the allow-list, and the companion and the extension check it again.
 */
export class RelayTransport implements BridgeTransport {
  private requestId = 0;
  /** Requests are signed and sent one at a time so request ids always arrive in order (replay protection). */
  private queue: Promise<unknown> = Promise.resolve();
  private readonly base: string;

  constructor(private readonly o: RelayOptions) {
    this.base = `http://127.0.0.1:${o.code.port}`;
  }

  private doFetch(path: string, init: RequestInit): Promise<Response> {
    return (this.o.fetchImpl ?? fetch)(`${this.base}${path}`, { ...init, credentials: 'omit', cache: 'no-store' }).catch((e: unknown) => {
      if (e instanceof DOMException && e.name === 'AbortError') throw new ConnectorError('cancelled', ERROR_MESSAGES.cancelled);
      throw new ConnectorError('companion-unavailable', ERROR_MESSAGES['companion-unavailable']);
    });
  }

  private async sign(operation: BridgeOperation, payload: string) {
    this.requestId += 1;
    return signRequest(this.o.code.nonce, { pairingId: this.o.code.pairingId, requestId: this.requestId, expiresAt: (this.o.now ?? Date.now)() + 20_000, operation, host: this.o.code.host, origin: this.o.origin }, payload);
  }

  async sessionStatus(): Promise<RelaySessionStatus> {
    const payload = '{}';
    const request = await this.sign('schema', payload);
    const res = await this.doFetch('/v1/bridge/status', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request, payload }) });
    let body: Partial<RelaySessionStatus> & { ok?: boolean };
    try {
      body = (await res.json()) as typeof body;
    } catch {
      throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    }
    if (!res.ok || !body.ok) {
      const reason = String((body as { reason?: string }).reason ?? res.status).slice(0, 40);
      const code = COMPANION_CODES[reason];
      if (code) throw new ConnectorError(code, ERROR_MESSAGES[code]);
      throw new ConnectorError('access-denied', `The companion refused the status request (${reason}).`);
    }
    const ext = body.extension === 'connected' || body.extension === 'paused' || body.extension === 'waiting' ? body.extension : body.extensionConnected === true ? 'connected' : 'waiting';
    const num = (v: unknown): number | null => (typeof v === 'number' && Number.isFinite(v) ? v : null);
    return {
      host: String(body.host ?? ''),
      extensionConnected: body.extensionConnected === true,
      extension: ext,
      lastExtensionContactAt: num(body.lastExtensionContactAt),
      busy: body.busy === true,
      ended: typeof body.ended === 'string' ? body.ended : null,
      idleExpiresAt: num(body.idleExpiresAt),
      maxExpiresAt: num(body.maxExpiresAt),
      idleMs: num(body.idleMs),
      maxMs: num(body.maxMs),
      pairingExpiresAt: Number(body.pairingExpiresAt ?? 0),
      resumeExpiresAt: num(body.resumeExpiresAt),
    };
  }

  /**
   * After Edge suspended the extension's worker: ask the companion for a one-time resume challenge and build the
   * reconnect code the user pastes into the extension popup. The code carries a key derived from the pairing nonce
   * and that challenge, never the nonce itself; it works once, only for the pinned extension, until it expires.
   */
  async reconnectCode(): Promise<ReconnectCode> {
    const payload = '{}';
    const request = await this.sign('reconnect', payload);
    const res = await this.doFetch('/v1/bridge/reconnect', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request, payload }) });
    let body: { ok?: boolean; reason?: string; resumeSalt?: unknown; resumeExpiresAt?: unknown };
    try {
      body = (await res.json()) as typeof body;
    } catch {
      throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    }
    if (!res.ok || !body.ok || typeof body.resumeSalt !== 'string' || !/^[A-Za-z0-9_-]{16,64}$/.test(body.resumeSalt) || typeof body.resumeExpiresAt !== 'number') {
      const reason = String(body.reason ?? res.status).slice(0, 40);
      if (reason === 'extension-connected') throw new ConnectorError('invalid-input', 'The extension is connected; no reconnect is needed.');
      const code = COMPANION_CODES[reason];
      if (code) throw new ConnectorError(code, ERROR_MESSAGES[code]);
      throw new ConnectorError('access-denied', `The companion refused the reconnect request (${reason}).`);
    }
    const c = this.o.code;
    const key = await deriveResumeKey(c.nonce, c.pairingId, body.resumeSalt);
    return { code: formatBridgeCode({ pairingId: c.pairingId, nonce: key, port: c.port, host: c.host, resumeSalt: body.resumeSalt }), expiresAt: body.resumeExpiresAt };
  }

  async status(): Promise<{ connected: boolean; tabHost?: string; identityMasked?: string; installed: boolean }> {
    const s = await this.sessionStatus();
    if (s.ended) throw new ConnectorError('session-expired', ERROR_MESSAGES['session-expired']);
    return { installed: true, connected: s.extensionConnected, tabHost: s.host };
  }

  get(relativeUrl: string, signal?: AbortSignal, context?: BridgeGetContext): Promise<{ status: number; json: unknown }> {
    const run = this.queue.then(() => this.getNow(relativeUrl, signal, context));
    this.queue = run.catch(() => undefined);
    return run;
  }

  private async getNow(relativeUrl: string, signal: AbortSignal | undefined, context: BridgeGetContext | undefined): Promise<{ status: number; json: unknown }> {
    const op = readOpOf(relativeUrl);
    if (!op || !context) throw new ConnectorError('invalid-input', 'The request is not an allowed read-only SharePoint GET.');
    const payload = JSON.stringify({ op, sitePath: context.siteServerRelativeUrl, plan: relativeUrl, personFields: context.personFields, lookupFields: context.lookupFields });
    const request = await this.sign(op === 'LIST_ITEMS_PREVIEW' ? 'preview' : 'schema', payload);
    const res = await this.doFetch('/v1/bridge/job', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request, payload }), ...(signal ? { signal } : {}) });
    let body: { ok?: boolean; reason?: string; result?: unknown };
    try {
      body = (await res.json()) as typeof body;
    } catch {
      throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    }
    if (!res.ok || !body.ok) {
      const reason = String(body.reason ?? res.status).slice(0, 40);
      const code = COMPANION_CODES[reason];
      if (code) throw new ConnectorError(code, ERROR_MESSAGES[code]);
      throw new ConnectorError('access-denied', `The companion refused the request (${reason}).`);
    }
    const parsed = BridgeResultSchema.safeParse(body.result);
    if (!parsed.success) throw new ConnectorError('malformed-output', ERROR_MESSAGES['malformed-output']);
    const r = parsed.data;
    if (r.ok) return { status: r.status, json: r.data };
    if (r.code === 'http-error') {
      if (r.status === 401) throw new ConnectorError('sharepoint-session-expired', ERROR_MESSAGES['sharepoint-session-expired']);
      return { status: r.status ?? 500, json: null };
    }
    const map: Record<string, ConnectorErrorCode> = { 'response-too-large': 'response-too-large', 'malformed-json': 'malformed-output', network: 'sharepoint-session-expired', 'session-expired': 'sharepoint-session-expired', 'tab-mismatch': 'tab-mismatch', timeout: 'timeout' };
    const code = map[r.code] ?? 'unknown';
    throw new ConnectorError(code, ERROR_MESSAGES[code]);
  }

  /** Ends the session on the companion (best effort; the companion also ends it by itself after 30 idle minutes). */
  async disconnect(): Promise<void> {
    try {
      const payload = '{}';
      const request = await this.sign('disconnect', payload);
      await this.doFetch('/v1/bridge/disconnect', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request, payload }) });
    } catch {
      /* already gone */
    }
  }
}
