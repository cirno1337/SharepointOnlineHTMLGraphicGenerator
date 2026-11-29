import { toSameOriginPath } from '../../src/core/bridge/allowlist';
import { validateJob, validateResult, type BridgeJob } from '../../src/core/bridge/minimized';
import { MAX_REQUEST_BYTES, MAX_SESSION_MS, PairingVerifier, parseBridgeCode, signRequest, type BridgeCode, type BridgeOperation } from '../../src/core/bridge/protocol';
import { maskHost, parseSharePointTarget } from '../../src/core/sharepoint/url';
import { readerMain } from './injected';

export const TAB_MISMATCH_MESSAGE = 'This tab does not match the SharePoint site requested by Studio.';
export const UNSUPPORTED_TAB_MESSAGE = 'This tab is not a supported SharePoint Online page.';

export type ConnectState = 'idle' | 'connected' | 'ended';
export interface SessionStatus {
  state: ConnectState;
  hostMasked?: string;
  endedReason?: string;
}

export interface BridgeDeps {
  tabs: { get(tabId: number): Promise<{ url?: string }> };
  execute: (tabId: number, args: { jobId: string; op: string; path: string; personFields: string[]; lookupFields: string[] }) => Promise<string | undefined>;
  fetchImpl: typeof fetch;
  now: () => number;
  extensionId: string;
}

export function realDeps(): BridgeDeps {
  return {
    tabs: chrome.tabs,
    // Isolated world: the page's own scripts cannot replace `fetch` or observe the call.
    execute: async (tabId, args) => (await chrome.scripting.executeScript({ target: { tabId }, func: readerMain, args: [args], world: 'ISOLATED' }))[0]?.result,
    fetchImpl: (input, init) => fetch(input, init),
    now: () => Date.now(),
    extensionId: chrome.runtime.id,
  };
}

/** Validates a tab URL against the existing SharePoint URL parser and the host Studio asked for. */
export function checkTab(url: string | undefined, expectedHost: string): { ok: true; host: string } | { ok: false; message: string } {
  if (!url) return { ok: false, message: UNSUPPORTED_TAB_MESSAGE };
  const r = parseSharePointTarget(url, { expectedTenantHost: expectedHost });
  if (r.ok) return { ok: true, host: r.target.tenantHost };
  return { ok: false, message: r.code === 'tenant-mismatch' ? TAB_MISMATCH_MESSAGE : UNSUPPORTED_TAB_MESSAGE };
}

const MAX_POLL_FAILURES = 3;

/**
 * One in-memory session. Nothing is persisted: if the browser suspends or restarts the service worker the session is
 * simply gone and the user connects again. The loop never retries indefinitely: three consecutive failures end it.
 */
export class BridgeSession {
  private status: SessionStatus = { state: 'idle' };
  private code: BridgeCode | null = null;
  private tabId = 0;
  private reqId = 0;
  private startedAt = 0;
  private verifier: PairingVerifier | null = null;

  constructor(private readonly deps: BridgeDeps) {}

  getStatus(): SessionStatus {
    return { ...this.status };
  }

  private base(): string {
    return `http://127.0.0.1:${(this.code as BridgeCode).port}`;
  }

  private async call(route: 'connect' | 'poll' | 'deliver' | 'disconnect', payload: string): Promise<{ status: number; body: unknown }> {
    const code = this.code as BridgeCode;
    if (payload.length > (route === 'deliver' ? 1_200_000 : MAX_REQUEST_BYTES)) throw new Error('too-large');
    this.reqId += 1;
    const request = await signRequest(code.nonce, { pairingId: code.pairingId, requestId: this.reqId, expiresAt: this.deps.now() + 20_000, operation: route as BridgeOperation, host: code.host, origin: this.originForCompanion() }, payload);
    // The extension's own origin is added by the browser; the signed `origin` is the one the companion pinned.
    const res = await this.deps.fetchImpl(`${this.base()}/v1/bridge/${route}`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ request, payload }), credentials: 'omit', cache: 'no-store' });
    let json: { ok?: boolean; payload?: string; request?: unknown } = {};
    try {
      json = (await res.json()) as typeof json;
    } catch {
      /* handled below */
    }
    if (!res.ok || !json.ok || typeof json.payload !== 'string' || !json.request) return { status: res.status, body: json };
    // The companion proves it knows the pairing nonce: a fake companion on the port cannot give this extension work.
    const v = await (this.verifier as PairingVerifier).verify(json.request as Parameters<PairingVerifier['verify']>[0], json.payload, `http://127.0.0.1:${code.port}`, code.host);
    if (!v.ok) return { status: 401, body: { ok: false, reason: `companion-${v.reason}` } };
    return { status: res.status, body: JSON.parse(json.payload) as unknown };
  }

  private originForCompanion(): string {
    // The browser sets the real `Origin` header (chrome-extension://<id>); the companion compares it with this signed value.
    return `chrome-extension://${this.deps.extensionId}`;
  }

  /** Called when the user clicks "Connect current tab". `tabId` must be the tab the popup showed. */
  async connect(codeText: string, tabId: number): Promise<{ ok: true } | { ok: false; message: string }> {
    // audit L9: one session per worker; a second connect would reset the running loop's keys underneath it
    if (this.status.state === 'connected') return { ok: false, message: 'Already connected. Disconnect first to connect another tab.' };
    const code = parseBridgeCode(codeText);
    if (!code) return { ok: false, message: 'The pairing code is not valid.' };
    const tab = await this.deps.tabs.get(tabId).catch(() => null);
    const t = checkTab(tab?.url, code.host);
    if (!t.ok) return { ok: false, message: t.message };
    this.code = code;
    this.tabId = tabId;
    this.reqId = 0;
    this.startedAt = this.deps.now();
    this.verifier = new PairingVerifier({ pairingId: code.pairingId, nonce: code.nonce, expiresAt: this.startedAt + MAX_SESSION_MS, host: code.host, origin: `http://127.0.0.1:${code.port}`, allowedOperations: ['job'] }, this.deps.now);
    let answer: { status: number; body: unknown };
    try {
      // a reconnect code (after Edge suspended the previous worker) starts a new worker epoch on the same session
      answer = await this.call('connect', code.resumeSalt ? JSON.stringify({ resumeSalt: code.resumeSalt }) : '{}');
    } catch {
      this.reset();
      return { ok: false, message: 'The Studio companion is not reachable. Start it and check the pairing code.' };
    }
    const connected = (answer.body as { connected?: boolean } | null)?.connected === true;
    if (!connected) {
      const reason = String((answer.body as { reason?: string } | null)?.reason ?? answer.status);
      this.reset();
      return { ok: false, message: connectRefusal(reason, code.resumeSalt !== undefined) };
    }
    this.status = { state: 'connected', hostMasked: maskHost(code.host) };
    void this.loop();
    return { ok: true };
  }

  async disconnect(): Promise<void> {
    if (this.status.state !== 'connected') return;
    try {
      await this.call('disconnect', '{}');
    } catch {
      /* the companion also ends the session by itself */
    }
    this.end('disconnected');
  }

  private reset(): void {
    this.status = { state: 'idle' };
    this.code = null;
    this.verifier = null;
  }

  private end(reason: string): void {
    this.status = { state: 'ended', endedReason: reason };
    this.code = null;
    this.verifier = null;
  }

  private async loop(): Promise<void> {
    let failures = 0;
    while (this.status.state === 'connected') {
      // the companion enforces the session length it was started with (2 h by default); this is only the hard ceiling
      if (this.deps.now() - this.startedAt > MAX_SESSION_MS) return this.end('max-age');
      let answer: { status: number; body: unknown };
      try {
        answer = await this.call('poll', '{}');
      } catch {
        failures += 1;
        if (failures >= MAX_POLL_FAILURES) return this.end('companion-unavailable');
        continue;
      }
      if (answer.status === 410) return this.end('session-expired');
      if (answer.status !== 200) {
        failures += 1;
        if (failures >= MAX_POLL_FAILURES) return this.end('companion-refused');
        continue;
      }
      failures = 0;
      const job = (answer.body as { job?: unknown } | null)?.job;
      if (job) await this.runJob(job);
    }
  }

  private async runJob(raw: unknown): Promise<void> {
    let job: BridgeJob;
    try {
      job = validateJob(raw);
    } catch {
      return; // not a valid allow-listed job: ignored, nothing is read
    }
    const failure = (code: string, status?: number): string => JSON.stringify({ ok: false, jobId: job.jobId, op: job.op, code, ...(status === undefined ? {} : { status }) });
    let text: string | undefined;
    const tab = await this.deps.tabs.get(this.tabId).catch(() => null);
    const t = checkTab(tab?.url, (this.code as BridgeCode).host);
    if (!t.ok) text = failure('tab-mismatch');
    else {
      try {
        const path = toSameOriginPath(job.sitePath, job.plan);
        text = await this.deps.execute(this.tabId, { jobId: job.jobId, op: job.op, path, personFields: job.personFields, lookupFields: job.lookupFields });
      } catch {
        text = failure('tab-mismatch'); // the activeTab grant ended (navigation, tab closed)
      }
    }
    try {
      validateResult(job, text ?? failure('network'));
    } catch {
      text = failure('malformed-json');
    }
    try {
      await this.call('deliver', text ?? failure('network'));
    } catch {
      /* the companion times the job out; nothing is retried */
    }
  }
}

/** Popup text for a refused connect. A used pairing code after a worker restart points to Studio's reconnect code. */
export function connectRefusal(reason: string, isReconnectCode = true): string {
  if (reason === 'expired-pairing') return 'The pairing code has expired. Restart the companion and pair again.';
  // audit L6: the original pairing code after a resumed epoch fails the MAC; it is still "already used"
  if (reason === 'replay' || (!isReconnectCode && reason === 'bad-mac')) return 'This pairing code was already used. If Edge paused the connection, use the reconnect code Studio shows.';
  if (reason === 'resume-expired') return 'This reconnect code has expired. Create a new one in Studio.';
  if (reason === 'resume-busy') return 'Another reconnect with this code is in progress. Wait a moment and try again.';
  if (reason === 'extension-connected') return 'The extension is already connected; this reconnect code is no longer needed.';
  if (reason === 'resume-unknown' || reason === 'bad-mac') return 'This reconnect code is not valid (already used or replaced). Create a new one in Studio.';
  return 'The companion refused the connection.';
}
