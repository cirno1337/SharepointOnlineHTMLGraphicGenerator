import { ConnectorError } from '../connectors/types';
import { validateJob, validateResult, type BridgeJob, type BridgeResult } from './minimized';
import { SESSION_IDLE_MS, SESSION_MAX_MS } from './protocol';

export const EXTENSION_SEEN_MS = 45_000;
export const DEFAULT_JOB_TIMEOUT_MS = 30_000;

export type SessionEnd = 'idle-timeout' | 'max-age' | 'disconnected';

export interface BrokerOptions {
  now?: () => number;
  idleMs?: number;
  maxMs?: number;
}

interface Pending {
  job: BridgeJob;
  dispatched: boolean;
  settle: (r: BridgeResult) => void;
  fail: (e: ConnectorError) => void;
  timer: ReturnType<typeof setTimeout>;
}

/**
 * In-memory hand-over between Studio (which asks for one allow-listed read at a time) and the extension (which
 * long-polls for it). Nothing here is persisted. It enforces the session lifetime (F11): the session starts with
 * the first authenticated request, ends after SESSION_IDLE_MS without activity or SESSION_MAX_MS in total, and ends
 * immediately on an explicit disconnect. Once ended it never restarts: a new pairing needs a new companion run.
 */
export class BridgeBroker {
  private readonly now: () => number;
  private readonly idleMs: number;
  private readonly maxMs: number;
  private startedAt: number | null = null;
  private lastActivity = 0;
  private ended: SessionEnd | null = null;
  private extConnected = false;
  private extLastSeen = 0;
  private pending: Pending | null = null;
  private waiter: ((j: BridgeJob | null) => void) | null = null;

  constructor(o: BrokerOptions = {}) {
    this.now = o.now ?? Date.now;
    this.idleMs = o.idleMs ?? SESSION_IDLE_MS;
    this.maxMs = o.maxMs ?? SESSION_MAX_MS;
  }

  /** Records authenticated activity. Throws when the session has ended (and ends it when a limit is passed). */
  touch(): void {
    this.assertAlive();
    const t = this.now();
    if (this.startedAt === null) this.startedAt = t;
    this.lastActivity = t;
  }

  assertAlive(): void {
    if (this.ended) throw new ConnectorError('session-expired', 'The bridge session has ended.');
    const t = this.now();
    if (this.startedAt !== null) {
      if (t - this.startedAt > this.maxMs) this.end('max-age');
      else if (t - this.lastActivity > this.idleMs) this.end('idle-timeout');
    }
    if (this.ended) throw new ConnectorError('session-expired', 'The bridge session has ended.');
  }

  get endedReason(): SessionEnd | null {
    return this.ended;
  }

  extensionConnect(): void {
    this.touch();
    this.extConnected = true;
    this.extLastSeen = this.now();
  }

  extensionConnected(): boolean {
    return !this.ended && this.extConnected && this.now() - this.extLastSeen <= EXTENSION_SEEN_MS;
  }

  status(): { ended: SessionEnd | null; extensionConnected: boolean; busy: boolean; idleExpiresAt: number | null; maxExpiresAt: number | null } {
    try {
      this.assertAlive();
    } catch {
      /* ended: reported below */
    }
    return {
      ended: this.ended,
      extensionConnected: this.extensionConnected(),
      busy: this.pending !== null,
      idleExpiresAt: this.startedAt === null || this.ended ? null : this.lastActivity + this.idleMs,
      maxExpiresAt: this.startedAt === null || this.ended ? null : this.startedAt + this.maxMs,
    };
  }

  /** Studio side: queue ONE validated job and wait for its (validated, size-capped) result. */
  submit(input: unknown, timeoutMs = DEFAULT_JOB_TIMEOUT_MS): Promise<BridgeResult> {
    this.touch();
    const job = validateJob(input);
    if (!this.extensionConnected()) throw new ConnectorError('extension-not-connected', 'The browser extension is not connected.');
    if (this.pending) throw new ConnectorError('bridge-busy', 'The bridge is busy.');
    return new Promise<BridgeResult>((resolve, reject) => {
      const timer = setTimeout(() => {
        if (this.pending?.job.jobId === job.jobId) this.pending = null;
        reject(new ConnectorError('timeout', 'The SharePoint tab did not answer in time.'));
      }, timeoutMs);
      this.pending = {
        job,
        dispatched: false,
        timer,
        settle: (r) => {
          clearTimeout(timer);
          this.pending = null;
          resolve(r);
        },
        fail: (e) => {
          clearTimeout(timer);
          this.pending = null;
          reject(e);
        },
      };
      const w = this.waiter;
      if (w) {
        this.waiter = null;
        this.pending.dispatched = true;
        w(job);
      }
    });
  }

  /** Extension side: long poll. Resolves with the next job or null after `waitMs`. */
  poll(waitMs: number): Promise<BridgeJob | null> {
    this.touch();
    this.extLastSeen = this.now();
    if (!this.extConnected) throw new ConnectorError('extension-not-connected', 'Connect the extension first.');
    if (this.pending && !this.pending.dispatched) {
      this.pending.dispatched = true;
      return Promise.resolve(this.pending.job);
    }
    this.releaseWaiter();
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        if (this.waiter === done) this.waiter = null;
        resolve(null);
      }, Math.max(0, waitMs));
      const done = (j: BridgeJob | null) => {
        clearTimeout(timer);
        resolve(j);
      };
      this.waiter = done;
    });
  }

  /** Extension side: the result text for the dispatched job. */
  deliver(text: string): BridgeResult {
    this.touch();
    this.extLastSeen = this.now();
    const p = this.pending;
    if (!p || !p.dispatched) throw new ConnectorError('invalid-input', 'No request is waiting for a result.');
    let result: BridgeResult;
    try {
      result = validateResult(p.job, text);
    } catch (e) {
      const err = e instanceof ConnectorError ? e : new ConnectorError('malformed-output', 'The bridge returned unreadable data.');
      p.fail(err);
      throw err;
    }
    p.settle(result);
    return result;
  }

  disconnect(): void {
    this.end('disconnected');
  }

  private end(reason: SessionEnd): void {
    if (this.ended) return;
    this.ended = reason;
    this.extConnected = false;
    this.releaseWaiter();
    this.pending?.fail(new ConnectorError('session-expired', 'The bridge session has ended.'));
  }

  private releaseWaiter(): void {
    const w = this.waiter;
    this.waiter = null;
    w?.(null);
  }
}
