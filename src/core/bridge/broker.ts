import { ConnectorError } from '../connectors/types';
import { validateJob, validateResult, type BridgeJob, type BridgeResult } from './minimized';
import { SESSION_IDLE_MS, SESSION_MAX_MS } from './protocol';

/**
 * Liveness (M4.1, finding B1). An MV3 service worker that is suspended stops polling, and nothing can wake it except a
 * user gesture on the extension. "Connected" therefore means the extension demonstrated liveness recently: a poll is
 * held open right now, a job is being worked on, or the last contact is at most LIVENESS_GRACE_MS old (the gap between
 * two polls is normally milliseconds). Otherwise the extension is PAUSED and a job is refused at once.
 */
export const LIVENESS_GRACE_MS = 3_000;
/** A queued job that no poll picks up within this window means the worker is gone: fail fast instead of timing out. */
export const PICKUP_GRACE_MS = 3_000;
/** @deprecated kept for callers of the M4 name; the liveness window is LIVENESS_GRACE_MS. */
export const EXTENSION_SEEN_MS = LIVENESS_GRACE_MS;
export type ExtensionState = 'waiting' | 'connected' | 'paused';
export const DEFAULT_JOB_TIMEOUT_MS = 30_000;

export type SessionEnd = 'idle-timeout' | 'max-age' | 'disconnected';

export interface BrokerOptions {
  now?: () => number;
  idleMs?: number;
  /** Override of PICKUP_GRACE_MS (tests). */
  pickupGraceMs?: number;
  maxMs?: number;
}

interface Pending {
  job: BridgeJob;
  dispatched: boolean;
  settle: (r: BridgeResult) => void;
  fail: (e: ConnectorError) => void;
  timer: ReturnType<typeof setTimeout>;
  dispatchTimer: ReturnType<typeof setTimeout> | null;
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
  private readonly pickupGraceMs: number;
  private startedAt: number | null = null;
  private lastActivity = 0;
  private ended: SessionEnd | null = null;
  private extConnected = false;
  private extLastSeen = 0;
  private paused = false;
  private epoch = 0;
  private pending: Pending | null = null;
  private waiter: ((j: BridgeJob | null) => void) | null = null;

  constructor(o: BrokerOptions = {}) {
    this.now = o.now ?? Date.now;
    this.idleMs = o.idleMs ?? SESSION_IDLE_MS;
    this.maxMs = o.maxMs ?? SESSION_MAX_MS;
    this.pickupGraceMs = o.pickupGraceMs ?? PICKUP_GRACE_MS;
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

  /** A correctly signed connect (first pairing or a resumed worker epoch). A held poll of an older worker is released. */
  extensionConnect(): void {
    this.touch();
    this.releaseWaiter();
    // audit M2: a job already handed to the previous worker can never be answered by the new one
    if (this.pending?.dispatched) this.pending.fail(pausedError());
    this.extConnected = true;
    this.paused = false;
    this.epoch += 1;
    this.extLastSeen = this.now();
  }

  /** The transport of a held poll closed before the answer (the worker was terminated): the extension is paused now. */
  extensionLost(): void {
    if (this.ended || !this.extConnected) return;
    this.paused = true;
    const p = this.pending;
    if (p && !p.dispatched) p.fail(pausedError());
  }

  /** The poll that carried this job closed before its answer was written: the worker died holding the job. */
  dispatchLost(jobId: string): void {
    const p = this.pending;
    if (this.ended || !p || p.job.jobId !== jobId || !p.dispatched) return;
    this.paused = true;
    p.fail(pausedError());
  }

  get workerEpoch(): number {
    return this.epoch;
  }

  extensionState(): ExtensionState {
    if (!this.extConnected) return 'waiting';
    if (this.paused) return 'paused';
    const live = this.waiter !== null || this.pending?.dispatched === true || this.now() - this.extLastSeen <= LIVENESS_GRACE_MS;
    return live ? 'connected' : 'paused';
  }

  extensionConnected(): boolean {
    return !this.ended && this.extensionState() === 'connected';
  }

  status(): { ended: SessionEnd | null; extensionConnected: boolean; extension: ExtensionState; lastExtensionContactAt: number | null; busy: boolean; idleExpiresAt: number | null; maxExpiresAt: number | null; idleMs: number; maxMs: number } {
    try {
      this.assertAlive();
    } catch {
      /* ended: reported below */
    }
    return {
      ended: this.ended,
      extensionConnected: this.extensionConnected(),
      extension: this.ended ? 'waiting' : this.extensionState(),
      lastExtensionContactAt: this.extConnected ? this.extLastSeen : null,
      busy: this.pending !== null,
      idleExpiresAt: this.startedAt === null || this.ended ? null : this.lastActivity + this.idleMs,
      maxExpiresAt: this.startedAt === null || this.ended ? null : this.startedAt + this.maxMs,
      idleMs: this.idleMs,
      maxMs: this.maxMs,
    };
  }

  /** Studio side: queue ONE validated job and wait for its (validated, size-capped) result. */
  submit(input: unknown, timeoutMs = DEFAULT_JOB_TIMEOUT_MS): Promise<BridgeResult> {
    this.touch();
    const job = validateJob(input);
    if (!this.extConnected) throw new ConnectorError('extension-not-connected', 'The browser extension is not connected.');
    if (this.extensionState() !== 'connected') {
      this.paused = true;
      throw pausedError();
    }
    if (this.pending) throw new ConnectorError('bridge-busy', 'The bridge is busy.');
    return new Promise<BridgeResult>((resolve, reject) => {
      const timer = setTimeout(() => {
        if (this.pending?.job.jobId === job.jobId) this.pending = null;
        reject(new ConnectorError('timeout', 'The SharePoint tab did not answer in time.'));
      }, timeoutMs);
      const pending: Pending = {
        job,
        dispatched: false,
        timer,
        dispatchTimer: null,
        settle: (r) => {
          clearTimeout(timer);
          if (pending.dispatchTimer) clearTimeout(pending.dispatchTimer);
          this.pending = null;
          resolve(r);
        },
        fail: (e) => {
          clearTimeout(timer);
          if (pending.dispatchTimer) clearTimeout(pending.dispatchTimer);
          this.pending = null;
          reject(e);
        },
      };
      this.pending = pending;
      const w = this.waiter;
      if (w) {
        this.waiter = null;
        pending.dispatched = true;
        w(job);
      } else if (timeoutMs > this.pickupGraceMs) {
        // No poll is held: a live worker re-polls within milliseconds; a suspended one never does.
        pending.dispatchTimer = setTimeout(() => {
          if (this.pending === pending && !pending.dispatched) {
            this.paused = true;
            pending.fail(pausedError());
          }
        }, this.pickupGraceMs);
      }
    });
  }

  /** Extension side: long poll. Resolves with the next job or null after `waitMs`. */
  poll(waitMs: number, signal?: AbortSignal): Promise<BridgeJob | null> {
    this.touch();
    this.extLastSeen = this.now();
    if (!this.extConnected) throw new ConnectorError('extension-not-connected', 'Connect the extension first.');
    // a signed poll of the current worker epoch is a demonstration of liveness
    this.paused = false;
    const p = this.pending;
    if (p && !p.dispatched) {
      p.dispatched = true;
      if (p.dispatchTimer) clearTimeout(p.dispatchTimer);
      return Promise.resolve(p.job);
    }
    this.releaseWaiter();
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        if (this.waiter === done) this.waiter = null;
        this.extLastSeen = this.now();
        resolve(null);
      }, Math.max(0, waitMs));
      const done = (j: BridgeJob | null) => {
        clearTimeout(timer);
        this.extLastSeen = this.now();
        resolve(j);
      };
      this.waiter = done;
      // the worker's held request closed before an answer: it was terminated (or the browser went away)
      signal?.addEventListener('abort', () => {
        if (this.waiter !== done) return;
        this.waiter = null;
        clearTimeout(timer);
        resolve(null);
        this.extensionLost();
      }, { once: true });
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

function pausedError(): ConnectorError {
  return new ConnectorError('extension-paused', 'Edge paused the SharePoint connection.');
}
