import { signRequest, type BridgeOperation } from '../../bridge/protocol';
import { ConnectorError } from '../types';
import { classifyCliFailure, type CliOperation, type CliOperationRunner, type CliRawResult, type CliRunOptions } from './operations';
import { parseSharePointTarget } from '../../sharepoint/url';

/** Which pairing operation a CLI operation belongs to. Preview reads rows; everything else reads schema only. */
export function bridgeOperationOf(op: CliOperation): BridgeOperation {
  return op.type === 'items-preview' ? 'preview' : 'schema';
}

export interface PairingCode {
  pairingId: string;
  nonce: string;
}

/** The code printed by the companion: `<pairingId>.<nonce>`. Held in memory only, never persisted. */
export function parsePairingCode(text: string): PairingCode | null {
  // The Browser Bridge code carries `.<port>.<host>` after the nonce; the CLI path only needs the first two parts.
  const m = /^([A-Za-z0-9_-]{16,64})\.([A-Za-z0-9_-]{32,128})(?:\.\d{2,5}\.[a-z0-9][a-z0-9.-]{3,120})?$/.exec(text.trim());
  return m ? { pairingId: m[1] as string, nonce: m[2] as string } : null;
}

export interface CompanionClientOptions {
  port: number;
  code: PairingCode;
  /** SharePoint host this pairing was created for. */
  host: string;
  /** The Studio origin (window.location.origin). */
  origin: string;
  fetchImpl?: typeof fetch;
  now?: () => number;
}

/** Studio-side runner: sends signed, typed operations to the companion on 127.0.0.1. */
export class CompanionCliRunner implements CliOperationRunner {
  private requestId = 0;
  constructor(private readonly o: CompanionClientOptions) {}

  async execute(op: CliOperation, options: CliRunOptions): Promise<CliRawResult> {
    const doFetch = this.o.fetchImpl ?? fetch;
    const now = (this.o.now ?? Date.now)();
    const payload = JSON.stringify(op);
    let host = this.o.host;
    if ('siteUrl' in op) {
      const t = parseSharePointTarget(op.siteUrl);
      if (!t.ok) throw new ConnectorError('invalid-input', t.message);
      host = t.target.tenantHost;
    }
    this.requestId += 1;
    const request = await signRequest(this.o.code.nonce, { pairingId: this.o.code.pairingId, requestId: this.requestId, expiresAt: now + 20_000, operation: bridgeOperationOf(op), host, origin: this.o.origin }, payload);
    let res: Response;
    try {
      res = await doFetch(`http://127.0.0.1:${this.o.port}/v1/op`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ request, payload }),
        ...(options.signal ? { signal: options.signal } : {}),
        credentials: 'omit',
        cache: 'no-store',
      });
    } catch (e) {
      if (e instanceof DOMException && e.name === 'AbortError') return { exitCode: null, stdout: '', stderr: '', cancelled: true };
      throw new ConnectorError('unknown', 'The local companion is not reachable. Start it and check the port.');
    }
    let body: { ok?: boolean; reason?: string; result?: CliRawResult };
    try {
      body = (await res.json()) as typeof body;
    } catch {
      throw new ConnectorError('malformed-output', 'The companion returned an unreadable answer.');
    }
    if (!res.ok || !body.ok || !body.result) {
      const reason = String(body.reason ?? res.status).slice(0, 40);
      const hint = reason === 'replay' ? ' Studio was reloaded since pairing: restart the companion and pair again.' : reason === 'expired-pairing' ? ' The 2 minute pairing window passed: restart the companion and pair again.' : '';
      throw new ConnectorError('access-denied', `The companion refused the request (${reason}).${hint}`);
    }
    return body.result;
  }
}

export { classifyCliFailure };
