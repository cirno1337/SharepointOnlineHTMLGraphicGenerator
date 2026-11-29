/**
 * Local companion for SharePoint HTML Studio (design time only).
 *
 *   npm run companion -- --host contoso.sharepoint.com [--origin http://localhost:5173] [--port 0] [--pairing-minutes 2..10] [--session-hours 2..8]
 *
 * It binds to 127.0.0.1 on a random port, prints a pairing code that is valid for 2 minutes (up to 10 with --pairing-minutes; the session lasts 2 hours, up to 8 with --session-hours), runs allow-listed
 * read-only CLI for Microsoft 365 operations on behalf of Studio and stops on Ctrl+C or after 30 idle minutes.
 * It stores no credentials, never signs in for you and never reads the CLI token cache.
 */
import { BridgeBroker } from '../src/core/bridge/broker';
import { createPairing, formatBridgeCode, MAX_PAIRING_TTL_MS, MAX_SESSION_MS, PAIRING_TTL_MS, SESSION_IDLE_MS, SESSION_MAX_MS, STUDIO_OPERATIONS } from '../src/core/bridge/protocol';
import { isSharePointHost } from '../src/core/sharepoint/url';
import { NodeCliRunner } from './cliRunner';
import { createCompanionServer } from './server';

function arg(name: string): string[] {
  const out: string[] = [];
  const a = process.argv.slice(2);
  for (let i = 0; i < a.length; i++) if (a[i] === `--${name}` && a[i + 1]) out.push(a[i + 1] as string);
  return out;
}

const host = arg('host')[0]?.toLowerCase();
if (!host || !isSharePointHost(host)) {
  console.error('Usage: npm run companion -- --host <tenant>.sharepoint.com [--origin http://localhost:5173] [--port 0] [--pairing-minutes 2..10] [--session-hours 2..8]');
  process.exit(2);
}
const origins = arg('origin').length ? arg('origin') : ['http://localhost:5173', 'http://127.0.0.1:5173'];
for (const o of origins) {
  if (!/^http:\/\/(localhost|127\.0\.0\.1):\d{2,5}$/.test(o)) {
    console.error(`Refusing origin "${o}": only http://localhost:<port> or http://127.0.0.1:<port> are accepted.`);
    process.exit(2);
  }
}
const port = Number(arg('port')[0] ?? 0);

// Defaults stay 2 minutes and 2 hours. Longer windows are an explicit opt-in with hard ceilings (10 minutes, 8 hours).
function limit(name: string, unitMs: number, def: number, max: number): number {
  const raw = arg(name)[0];
  if (raw === undefined) return def;
  const n = Number(raw);
  if (!Number.isFinite(n) || n <= 0 || n * unitMs > max) {
    console.error(`--${name} must be a number greater than 0 and at most ${max / unitMs}.`);
    process.exit(2);
  }
  return n * unitMs;
}
const pairingMs = limit('pairing-minutes', 60_000, PAIRING_TTL_MS, MAX_PAIRING_TTL_MS);
const sessionMs = limit('session-hours', 3_600_000, SESSION_MAX_MS, MAX_SESSION_MS);

const challenge = createPairing({ host, origin: origins[0] as string, allowedOperations: STUDIO_OPERATIONS, ttlMs: pairingMs });
// one pairing is bound to exactly one origin (the first --origin)
const broker = new BridgeBroker({ maxMs: sessionMs });
const server = createCompanionServer({ challenge, runner: new NodeCliRunner(), allowedOrigins: [origins[0] as string], broker, resumeTtlMs: pairingMs });

// F11: the process ends with the session (idle 30 min, 2 h maximum, explicit Disconnect) and never restarts one;
// an unpaired companion also exits after 30 minutes.
const startedAt = Date.now();
setInterval(() => {
  const s = broker.status();
  if (s.ended || (s.idleExpiresAt === null && Date.now() - startedAt > Math.max(SESSION_IDLE_MS, pairingMs))) {
    console.log(`Session ended (${s.ended ?? 'never paired'}). Companion stopped.`);
    process.exit(0);
  }
}, 5_000).unref?.();

server.listen(port, '127.0.0.1', () => {
  const addr = server.address();
  const p = typeof addr === 'object' && addr ? addr.port : port;
  console.log(`Companion listening on http://127.0.0.1:${p} (loopback only)`);
  console.log(`Pairing code (valid ${Math.round(pairingMs / 60_000)} minutes, enter it in Studio and, for Edge session, in the extension): ${formatBridgeCode({ pairingId: challenge.pairingId, nonce: challenge.nonce, port: p, host })}`);
  console.log(`Bound to SharePoint host ${host} and origin ${origins[0]}. Session: idle 30 min, ${Math.round(sessionMs / 3_600_000)} h maximum. Press Ctrl+C to stop.`);
});
