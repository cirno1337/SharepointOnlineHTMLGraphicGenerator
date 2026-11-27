/**
 * Local companion for SharePoint HTML Studio (design time only).
 *
 *   npm run companion -- --host contoso.sharepoint.com [--origin http://localhost:5173] [--port 0]
 *
 * It binds to 127.0.0.1 on a random port, prints a pairing code that is valid for 2 minutes, runs allow-listed
 * read-only CLI for Microsoft 365 operations on behalf of Studio and stops on Ctrl+C or after 30 idle minutes.
 * It stores no credentials, never signs in for you and never reads the CLI token cache.
 */
import { createPairing } from '../src/core/bridge/protocol';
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
  console.error('Usage: npm run companion -- --host <tenant>.sharepoint.com [--origin http://localhost:5173] [--port 0]');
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

const challenge = createPairing({ host, origin: origins[0] as string, allowedOperations: ['schema', 'preview'] });
// one pairing is bound to exactly one origin (the first --origin)
const server = createCompanionServer({ challenge, runner: new NodeCliRunner(), allowedOrigins: [origins[0] as string] });

let idle = setTimeout(() => process.exit(0), 30 * 60_000);
server.on('request', () => {
  clearTimeout(idle);
  idle = setTimeout(() => process.exit(0), 30 * 60_000);
});

server.listen(port, '127.0.0.1', () => {
  const addr = server.address();
  const p = typeof addr === 'object' && addr ? addr.port : port;
  console.log(`Companion listening on http://127.0.0.1:${p} (loopback only)`);
  console.log(`Pairing code (valid 2 minutes, enter it in Studio): ${challenge.pairingId}.${challenge.nonce}`);
  console.log(`Bound to SharePoint host ${host} and origin ${origins[0]}. Press Ctrl+C to stop.`);
});
