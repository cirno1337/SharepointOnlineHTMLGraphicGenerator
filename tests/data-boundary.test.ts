import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

const read = (p: string) => readFileSync(p, 'utf8');
function walk(dir: string, out: string[] = []): string[] {
  for (const n of readdirSync(dir)) {
    const p = join(dir, n);
    if (statSync(p).isDirectory()) walk(p, out);
    else if (/\.(ts|tsx|js)$/.test(n)) out.push(p);
  }
  return out;
}

describe('design-time / export boundary', () => {
  it('no exporter or runtime source imports connectors, bridge, companion or data discovery code', () => {
    const files = [...walk('src/core/export'), ...walk('src/core/livedata'), 'src/core/validate.ts'];
    for (const f of files) {
      const src = read(f);
      for (const bad of ["'../connectors", "'../bridge", "'../data/", "'../sharepoint/", '../../connectors', '../../bridge', 'companion', 'child_process']) {
        expect(src, `${f} must not reference ${bad}`).not.toContain(bad);
      }
    }
  });
  it('the exported runtime has no connector, bridge, CLI or localhost vocabulary', () => {
    const rt = read('src/core/livedata/runtime.src.js').toLowerCase();
    for (const w of ['m365', 'companion', 'pairing', '127.0.0.1', 'localhost', 'native messaging', 'chrome.', 'spawn']) expect(rt).not.toContain(w);
  });
});

describe('connector code never touches credentials', () => {
  const connectorFiles = [...walk('src/core/connectors'), ...walk('src/core/bridge'), ...walk('companion'), 'src/core/data/diagnostics.ts'];
  it('uses no cookie, storage, token-cache or header-reading API', () => {
    for (const f of connectorFiles) {
      const src = read(f);
      for (const bad of ['document.cookie', 'localStorage', 'sessionStorage', 'indexedDB', 'chrome.cookies', 'webRequest', '.cli-m365', 'MSAL', 'getAllCookies', 'Authorization', 'X-RequestDigest', 'contextinfo']) {
        // the diagnostics scrubber and tests may name "Authorization"; connectors may not use it
        if (f.endsWith('operations.ts') && bad === 'Authorization') continue;
        expect(src, `${f} must not reference ${bad}`).not.toContain(bad);
      }
    }
  });
  it('only the Studio-side companion client uses fetch, and only against 127.0.0.1 without credentials', () => {
    const users = connectorFiles.filter((f) => /\bfetch\s*\(|doFetch\(/.test(read(f)));
    expect(users.map((f) => f.replace(/\\/g, '/'))).toEqual(['src/core/connectors/cli/companionClient.ts']);
    const src = read('src/core/connectors/cli/companionClient.ts');
    expect(src).toContain('http://127.0.0.1:');
    expect(src).toContain("credentials: 'omit'");
    expect(src).not.toMatch(/https?:\/\/(?!127\.0\.0\.1)/);
  });
  it('the bridge connector issues no write verbs or digest requests', () => {
    const src = read('src/core/connectors/bridge/connector.ts');
    for (const bad of ['method:', "'POST'", "'PUT'", "'PATCH'", "'DELETE'", "'MERGE'", 'X-RequestDigest', 'FormDigest']) expect(src).not.toContain(bad);
  });
  it('the companion binds to loopback only and never to all interfaces', () => {
    const main = read('companion/main.ts');
    expect(main).toContain("'127.0.0.1'");
    expect(main).not.toContain('0.0.0.0');
    expect(main).not.toContain('::');
    expect(read('companion/server.ts')).not.toContain('0.0.0.0');
  });
  it('the companion starts processes only through the typed allow-list (no shell strings, no exec)', () => {
    const src = read('companion/cliRunner.ts');
    expect(src).not.toMatch(/\bexec(Sync|File)?\s*\(/);
    expect(src).not.toContain('powershell');
    expect(src).not.toContain('cmd.exe');
    expect(src).toContain('buildCliArgs');
  });
  it('the CLI allow-list names no login, logout, request, write or admin command', () => {
    const src = read('src/core/connectors/cli/operations.ts');
    const argBlock = src.slice(src.indexOf('export function buildCliArgs'), src.indexOf('/** Characters allowed'));
    for (const bad of ["'login'", "'logout'", "'request'", "'add'", "'set'", "'remove'", "'create'", "'delete'", "'update'", "'grant'", "'share'", "'--password'", "'--secret'"]) expect(argBlock).not.toContain(bad);
  });
});

describe('Browser Bridge permission draft (M4 audit input)', () => {
  const m = JSON.parse(read('docs/connectors/browser-bridge-manifest.draft.json')) as {
    permissions?: string[];
    host_permissions?: string[];
    optional_host_permissions?: string[];
    optional_permissions?: string[];
    externally_connectable?: unknown;
    content_scripts?: unknown;
    manifest_version: number;
  };
  it('requests only activeTab and scripting, with no cookies, webRequest, history, downloads, storage, tabs or nativeMessaging', () => {
    expect(m.manifest_version).toBe(3);
    expect([...(m.permissions ?? [])].sort()).toEqual(['activeTab', 'scripting']);
    expect(m.optional_permissions ?? []).toEqual([]);
    for (const banned of ['cookies', 'webRequest', 'webRequestBlocking', 'declarativeNetRequest', 'history', 'downloads', 'storage', 'tabs', 'nativeMessaging', 'browsingData', 'identity', 'management', 'debugger', 'proxy', 'clipboardRead']) {
      expect(JSON.stringify(m.permissions)).not.toContain(banned);
    }
  });
  it('limits hosts to loopback and SharePoint Online, never <all_urls> or wildcards beyond the tenant suffix', () => {
    expect(m.host_permissions).toEqual(['http://127.0.0.1/*']);
    expect(m.optional_host_permissions).toEqual(['https://*.sharepoint.com/*']);
    const all = JSON.stringify([m.host_permissions, m.optional_host_permissions]);
    expect(all).not.toContain('<all_urls>');
    expect(all).not.toContain('*://*/*');
    expect(m.externally_connectable).toBeUndefined();
    expect(m.content_scripts).toBeUndefined(); // no persistent injection: scripting is used only on an explicit click
  });
});

describe('SharePoint List LiveData stays disabled', () => {
  it('has a disabled provider that cannot compile, and nothing in the exporter mentions list live bindings', async () => {
    const { SHAREPOINT_LIST_LIVE_PROVIDER: p } = await import('../src/core/data/listLiveProvider');
    expect(p).toMatchObject({ capability: 'unsupported', enabled: false });
    expect(() => p.compile()).toThrow(/not implemented/);
    for (const f of walk('src/core/export')) expect(read(f)).not.toMatch(/sharepoint-list-livedata|listLive/i);
  });
});
