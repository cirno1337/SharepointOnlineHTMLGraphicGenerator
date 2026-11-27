import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { buildBaselineProject } from '../src/core/templates/baseline';

const read = (p: string) => readFileSync(p, 'utf8');
const manifest = JSON.parse(read('browser-bridge-extension/public/manifest.json')) as Record<string, unknown>;
const srcFiles = readdirSync('browser-bridge-extension/src').filter((f) => /\.(ts|d\.ts)$/.test(f));
const BRIDGE_CODE = [...srcFiles.map((f) => join('browser-bridge-extension/src', f)), 'src/core/bridge/allowlist.ts', 'src/core/bridge/minimized.ts', 'src/core/bridge/broker.ts', 'src/core/connectors/bridge/connector.ts', 'src/core/connectors/bridge/relayClient.ts'];

describe('extension manifest (exact)', () => {
  it('requests exactly activeTab and scripting plus loopback; nothing else', () => {
    expect(manifest.manifest_version).toBe(3);
    expect(manifest.permissions).toEqual(['activeTab', 'scripting']);
    expect(manifest.host_permissions).toEqual(['http://127.0.0.1/*']);
    expect(Object.keys(manifest).sort()).toEqual(['action', 'background', 'content_security_policy', 'description', 'host_permissions', 'manifest_version', 'minimum_chrome_version', 'name', 'permissions', 'version']);
    for (const absent of ['optional_permissions', 'optional_host_permissions', 'content_scripts', 'externally_connectable', 'web_accessible_resources', 'commands', 'declarative_net_request', 'devtools_page', 'chrome_url_overrides', 'oauth2', 'key', 'update_url', 'sandbox', 'side_panel', 'omnibox', 'options_page', 'options_ui', 'incognito'])
      expect(manifest).not.toHaveProperty(absent);
  });

  it('never asks for the powers the design forbids', () => {
    const all = JSON.stringify(manifest);
    for (const p of ['cookies', 'history', 'webRequest', 'webRequestBlocking', 'storage', 'tabs"', 'identity', 'management', 'bookmarks', 'downloads', 'nativeMessaging', 'declarativeNetRequest', 'debugger', 'clipboard', 'geolocation', '<all_urls>', 'https://*', 'sharepoint.com', '*://']) expect(all).not.toContain(p);
  });

  it('has a strict extension-page CSP and only one popup plus one service worker', () => {
    expect(manifest.content_security_policy).toEqual({ extension_pages: "script-src 'self'; object-src 'none'; base-uri 'none'; connect-src http://127.0.0.1:*" });
    expect(manifest.background).toEqual({ service_worker: 'background.js', type: 'module' });
    expect(manifest.action).toEqual({ default_title: 'SharePoint HTML Studio Bridge', default_popup: 'popup.html' });
  });

  it('the popup page has no inline script, no inline handler and no remote resource', () => {
    const html = read('browser-bridge-extension/public/popup.html');
    expect(html).not.toMatch(/<script(?![^>]*\bsrc=)/i);
    expect(html).not.toMatch(/\son[a-z]+\s*=/i);
    expect(html).not.toMatch(/https?:\/\//i);
    expect(read('browser-bridge-extension/src/popup.ts')).not.toMatch(/innerHTML|outerHTML|insertAdjacentHTML|document\.write|eval\(|new Function/);
  });

  it('the build output carries the same manifest (when built)', () => {
    if (!existsSync('browser-bridge-extension/dist/manifest.json')) return;
    expect(JSON.parse(read('browser-bridge-extension/dist/manifest.json'))).toEqual(manifest);
    const files = readdirSync('browser-bridge-extension/dist').sort();
    expect(files.filter((f) => !/^shared-.*\.js$/.test(f))).toEqual(['background.js', 'manifest.json', 'popup.css', 'popup.html', 'popup.js']);
  });
});

describe('static rules for bridge code', () => {
  it('no write verbs, digest, contextinfo, Graph, sharing or permission endpoints anywhere in the bridge code', () => {
    for (const f of BRIDGE_CODE) {
      const src = read(f).replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '');
      for (const bad of ['MERGE', 'PATCH', "'PUT'", "'DELETE'", 'X-RequestDigest', 'X-HTTP-Method', 'contextinfo', '$batch', 'graph.microsoft', 'roleassignment', 'RoleAssignments', 'sharinglink', 'ShareLink', 'breakroleinheritance', 'SiteUsers', 'currentuser', 'getuserbyid', 'ensureuser', 'cookie', 'localStorage', 'sessionStorage', 'indexedDB', 'Authorization', 'getAccessToken', 'XMLHttpRequest', 'WebSocket', 'importScripts', 'eval(', 'new Function']) {
        expect({ f, bad, hit: src.includes(bad) }).toEqual({ f, bad, hit: false });
      }
    }
  });

  it('the injected reader can only GET; the only POSTs in the extension go to the loopback companion', () => {
    const injected = read('browser-bridge-extension/src/injected.ts');
    expect(injected.match(/method:\s*'[A-Z]+'/g)).toEqual(["method: 'GET'"]);
    expect(injected).not.toMatch(/\bPOST\b|body:/);
    const session = read('browser-bridge-extension/src/bridgeSession.ts');
    expect(session.match(/fetchImpl\(/g)).toHaveLength(1);
    expect(session).toContain("method: 'POST'");
    expect(session).toContain('`http://127.0.0.1:${(this.code as BridgeCode).port}`');
    expect(session).toContain("credentials: 'omit'");
    expect(session).not.toMatch(/https?:\/\/(?!127\.0\.0\.1)/);
    const bg = read('browser-bridge-extension/src/background.ts');
    expect(bg).not.toMatch(/fetch\(|chrome\.(cookies|history|webRequest|storage|downloads|identity)/);
  });

  it('the extension uses no other chrome API than tabs.get/query, scripting.executeScript and runtime messaging', () => {
    const used = new Set<string>();
    for (const f of srcFiles.filter((x) => !x.endsWith('.d.ts'))) for (const m of read(join('browser-bridge-extension/src', f)).matchAll(/chrome\.([a-zA-Z]+)\.([a-zA-Z]+)/g)) used.add(`${m[1]}.${m[2]}`);
    expect([...used].sort()).toEqual(['runtime.getURL', 'runtime.id', 'runtime.onMessage', 'scripting.executeScript', 'tabs.query']);
    // chrome.tabs is handed over once (as 	abs.get for the one granted tab) and chrome.runtime is used for the popup messages only
    expect(read('browser-bridge-extension/src/bridgeSession.ts').match(/chrome\.tabs\b/g)).toHaveLength(1);
  });

  it('the bridge allow-list is the only request policy: one definition, imported everywhere', () => {
    const defs = ['src', 'companion', 'browser-bridge-extension/src'].flatMap((d) => walk(d)).filter((f) => /ALLOWED_BY_OP\s*[:=]/.test(read(f)) || /_api\/web\/lists/.test(read(f).replace(/\/\/.*$/gm, '')));
    expect(defs.map((f) => f.replace(/\\/g, '/')).sort()).toEqual(['src/core/bridge/allowlist.ts']);
  });
});

function walk(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? (e.name === 'dist' ? [] : walk(join(dir, e.name))) : /\.(ts|tsx|js)$/.test(e.name) ? [join(dir, e.name)] : []));
}

describe('exported HTML boundary for the Browser Bridge', () => {
  it('contains no bridge, extension, loopback, pairing, companion or discovery vocabulary', () => {
    const project = buildBaselineProject();
    for (const mode of ['static', 'interactive'] as const) {
      const html = renderPage({ ...project, page: { ...project.page, exportProfile: mode === 'static' ? 'static' : 'interactive-safe' } } as never);
      for (const bad of ['chrome-extension', 'browser-bridge', 'bridge', '127.0.0.1', 'localhost', 'pairing', 'HMAC', 'companion', '/_api/', 'RootFolder', 'sample data', 'BridgeJob', 'readerMain', 'executeScript']) expect({ mode, bad, hit: html.toLowerCase().includes(bad.toLowerCase()) }).toEqual({ mode, bad, hit: false });
    }
  });
});
