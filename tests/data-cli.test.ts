import { EventEmitter } from 'node:events';
import { PassThrough } from 'node:stream';
import { describe, expect, it } from 'vitest';
import { NodeCliRunner } from '../companion/cliRunner';
import { M365CliConnector } from '../src/core/connectors/cli/connector';
import {
  CliOperationSchema,
  SHELL_SAFE_ARG,
  buildCliArgs,
  classifyCliFailure,
  parseCliStatus,
  parseFields,
  sanitizeStderr,
  validateCliOperation,
  type CliOperation,
  type CliOperationRunner,
  type CliRawResult,
} from '../src/core/connectors/cli/operations';
import { ConnectorError } from '../src/core/connectors/types';
import { maskIdentity } from '../src/core/sharepoint/mask';
import { FIXTURE_LIST_ID, FIXTURE_SITE_URL, fixtureItems, fixtureNativeSchema } from './dataFixtures';

const ok = (stdout: string): CliRawResult => ({ exitCode: 0, stdout, stderr: '' });
const STATUS = JSON.stringify({ connectionName: 'x', connectedAs: 'alice@example.com', authType: 'DeviceCode', appId: 'a', appTenant: 'common', cloudType: 'Public' });

function fakeRunner(overrides: Partial<Record<CliOperation['type'], CliRawResult | ((op: CliOperation) => CliRawResult)>> = {}): CliOperationRunner & { calls: CliOperation[] } {
  const calls: CliOperation[] = [];
  const nat = fixtureNativeSchema();
  const defaults: Record<CliOperation['type'], CliRawResult> = {
    version: ok('"v12.1.0"'),
    status: ok(STATUS),
    'web-get': ok('{}'),
    lists: ok(JSON.stringify([{ Id: FIXTURE_LIST_ID.toUpperCase(), Title: 'Issues', ItemCount: 128, Hidden: false, BaseTemplate: 100, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } }, { Id: 'bad' }])),
    'list-get': ok(JSON.stringify({ Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, Hidden: false, BaseTemplate: 100, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } })),
    fields: ok(JSON.stringify(nat.fields)),
    'items-preview': ok(JSON.stringify(fixtureItems(60))),
  };
  return {
    calls,
    execute(op) {
      calls.push(op);
      const o = overrides[op.type];
      return Promise.resolve(typeof o === 'function' ? o(op) : (o ?? defaults[op.type]));
    },
  };
}

describe('CLI operation allow-list and argument building', () => {
  it('builds only documented commands as argument arrays', () => {
    expect(buildCliArgs({ type: 'version' })).toEqual(['version', '--output', 'json']);
    expect(buildCliArgs({ type: 'status' })).toEqual(['status', '--output', 'json']);
    expect(buildCliArgs({ type: 'web-get', siteUrl: FIXTURE_SITE_URL })).toEqual(['spo', 'web', 'get', '--url', FIXTURE_SITE_URL, '--output', 'json']);
    expect(buildCliArgs({ type: 'lists', siteUrl: FIXTURE_SITE_URL })).toEqual(['spo', 'list', 'list', '--webUrl', FIXTURE_SITE_URL, '--properties', 'Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl', '--output', 'json']);
    expect(buildCliArgs({ type: 'list-get', siteUrl: FIXTURE_SITE_URL, listId: `{${FIXTURE_LIST_ID.toUpperCase()}}` })).toEqual(['spo', 'list', 'get', '--webUrl', FIXTURE_SITE_URL, '--id', FIXTURE_LIST_ID, '--properties', 'Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl', '--output', 'json']);
    expect(buildCliArgs({ type: 'fields', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID })).toEqual(['spo', 'field', 'list', '--webUrl', FIXTURE_SITE_URL, '--listId', FIXTURE_LIST_ID, '--output', 'json']);
    expect(buildCliArgs({ type: 'items-preview', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID, top: 26, fields: ['Title', 'Status', 'Title'] })).toEqual(['spo', 'listitem', 'list', '--webUrl', FIXTURE_SITE_URL, '--listId', FIXTURE_LIST_ID, '--fields', 'Title,Status', '--pageSize', '26', '--pageNumber', '0', '--output', 'json']);
  });
  it('never emits a write, login, logout or request command', () => {
    const verbs = ['add', 'set', 'remove', 'delete', 'create', 'update', 'login', 'logout', 'request', 'grant', 'share'];
    const all: CliOperation[] = [{ type: 'version' }, { type: 'status' }, { type: 'web-get', siteUrl: FIXTURE_SITE_URL }, { type: 'lists', siteUrl: FIXTURE_SITE_URL }, { type: 'list-get', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID }, { type: 'fields', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID }, { type: 'items-preview', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID, top: 5, fields: ['Title'] }];
    for (const op of all) for (const a of buildCliArgs(op).slice(0, 3)) expect(verbs, a).not.toContain(a);
  });
  it('rejects every operation outside the vocabulary', () => {
    for (const bad of [{ type: 'login' }, { type: 'exec', cmd: 'calc' }, { type: 'request', url: 'https://graph.microsoft.com/v1.0/me' }, { type: 'version', extra: 1 } as never, null, 'status', 7, {}]) {
      if ((bad as { type?: string } | null)?.type === 'version') continue; // extra keys are stripped, the vocabulary is unchanged
      expect(() => validateCliOperation(bad), JSON.stringify(bad)).toThrow(ConnectorError);
    }
    expect(CliOperationSchema.safeParse({ type: 'items-preview', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID, top: 100, fields: ['Title'] }).success).toBe(false);
  });
  it('rejects command-injection attempts in every argument position', () => {
    const inject = ['Title;calc', 'Title && whoami', '--output', '-x', 'Title|dir', 'Ti tle', 'T$(id)', '`id`', 'Ti"tle', "Ti'tle", 'a,b', '../x', 'Title\nid', '', 'x'.repeat(61), '1abc'];
    for (const f of inject) expect(() => buildCliArgs({ type: 'items-preview', siteUrl: FIXTURE_SITE_URL, listId: FIXTURE_LIST_ID, top: 5, fields: [f] }), JSON.stringify(f)).toThrow();
    for (const id of ['x', `${FIXTURE_LIST_ID}; calc`, `${FIXTURE_LIST_ID} --output`, '../..', '{}', FIXTURE_LIST_ID.slice(1)]) expect(() => buildCliArgs({ type: 'fields', siteUrl: FIXTURE_SITE_URL, listId: id })).toThrow(ConnectorError);
    for (const u of ['https://contoso.sharepoint.com/sites/x; calc', 'https://contoso.sharepoint.com/sites/x && whoami', 'https://evil.example.com/sites/x', 'http://contoso.sharepoint.com/sites/x', 'file:///c:/windows', '--url', 'javascript:alert(1)']) {
      expect(() => buildCliArgs({ type: 'lists', siteUrl: u }), u).toThrow(ConnectorError);
    }
  });
  it('canonicalises the site URL so a query or fragment can never reach the command line', () => {
    const [, , , , url] = buildCliArgs({ type: 'web-get', siteUrl: 'https://CONTOSO.sharepoint.com/sites/x?$(calc)&y=1#frag' });
    expect(url).toBe('https://contoso.sharepoint.com/sites/x');
  });
  it('metacharacters that survive URL encoding are refused where a shell is unavoidable', () => {
    const [, , , , url] = buildCliArgs({ type: 'web-get', siteUrl: "https://contoso.sharepoint.com/sites/a;b'c(d)" });
    expect(url).toContain('%3B');
    expect(url).toContain("'");
    expect(SHELL_SAFE_ARG.test(url as string)).toBe(false);
    expect(SHELL_SAFE_ARG.test(FIXTURE_SITE_URL)).toBe(true);
  });
});

function fakeSpawn() {
  const spawned: { command: string; args: readonly string[]; shell: unknown }[] = [];
  let behaviour: (c: EventEmitter & { stdout: PassThrough; stderr: PassThrough; kill: () => void }) => void = () => undefined;
  const spawnImpl = (command: string, args: readonly string[], options: { shell?: unknown }) => {
    spawned.push({ command, args, shell: options.shell });
    const em = new EventEmitter();
    const child = Object.assign(em, { stdout: new PassThrough(), stderr: new PassThrough(), killed: false, kill() { child.killed = true; em.emit("close", null); } });
    queueMicrotask(() => behaviour(child as never));
    return child as never;
  };
  return { spawned, spawnImpl: spawnImpl as never, onSpawn: (f: typeof behaviour) => (behaviour = f) };
}
const OPTS = { timeoutMs: 200, maxOutputBytes: 100 };

describe('process runner', () => {
  it('spawns directly with an argument array and no shell on non-Windows platforms', async () => {
    const f = fakeSpawn();
    f.onSpawn((c) => {
      c.stdout.write('"ok"');
      c.emit('close', 0);
    });
    const r = await new NodeCliRunner({ platform: 'linux', spawnImpl: f.spawnImpl }).execute({ type: 'version' }, OPTS);
    expect(r).toMatchObject({ exitCode: 0, stdout: '"ok"' });
    expect(f.spawned[0]).toEqual({ command: 'm365', args: ['version', '--output', 'json'], shell: false });
  });
  it('uses the .cmd shim through a shell on Windows only after every argument passes the strict pattern', async () => {
    const f = fakeSpawn();
    f.onSpawn((c) => c.emit('close', 0));
    const run = new NodeCliRunner({ platform: 'win32', spawnImpl: f.spawnImpl });
    await run.execute({ type: 'web-get', siteUrl: FIXTURE_SITE_URL }, OPTS);
    expect(f.spawned[0]).toMatchObject({ command: 'm365.cmd', shell: true });
    const refused = await run.execute({ type: 'web-get', siteUrl: "https://contoso.sharepoint.com/sites/a;b'c" }, OPTS);
    expect(refused.exitCode).toBe(2);
    expect(f.spawned).toHaveLength(1); // never started
  });
  it('reports a missing executable', async () => {
    const f = fakeSpawn();
    f.onSpawn((c) => c.emit('error', Object.assign(new Error('x'), { code: 'ENOENT' })));
    expect(await new NodeCliRunner({ platform: 'linux', spawnImpl: f.spawnImpl }).execute({ type: 'version' }, OPTS)).toMatchObject({ notInstalled: true });
  });
  it('times out, cancels and caps output', async () => {
    const f = fakeSpawn();
    const run = new NodeCliRunner({ platform: 'linux', spawnImpl: f.spawnImpl });
    f.onSpawn(() => undefined);
    expect(await run.execute({ type: 'version' }, { timeoutMs: 20, maxOutputBytes: 100 })).toMatchObject({ timedOut: true });
    const ac = new AbortController();
    f.onSpawn(() => ac.abort());
    expect(await run.execute({ type: 'version' }, { ...OPTS, timeoutMs: 1000, signal: ac.signal })).toMatchObject({ cancelled: true });
    f.onSpawn((c) => c.stdout.write('x'.repeat(500)));
    expect(await run.execute({ type: 'version' }, { timeoutMs: 1000, maxOutputBytes: 100 })).toMatchObject({ outputTruncated: true });
  });
  it('rejects operations that are not in the allow-list before spawning anything', () => {
    const f = fakeSpawn();
    expect(() => new NodeCliRunner({ spawnImpl: f.spawnImpl }).execute({ type: 'exec' } as never, OPTS)).toThrow();
    expect(f.spawned).toHaveLength(0);
  });
});

describe('status, masking and error classification', () => {
  it('parses status and masks the identity (never the full UPN)', () => {
    const s = parseCliStatus(STATUS);
    expect(s.connected).toBe(true);
    expect(s.identity?.displayNameMasked).toBe('a***@example.com');
    expect(JSON.stringify(s)).not.toContain('alice@example.com');
    expect(parseCliStatus('false')).toEqual({ connected: false });
    expect(parseCliStatus('')).toEqual({ connected: false });
    expect(() => parseCliStatus('{not json')).toThrow(ConnectorError);
    expect(maskIdentity('not an email')).toBe('***');
  });
  it('classifies failures without turning 403 into not-found', () => {
    const c = (stderr: string, extra: Partial<CliRawResult> = {}) => classifyCliFailure({ exitCode: 1, stdout: '', stderr, ...extra });
    expect(c('', { notInstalled: true })).toBe('cli-not-installed');
    expect(c('Error: Log in to Microsoft 365 first. Please run m365 login')).toBe('cli-signed-out');
    expect(c('Error: 403 FORBIDDEN access denied')).toBe('access-denied');
    expect(c('Error: List does not exist. 404')).toBe('list-not-found');
    expect(c('AADSTS53003: Access blocked by Conditional Access policies')).toBe('conditional-access');
    expect(c('403 does not exist')).toBe('access-denied'); // order matters: denied wins over not-found
    expect(c('', { timedOut: true })).toBe('timeout');
    expect(c('', { cancelled: true })).toBe('cancelled');
    expect(c('', { outputTruncated: true })).toBe('output-too-large');
    expect(c('boom')).toBe('unknown');
  });
  it('sanitises stderr: no e-mail, URL, token, GUID or secret', () => {
    const s = sanitizeStderr('Error for alice@example.com at https://contoso.sharepoint.com/sites/x id 11111111-2222-4333-8444-555555555555 Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.abc password: hunter2 '.repeat(5));
    for (const leak of ['alice', 'contoso', '11111111', 'eyJ', 'hunter2']) expect(s).not.toContain(leak);
    expect(s.length).toBeLessThanOrEqual(200);
  });
  it('skips unreadable fields instead of failing the whole schema', () => {
    const r = parseFields(JSON.stringify([{ InternalName: 'A', Title: 'A', TypeAsString: 'Text' }, { nope: 1 }, 5]));
    expect(r).toMatchObject({ skipped: 2 });
    expect(r.fields).toHaveLength(1);
    expect(() => parseFields('{}')).toThrow(ConnectorError);
  });
});

describe('CLI connector', () => {
  const site = { tenantHost: 'contoso.sharepoint.com', siteServerRelativeUrl: '/sites/Projects' };
  const target = { site, listId: FIXTURE_LIST_ID };
  it('probes version then status and reports the masked identity', async () => {
    const r = fakeRunner();
    const c = new M365CliConnector(r);
    const p = await c.probe();
    expect(p).toMatchObject({ available: true, identity: { connector: 'm365-cli', displayNameMasked: 'a***@example.com', authenticated: true, permissionMode: 'delegated' } });
    expect(r.calls.map((x) => x.type)).toEqual(['version', 'status']);
    expect(JSON.stringify(p)).not.toContain('alice@example.com');
  });
  it('distinguishes not installed, signed out, access denied and conditional access', async () => {
    expect(await new M365CliConnector(fakeRunner({ version: { exitCode: null, stdout: '', stderr: '', notInstalled: true } })).probe()).toMatchObject({ available: false, reason: 'cli-not-installed' });
    const out = await new M365CliConnector(fakeRunner({ status: ok('false') })).probe();
    expect(out).toMatchObject({ available: false, reason: 'cli-signed-out' });
    expect(out.detail).toContain('Studio never signs in for you');
    const c = new M365CliConnector(fakeRunner({ lists: { exitCode: 1, stdout: '', stderr: 'Error: 403 Forbidden' } }));
    await c.connect({});
    await expect(c.listLists(site)).rejects.toMatchObject({ code: 'access-denied' });
    const ca = new M365CliConnector(fakeRunner({ lists: { exitCode: 1, stdout: '', stderr: 'AADSTS53003 conditional access' } }));
    await ca.connect({});
    await expect(ca.listLists(site)).rejects.toMatchObject({ code: 'conditional-access' });
    const nf = new M365CliConnector(fakeRunner({ 'list-get': { exitCode: 1, stdout: '', stderr: 'List does not exist' } }));
    await nf.connect({});
    await expect(nf.getListSchema(target)).rejects.toMatchObject({ code: 'list-not-found' });
  });
  it('requires a connection and refuses an identity mismatch', async () => {
    const c = new M365CliConnector(fakeRunner());
    await expect(c.listLists(site)).rejects.toMatchObject({ code: 'cli-signed-out' });
    await expect(c.connect({ expectIdentityMasked: 'b***@example.com' })).rejects.toMatchObject({ code: 'identity-mismatch' });
    await expect(c.connect({ expectIdentityMasked: 'a***@example.com' })).resolves.toMatchObject({ connector: 'm365-cli' });
  });
  it('lists lists, reads the schema and returns valid native types', async () => {
    const c = new M365CliConnector(fakeRunner());
    await c.connect({});
    const lists = await c.listLists(site);
    expect(lists).toHaveLength(1); // the malformed entry is skipped
    expect(lists[0]).toMatchObject({ id: FIXTURE_LIST_ID, title: 'Issues', serverRelativeUrl: '/sites/Projects/Lists/Issues' });
    const s = await c.getListSchema(target);
    expect(s.list.Title).toBe('Issues');
    expect(s.fields.length).toBe(fixtureNativeSchema().fields.length);
  });
  it('previews at most 25 or 50 rows, selected fields only, and reports truncation', async () => {
    const r = fakeRunner();
    const c = new M365CliConnector(r);
    await c.connect({});
    const p25 = await c.previewItems(target, { top: 25, fields: ['Title', 'Status'] });
    expect(p25.items).toHaveLength(25);
    expect(p25.partial).toBe(true);
    const call = r.calls.at(-1) as Extract<CliOperation, { type: 'items-preview' }>;
    expect(call.top).toBe(26); // one extra row to know about truncation
    expect(call.fields).toEqual(['Title', 'Status']);
    expect((await c.previewItems(target, { top: 500, fields: ['Title'] })).items).toHaveLength(50);
    expect((r.calls.at(-1) as Extract<CliOperation, { type: 'items-preview' }>).top).toBe(51);
    await expect(c.previewItems(target, { top: 25, fields: [] })).rejects.toMatchObject({ code: 'invalid-input' });
  });
  it('rejects malformed JSON and non-array results', async () => {
    const c = new M365CliConnector(fakeRunner({ lists: ok('not json'), fields: ok('{}') }));
    await c.connect({});
    await expect(c.listLists(site)).rejects.toMatchObject({ code: 'malformed-output' });
    await expect(c.getListSchema(target)).rejects.toMatchObject({ code: 'malformed-output' });
  });
  it('never logs out, signs in or reads anything but typed operations', async () => {
    const r = fakeRunner();
    const c = new M365CliConnector(r);
    await c.connect({});
    await c.listLists(site);
    await c.getListSchema(target);
    await c.disconnect();
    expect(new Set(r.calls.map((x) => x.type))).toEqual(new Set(['version', 'status', 'lists', 'list-get', 'fields']));
  });
});
