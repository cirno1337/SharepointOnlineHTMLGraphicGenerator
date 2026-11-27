import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { BridgeConnector, assertReadOnlyRelativeGet, restPlan, type BridgeTransport } from '../src/core/connectors/bridge/connector';
import { M365CliConnector } from '../src/core/connectors/cli/connector';
import { planConnectorSwitch } from '../src/core/connectors/select';
import { ConnectorError } from '../src/core/connectors/types';
import { createDataSource, includedFields, updateFieldSetting } from '../src/core/data/source';
import { suggest } from '../src/core/data/suggest';
import { emptyProject, parseProject } from '../src/core/project';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { siteUrlOf } from '../src/core/sharepoint/url';
import { buildBaselineProject } from '../src/core/templates/baseline';
import { FIXTURE_HOST, FIXTURE_LIST_ID, FIXTURE_LIST_URL, fixtureItems, fixtureNativeSchema } from './dataFixtures';

interface MockOptions {
  installed?: boolean;
  connected?: boolean;
  tabHost?: string;
  identityMasked?: string;
  deny?: (url: string) => number | undefined;
}
function mockBridge(o: MockOptions = {}): BridgeTransport & { requests: string[] } {
  const requests: string[] = [];
  const nat = fixtureNativeSchema();
  return {
    requests,
    status: () => Promise.resolve({ installed: o.installed ?? true, connected: o.connected ?? true, tabHost: o.tabHost ?? FIXTURE_HOST, identityMasked: o.identityMasked ?? 'a***@example.com' }),
    get(url) {
      requests.push(url);
      const denied = o.deny?.(url);
      if (denied) return Promise.resolve({ status: denied, json: {} });
      if (url.startsWith('/_api/web/lists?')) return Promise.resolve({ status: 200, json: { value: [{ Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } }] } });
      if (url.includes('/fields?')) return Promise.resolve({ status: 200, json: { value: nat.fields } });
      if (url.includes('/items?')) {
        const top = Number(/\$top=(\d+)/.exec(url)?.[1]);
        return Promise.resolve({ status: 200, json: { value: fixtureItems(60).slice(0, top) } });
      }
      return Promise.resolve({ status: 200, json: { Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } } });
    },
  };
}

describe('discovery workflow with a mock Browser Bridge', () => {
  it('pastes a URL, reads schema, previews 25 rows, overrides a type, suggests, saves without samples and exports cleanly', async () => {
    const transport = mockBridge();
    const bridge = new BridgeConnector(transport);
    // 1-2. paste and parse
    const target = await bridge.resolveUrl(FIXTURE_LIST_URL);
    expect(target).toMatchObject({ kind: 'list', siteServerRelativeUrl: '/sites/Projects', listTitleCandidate: 'Issues' });
    // 3. connect
    const conn = await bridge.connect({});
    expect(conn.identity).toMatchObject({ connector: 'browser-bridge', displayNameMasked: 'a***@example.com', hostMasked: 'con***.sharepoint.com', permissionMode: 'delegated' });
    // 4. list + schema + normalize
    const site = { tenantHost: target.tenantHost, siteServerRelativeUrl: target.siteServerRelativeUrl };
    const lists = await bridge.listLists(site);
    const hit = lists.find((l) => l.title === target.listTitleCandidate)!;
    const schema = normalizeListSchema(await bridge.getListSchema({ site, listId: hit.id }), { connectionAlias: 'edge', now: () => '2026-11-27T00:00:00.000Z' });
    let ds = createDataSource({ id: 'src1', schema, connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'Projects', listTitle: hit.title, listServerRelativeUrl: hit.serverRelativeUrl, listId: hit.id });
    // 5. preview 25 for the included fields only
    const inc = includedFields(ds);
    const fieldTypes = schema.fields.filter((f) => inc.includes(f.internalName));
    const prev = await bridge.previewItems({ site, listId: hit.id }, { top: 25, fields: inc, fieldTypes });
    expect(prev.items).toHaveLength(25);
    expect(prev.partial).toBe(true);
    const { records } = normalizeItems(prev.items, schema, inc, 25);
    expect(records).toHaveLength(25);
    expect(records[0]!.values.Author).toBe('Alex Example');
    // every request was an allow-listed relative GET
    for (const u of transport.requests) expect(() => assertReadOnlyRelativeGet(u)).not.toThrow();
    const itemUrl = transport.requests.find((u) => u.includes('/items?'))!;
    expect(itemUrl).toContain('$top=26'); // one extra row to detect truncation
    expect(itemUrl).toContain('Author/Title');
    expect(itemUrl).not.toContain('Attachments');
    expect(itemUrl).not.toMatch(/_UIVersionString|SecretHidden|FileSystemObjectType/);
    // 7. override one type, 8. suggestions
    ds = updateFieldSetting(ds, 'Priority', { displayType: 'percentage' });
    expect(ds.fieldSettings.Priority?.displayType).toBe('percentage');
    const sug = suggest(ds.schema, includedFields(ds), records);
    expect(sug.find((s) => s.id === 'choice-small:Status')?.explanation).toContain('4 configured values');
    // 9. save and reload the schema without sample rows
    const p = emptyProject();
    p.page.dataSources = [ds];
    const text = JSON.stringify(p);
    expect(text).not.toContain('Issue 1');
    expect(text).not.toContain('Alex Example');
    expect(text).not.toContain('example.com');
    expect(text).not.toContain(FIXTURE_HOST);
    const reloaded = parseProject(JSON.parse(text));
    expect(reloaded.ok).toBe(true);
    if (reloaded.ok) expect(reloaded.project.page.dataSources[0]!.fieldSettings.Priority?.displayType).toBe('percentage');
    // 12. exporting an existing page with and without the data source is byte-identical and leak-free
    const base = buildBaselineProject();
    const withDs = structuredClone(base);
    withDs.page.dataSources = [ds];
    const ctx = { exportedAt: '2026-01-02T03:04:05.000Z', studioBuild: 'test' };
    expect(renderPage(withDs, ctx)).toBe(renderPage(base, ctx));
  });

  it('detects a connector identity mismatch when falling back from the bridge to the CLI', () => {
    const bridgeId = { connector: 'browser-bridge' as const, displayNameMasked: 'a***@example.com', authenticated: true, permissionMode: 'delegated' as const };
    const cli = (masked: string) => ({ kind: 'm365-cli' as const, available: true, identity: { connector: 'm365-cli' as const, displayNameMasked: masked, authenticated: true, permissionMode: 'delegated' as const } });
    const down = { kind: 'browser-bridge' as const, available: false };
    expect(planConnectorSwitch(bridgeId, [down, cli('a***@example.com')]).requiresConfirmation).toBe(false);
    const mismatch = planConnectorSwitch(bridgeId, [down, cli('z***@example.com')]);
    expect(mismatch.requiresConfirmation).toBe(true);
    expect(mismatch.prompt).toContain('z***@example.com');
    expect(mismatch.prompt).not.toMatch(/[a-z]{3,}@/);
  });

  it('a CLI connector built over the same fixtures returns the same normalized schema', async () => {
    const nat = fixtureNativeSchema();
    const cli = new M365CliConnector({
      execute: (op) =>
        Promise.resolve({
          exitCode: 0,
          stderr: '',
          stdout:
            op.type === 'status'
              ? JSON.stringify({ connectedAs: 'alice@example.com' })
              : op.type === 'version'
                ? '"v12.1.0"'
                : op.type === 'list-get'
                  ? JSON.stringify({ Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } })
                  : JSON.stringify(nat.fields),
        }),
    });
    await cli.connect({});
    const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
    const a = normalizeListSchema(await cli.getListSchema({ site, listId: FIXTURE_LIST_ID }), { now: () => 'x' });
    const bridge = new BridgeConnector(mockBridge());
    await bridge.connect({});
    const b = normalizeListSchema(await bridge.getListSchema({ site, listId: FIXTURE_LIST_ID }), { now: () => 'x' });
    expect(JSON.stringify(a)).toBe(JSON.stringify(b));
  });
});

describe('Browser Bridge connector behavior', () => {
  const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
  const target = { site, listId: FIXTURE_LIST_ID };
  const expectCode = async (p: Promise<unknown>, code: string) => {
    await expect(p).rejects.toBeInstanceOf(ConnectorError);
    await expect(p).rejects.toMatchObject({ code });
  };

  it('distinguishes not installed, no tab, other tenant, site denied, list denied, sample denied and not found', async () => {
    await expectCode(new BridgeConnector(mockBridge({ installed: false })).connect({}), 'bridge-not-installed');
    await expectCode(new BridgeConnector(mockBridge({ connected: false })).connect({}), 'no-connected-tab');
    const other = new BridgeConnector(mockBridge({ tabHost: 'other.sharepoint.com' }));
    await other.connect({});
    await expectCode(other.listLists(site), 'wrong-tenant-tab');
    await expectCode(other.resolveUrl(FIXTURE_LIST_URL), 'wrong-tenant-tab');
    const siteDenied = new BridgeConnector(mockBridge({ deny: (u) => (u.startsWith('/_api/web/lists?') ? 403 : undefined) }));
    await siteDenied.connect({});
    await expectCode(siteDenied.listLists(site), 'site-access-denied');
    const listDenied = new BridgeConnector(mockBridge({ deny: (u) => (u.includes('/lists(') && !u.includes('/items') ? 403 : undefined) }));
    await listDenied.connect({});
    await expectCode(listDenied.getListSchema(target), 'list-access-denied');
    const sampleDenied = new BridgeConnector(mockBridge({ deny: (u) => (u.includes('/items?') ? 403 : undefined) }));
    await sampleDenied.connect({});
    const schema = normalizeListSchema(await sampleDenied.getListSchema(target), { now: () => 'x' });
    expect(schema.fields.length).toBeGreaterThan(5); // schema still loads
    await expectCode(sampleDenied.previewItems(target, { top: 5, fields: ['Title'] }), 'schema-loaded-sample-denied');
    const nf = new BridgeConnector(mockBridge({ deny: (u) => (u.includes('/lists(') ? 404 : undefined) }));
    await nf.connect({});
    await expectCode(nf.getListSchema(target), 'list-not-found');
  });
  it('a 403 is never reported as not found', async () => {
    const c = new BridgeConnector(mockBridge({ deny: () => 403 }));
    await c.connect({});
    for (const p of [c.listLists(site), c.getListSchema(target), c.previewItems(target, { top: 5, fields: ['Title'] })]) {
      const e = await p.catch((x: ConnectorError) => x);
      expect((e as ConnectorError).code).not.toBe('list-not-found');
    }
  });
  it('refuses an identity mismatch and calls before connecting', async () => {
    const c = new BridgeConnector(mockBridge());
    await expectCode(c.listLists(site), 'no-connected-tab');
    await expectCode(c.connect({ expectIdentityMasked: 'b***@example.com' }), 'identity-mismatch');
  });
  it('caps the preview at 25 rows and reports partial results', async () => {
    const c = new BridgeConnector(mockBridge());
    await c.connect({});
    const r = await c.previewItems(target, { top: 500, fields: ['Title'] });
    expect(r.items).toHaveLength(25);
    expect(r.partial).toBe(true);
  });
});

describe('bridge request allow-list', () => {
  const g = `guid'${FIXTURE_LIST_ID}'`;
  it('allows exactly the documented read-only shapes', () => {
    for (const u of [restPlan.lists(), restPlan.list(FIXTURE_LIST_ID), restPlan.fields(FIXTURE_LIST_ID), restPlan.items(FIXTURE_LIST_ID, 26, [{ internalName: 'Title', type: 'text' }, { internalName: 'Author', type: 'person' }])]) {
      expect(() => assertReadOnlyRelativeGet(u), u).not.toThrow();
    }
  });
  it('refuses writes, other endpoints, traversal, batch, absolute URLs and tokens', () => {
    const bad = [
      '/_api/contextinfo',
      '/_api/web/lists?$select=Id&$expand=RootFolder&$top=5&$batch',
      '/_api/$batch',
      `/_api/web/lists(${g})/items?$top=5&$select=Title/../../x`,
      `/_api/web/lists(${g})/roleassignments?$top=5`,
      `/_api/web/lists(${g})/GetSharingInformation`,
      `/_api/web/lists(${g})/delete`,
      `/_api/web/lists(${g})/items(1)`,
      `/_api/web/siteusers`,
      `/_api/web/currentuser`,
      'https://contoso.sharepoint.com/_api/web/lists?$select=Id&$expand=RootFolder&$top=5',
      `/_api/web/lists(${g})/items?$top=5&$select=Title&$orderby=Id`,
      `/_api/web/lists(${g})/items?$top=5&$select=Title%2e%2e`,
      `/_api/web/lists(${g})/fields?$top=5;DROP`,
      '/_layouts/15/userphoto.aspx',
      '',
    ];
    for (const u of bad) expect(() => assertReadOnlyRelativeGet(u), u).toThrow(ConnectorError);
    expect(() => assertReadOnlyRelativeGet(undefined as unknown as string)).toThrow();
  });
  it('rejects invalid ids and hostile field names while building the plan', () => {
    expect(() => restPlan.list("x'); DROP")).toThrow(ConnectorError);
    expect(() => restPlan.items(FIXTURE_LIST_ID, 5, [{ internalName: 'Title;x', type: 'text' }])).toThrow(ConnectorError);
    expect(restPlan.items(FIXTURE_LIST_ID, 5, [{ internalName: 'Title', type: 'text' }, { internalName: 'Attachments', type: 'attachments' }])).not.toContain('Attachments');
    expect(restPlan.items(FIXTURE_LIST_ID, 999, [{ internalName: 'Title', type: 'text' }])).toContain('$top=26');
    const many = Array.from({ length: 20 }, (_, i) => ({ internalName: `P${i}`, type: 'person' as const }));
    expect((restPlan.items(FIXTURE_LIST_ID, 5, many).match(/\/Title/g) ?? []).length).toBe(8); // lookup expansion capped
  });
  it('uses site URLs built from validated targets only', () => {
    expect(siteUrlOf({ tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' })).toBe('https://contoso.sharepoint.com/sites/Projects');
  });
});

describe('offline operation', () => {
  it('the data layer works with no connector at all (schema import path only)', () => {
    const ds = createDataSource({ id: 'o', schema: normalizeListSchema(fixtureNativeSchema(), { now: () => 'x' }), connector: 'schema-import', profileAlias: 'file', siteAlias: 'Projects', listTitle: 'Issues' });
    expect(suggest(ds.schema, includedFields(ds)).length).toBeGreaterThan(3);
  });
});
