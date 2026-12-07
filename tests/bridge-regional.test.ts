import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import { ALLOWED_BY_OP, BRIDGE_READ_OPS, readOpOf, REGIONAL_SETTINGS_PATH, restPlan, TIME_ZONE_PATH, toSameOriginPath } from '../src/core/bridge/allowlist';
import { validateJob, validateResult } from '../src/core/bridge/minimized';
import { ConnectorError } from '../src/core/connectors/types';
import { regionalProfileFromSharePoint } from '../src/core/livedata/list/regional';
import { FIXTURE_HOST } from './dataFixtures';
import { closeAll, makeExtension, makeStudio, runReader, startCompanion } from './bridgeHarness';

/** Browser Bridge REGIONAL_SETTINGS and TIME_ZONE (approved 2026-11-30): two fixed, read-only, minimized GETs. */
afterEach(closeAll);
const site = { tenantHost: FIXTURE_HOST, siteServerRelativeUrl: '/sites/Projects' };
const job = (op: string, plan: string, extra: Record<string, unknown> = {}) => ({ jobId: 'job_abcdefghijklmnop', op, sitePath: '/sites/Projects', plan, personFields: [], lookupFields: [], ...extra });
const refused = (f: () => unknown) => {
  try {
    f();
    return false;
  } catch (e) {
    return e instanceof ConnectorError && e.code === 'invalid-input';
  }
};

describe('allow-list: exactly two new fixed shapes', () => {
  it('accepts only the approved strings, for their own operation', () => {
    expect(REGIONAL_SETTINGS_PATH).toBe('/_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign');
    expect(TIME_ZONE_PATH).toBe('/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information');
    expect(restPlan.regionalSettings()).toBe(REGIONAL_SETTINGS_PATH);
    expect(restPlan.timeZone()).toBe(TIME_ZONE_PATH);
    expect(readOpOf(REGIONAL_SETTINGS_PATH)).toBe('REGIONAL_SETTINGS');
    expect(readOpOf(TIME_ZONE_PATH)).toBe('TIME_ZONE');
    expect([...BRIDGE_READ_OPS]).toEqual(['LISTS', 'LIST_METADATA', 'LIST_FIELDS', 'LIST_ITEMS_PREVIEW', 'REGIONAL_SETTINGS', 'TIME_ZONE', 'SITE_PAGES']); // SITE_PAGES: v0.7, D-049
    expect(Object.keys(ALLOWED_BY_OP)).toHaveLength(7);
  });

  it('rejects alternate $select, $expand, extra parameters, other casing, absolute URLs, traversal and other endpoints', () => {
    const bad = [
      '/_api/web/RegionalSettings',
      '/_api/web/RegionalSettings?$select=LocaleId',
      '/_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign,InstalledLanguages',
      '/_api/web/RegionalSettings?$select=*',
      `${REGIONAL_SETTINGS_PATH}&$expand=TimeZones`,
      `${REGIONAL_SETTINGS_PATH}&x=1`,
      `${REGIONAL_SETTINGS_PATH}#x`,
      `${REGIONAL_SETTINGS_PATH} `,
      REGIONAL_SETTINGS_PATH.toLowerCase(),
      `https://contoso.sharepoint.com${REGIONAL_SETTINGS_PATH}`,
      `//contoso.sharepoint.com${REGIONAL_SETTINGS_PATH}`,
      `/_api/web/../web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign`,
      '/_api/web/RegionalSettings/TimeZone',
      '/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information&$expand=Information',
      '/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information,Bias',
      '/_api/web/RegionalSettings/TimeZones?$select=Id,Description,Information',
      '/_api/web/RegionalSettings/InstalledLanguages',
      '/_api/web/currentuser?$select=Id',
      '/_api/SP.UserProfiles.PeopleManager/GetMyProperties',
      `/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information%26x=1`,
    ];
    for (const u of bad) expect(readOpOf(u), u).toBeNull();
  });

  it('the job cannot carry another operation, a method, a body, a query of its own or another site path', () => {
    expect(validateJob(job('REGIONAL_SETTINGS', REGIONAL_SETTINGS_PATH)).op).toBe('REGIONAL_SETTINGS');
    expect(validateJob(job('TIME_ZONE', TIME_ZONE_PATH)).op).toBe('TIME_ZONE');
    expect(refused(() => validateJob(job('REGIONAL_SETTINGS', TIME_ZONE_PATH)))).toBe(true);
    expect(refused(() => validateJob(job('LISTS', REGIONAL_SETTINGS_PATH)))).toBe(true);
    expect(refused(() => validateJob(job('REGIONAL_SETTINGS', REGIONAL_SETTINGS_PATH, { method: 'POST' })))).toBe(true); // POST cannot be expressed
    expect(refused(() => validateJob(job('REGIONAL_SETTINGS', REGIONAL_SETTINGS_PATH, { body: '{}' })))).toBe(true);
    expect(refused(() => validateJob(job('REGIONAL_SETTINGS', REGIONAL_SETTINGS_PATH, { select: 'InstalledLanguages' })))).toBe(true);
    for (const sitePath of ['/sites/../sites/Other', '//evil.example', '/sites/Projects/%2e%2e', 'sites/Projects', '/sites/Pro jects']) expect(refused(() => validateJob(job('REGIONAL_SETTINGS', REGIONAL_SETTINGS_PATH, { sitePath }))), sitePath).toBe(true);
    expect(toSameOriginPath('/sites/Projects', REGIONAL_SETTINGS_PATH)).toBe(`/sites/Projects${REGIONAL_SETTINGS_PATH}`);
  });
});

describe('minimization in the tab and re-validation', () => {
  it('the injected reader returns only the approved regional properties (GET, same origin)', async () => {
    const page = { calls: [] as { path: string; init: RequestInit | undefined }[] };
    const out = JSON.parse(await runReader(page, { jobId: 'job_abcdefghijklmnop', op: 'REGIONAL_SETTINGS', path: `/sites/Projects${REGIONAL_SETTINGS_PATH}`, personFields: [], lookupFields: [] })) as { ok: boolean; data: Record<string, unknown> };
    expect(out.ok).toBe(true);
    expect(Object.keys(out.data).sort()).toEqual(['DateFormat', 'DateSeparator', 'DecimalSeparator', 'DigitGrouping', 'LocaleId', 'NegativeSign', 'ThousandSeparator', 'Time24', 'TimeSeparator']);
    const tz = JSON.parse(await runReader(page, { jobId: 'job_abcdefghijklmnop', op: 'TIME_ZONE', path: `/sites/Projects${TIME_ZONE_PATH}`, personFields: [], lookupFields: [] })) as { data: Record<string, unknown> };
    expect(tz.data).toEqual({ Id: 2, Description: '(UTC) Dublin, Edinburgh, Lisbon, London', Information: { Bias: 0, StandardBias: 0, DaylightBias: -60 } });
    for (const c of page.calls) expect(c.init).toMatchObject({ method: 'GET', credentials: 'same-origin', redirect: 'error' });
  });

  it('the in-tab reducer drops hostile or oversized values; the wire schema refuses anything extra', async () => {
    const page = { calls: [], respond: () => ({ status: 200, body: { LocaleId: -5, DateFormat: 'x', DateSeparator: '////', DecimalSeparator: '.', ThousandSeparator: { a: 1 }, Time24: 'yes', DigitGrouping: 'x'.repeat(50), NegativeSign: '-', Extra: 'secret' } }) };
    const out = JSON.parse(await runReader(page, { jobId: 'job_abcdefghijklmnop', op: 'REGIONAL_SETTINGS', path: `/sites/Projects${REGIONAL_SETTINGS_PATH}`, personFields: [], lookupFields: [] })) as { data: Record<string, unknown> };
    expect(out.data).toEqual({ DecimalSeparator: '.', NegativeSign: '-' });
    const j = { jobId: 'job_abcdefghijklmnop', op: 'REGIONAL_SETTINGS' as const };
    expect(() => validateResult(j, JSON.stringify({ ok: true, jobId: j.jobId, op: j.op, status: 200, data: { LocaleId: 2057, UserPrincipalName: 'pat@example.com' } }))).toThrow(ConnectorError);
    expect(() => validateResult({ ...j, op: 'TIME_ZONE' }, JSON.stringify({ ok: true, jobId: j.jobId, op: 'TIME_ZONE', status: 200, data: { Id: 2, Information: { Bias: 0, Secret: 1 } } }))).toThrow(ConnectorError);
  });
});

describe('end to end through the companion and the extension', () => {
  async function connected(page?: Parameters<typeof makeExtension>[1] extends infer O ? (O extends { page?: infer P } ? P : never) : never) {
    const comp = await startCompanion({ pollHoldMs: 150, jobTimeoutMs: 3000 });
    const ext = makeExtension(comp, page ? { page } : {});
    expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
    const studio = makeStudio(comp);
    await studio.connector.connect({});
    return { ext, studio };
  }

  it('Studio receives only the approved facts and builds a profile from them', async () => {
    const { ext, studio } = await connected();
    const r = await studio.connector.getRegionalSettings(site);
    const all = JSON.stringify(r);
    for (const leak of ['pat@example.com', 'secret-language', 'tz-secret', 'all zones', 'WorkDays', 'InstalledLanguages', 'CurrentUser', 'AM', 'Collation']) expect(all, leak).not.toContain(leak);
    expect(ext.page.calls.map((c) => c.path)).toEqual([`/sites/Projects${REGIONAL_SETTINGS_PATH}`, `/sites/Projects${TIME_ZONE_PATH}`]);
    const p = regionalProfileFromSharePoint(r.settings, r.timeZone, undefined, 'sharepoint-web-regional-settings');
    expect(p).toMatchObject({ dateOrder: 'dmy', time24: true, decimalSeparator: '.', thousandSeparator: ',', liveDataTimeZoneSemantics: 'unknown', siteTimeZoneMetadata: { description: '(UTC) Dublin, Edinburgh, Lisbon, London' } });
    await ext.session.disconnect();
  });

  it('another site host is refused before any request; an oversized response is refused; a missing time zone is tolerated', async () => {
    const { ext, studio } = await connected();
    let code = '';
    try {
      await studio.connector.getRegionalSettings({ tenantHost: 'fabrikam.sharepoint.com', siteServerRelativeUrl: '/sites/Projects' });
    } catch (e) {
      code = e instanceof ConnectorError ? e.code : 'other';
    }
    expect(code).toBe('wrong-tenant-tab');
    expect(ext.page.calls).toHaveLength(0);
    await ext.session.disconnect();

    const big = await connected({ calls: [], respond: () => ({ status: 200, body: {}, headers: { 'content-length': String(6 * 1024 * 1024) } }) });
    let bigCode = '';
    try {
      await big.studio.connector.getRegionalSettings(site);
    } catch (e) {
      bigCode = e instanceof ConnectorError ? e.code : 'other';
    }
    expect(bigCode).toBe('response-too-large');
    await big.ext.session.disconnect();

    const noTz = await connected({ calls: [], respond: (p: string) => (/TimeZone/.test(p) ? { status: 403 } : undefined) });
    const r = await noTz.studio.connector.getRegionalSettings(site);
    expect(r.timeZone).toBeNull();
    expect(r.settings).toMatchObject({ LocaleId: 2057 });
    await noTz.ext.session.disconnect();
  });
});

describe('extension manifest unchanged', () => {
  it('permissions stay activeTab, scripting and http://127.0.0.1/* only', () => {
    const m = JSON.parse(readFileSync('browser-bridge-extension/public/manifest.json', 'utf8')) as { permissions?: string[]; host_permissions?: string[]; content_scripts?: unknown; externally_connectable?: unknown };
    expect(m.permissions).toEqual(['activeTab', 'scripting']);
    expect(m.host_permissions).toEqual(['http://127.0.0.1/*']);
    expect(m.content_scripts).toBeUndefined();
    expect(m.externally_connectable).toBeUndefined();
  });
});
