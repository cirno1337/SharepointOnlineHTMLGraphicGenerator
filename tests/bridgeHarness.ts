import { request, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { runInNewContext } from 'node:vm';
import { createCompanionServer, type CompanionServerOptions } from '../companion/server';
import { BridgeBroker, type BrokerOptions } from '../src/core/bridge/broker';
import { createPairing, formatBridgeCode, STUDIO_OPERATIONS, type PairingChallenge } from '../src/core/bridge/protocol';
import { RelayTransport } from '../src/core/connectors/bridge/relayClient';
import { BridgeConnector } from '../src/core/connectors/bridge/connector';
import type { CliOperationRunner } from '../src/core/connectors/cli/operations';
import { readerMain } from '../browser-bridge-extension/src/injected';
import { BridgeSession, type BridgeDeps } from '../browser-bridge-extension/src/bridgeSession';
import { FIXTURE_HOST, FIXTURE_LIST_ID, fixtureItems, fixtureNativeSchema } from './dataFixtures';

export const STUDIO_ORIGIN = 'http://localhost:5173';
export const EXT_ID = 'abcdefghijklmnopabcdefghijklmnop';
export const EXT_ORIGIN = `chrome-extension://${EXT_ID}`;
export const TAB_URL = `https://${FIXTURE_HOST}/sites/Projects/SitePages/Home.aspx`;

export const servers: Server[] = [];
export function closeAll(): void {
  while (servers.length) servers.pop()?.close();
}

const noRunner: CliOperationRunner = { execute: () => Promise.resolve({ exitCode: 1, stdout: '', stderr: 'unused' }) };

export interface Companion {
  port: number;
  challenge: PairingChallenge;
  broker: BridgeBroker;
  code: string;
}

export async function startCompanion(o: { studioOrigin?: string; challenge?: PairingChallenge; broker?: BrokerOptions; pollHoldMs?: number; jobTimeoutMs?: number; resumeTtlMs?: number; now?: () => number } = {}): Promise<Companion> {
  const studioOrigin = o.studioOrigin ?? STUDIO_ORIGIN;
  const challenge = o.challenge ?? createPairing({ host: FIXTURE_HOST, origin: studioOrigin, allowedOperations: STUDIO_OPERATIONS, ...(o.now ? { now: o.now() } : {}) });
  const broker = new BridgeBroker({ ...(o.now ? { now: o.now } : {}), ...(o.broker ?? {}) });
  const opts: CompanionServerOptions = { challenge, runner: noRunner, allowedOrigins: [studioOrigin], broker, ...(o.pollHoldMs !== undefined ? { pollHoldMs: o.pollHoldMs } : {}), ...(o.jobTimeoutMs !== undefined ? { jobTimeoutMs: o.jobTimeoutMs } : {}), ...(o.resumeTtlMs !== undefined ? { resumeTtlMs: o.resumeTtlMs } : {}), ...(o.now ? { now: o.now } : {}) };
  const server = createCompanionServer(opts);
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r));
  servers.push(server);
  const port = (server.address() as AddressInfo).port;
  return { port, challenge, broker, code: formatBridgeCode({ pairingId: challenge.pairingId, nonce: challenge.nonce, port, host: challenge.host }) };
}

/** A fetch implementation over node:http so the Origin header can be set (browsers set it themselves). */
export function nodeFetch(origin: string | null): typeof fetch {
  return ((input: string | URL | Request, init?: RequestInit) =>
    new Promise<Response>((resolve, reject) => {
      const u = new URL(String(input));
      const headers: Record<string, string> = { ...(init?.headers as Record<string, string> | undefined) };
      if (origin) headers.origin = origin;
      const req = request({ host: u.hostname, port: u.port, path: u.pathname + u.search, method: init?.method ?? 'GET', headers }, (res) => {
        let b = '';
        res.on('data', (c: Buffer) => (b += c.toString()));
        res.on('end', () => resolve({ ok: (res.statusCode ?? 0) >= 200 && (res.statusCode ?? 0) < 300, status: res.statusCode ?? 0, json: () => Promise.resolve(JSON.parse(b) as unknown), text: () => Promise.resolve(b) } as unknown as Response));
      });
      req.on('error', reject);
      if (typeof init?.body === 'string') req.write(init.body);
      req.end();
    })) as typeof fetch;
}

export interface FakePage {
  calls: { path: string; init: RequestInit | undefined }[];
  /** Override: return a response for a path, or undefined to use the default SharePoint fake. */
  respond?: (path: string) => { status: number; body?: unknown; text?: string; headers?: Record<string, string>; throws?: boolean; delayMs?: number } | undefined;
}

const J = (body: unknown) => ({ status: 200, body });
export function defaultSharePoint(path: string): { status: number; body?: unknown } {
  const nat = fixtureNativeSchema();
  const list = { Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' }, Description: 'secret description', EffectiveBasePermissions: { High: 1, Low: 2 }, SchemaXml: '<List/>' };
  // RegionalSettings / TimeZone: the full SharePoint shapes, with properties Studio must never receive
  if (/\/_api\/web\/RegionalSettings\/TimeZone\?/.test(path)) return J({ Description: '(UTC) Dublin, Edinburgh, Lisbon, London', Id: 2, Information: { Bias: 0, DaylightBias: -60, StandardBias: 0, Secret: 'tz-secret' }, CurrentUser: 'pat@example.com' });
  if (/\/_api\/web\/RegionalSettings\?/.test(path)) return J({ AM: 'AM', AdjustHijriDays: 0, CalendarType: 1, Collation: 25, DateFormat: 1, DateSeparator: '/', DecimalSeparator: '.', DigitGrouping: '3;0', FirstDayOfWeek: 1, InstalledLanguages: { Items: ['secret-language'] }, LocaleId: 2057, NegNumberMode: 1, NegativeSign: '-', PM: 'PM', ThousandSeparator: ',', Time24: true, TimeSeparator: ':', WorkDays: 62, UserPrincipalName: 'pat@example.com', TimeZones: [{ Description: 'all zones' }] });
  if (/\/_api\/web\/lists\?/.test(path)) return J({ value: [list, { ...list, Id: '99999999-2222-4333-8444-555555555555', Title: 'Hidden list', Hidden: true }] });
  if (/\/fields\?/.test(path)) return J({ value: nat.fields.map((f) => ({ ...f, ...(f.Choices && !Array.isArray(f.Choices) ? { Choices: f.Choices.results } : {}), CustomFormatter: '{"elmType":"div","txtContent":"x"}', SchemaXml: `<Field Type="Number" Name="${f.InternalName}" Decimals="2" Format="DateOnly" Description="private note" ResultType="Text"/>`, Description: 'private' })) });
  if (/\/items\?/.test(path)) {
    const top = Number(/\$top=(\d+)/.exec(path)?.[1]);
    return J({ value: fixtureItems(60).slice(0, top).map((r) => ({ ...r, 'odata.etag': 'x', Editor: { Title: 'Pat', EMail: 'pat@example.com', Id: 7 }, Secret: 'not requested' })) });
  }
  return J(list);
}

export function pageFetch(page: FakePage): (path: string, init?: RequestInit) => Promise<unknown> {
  return (path, init) => {
    page.calls.push({ path, init });
    const o = page.respond?.(path);
    if (o?.throws) return Promise.reject(new TypeError('Failed to fetch'));
    const r = o ?? defaultSharePoint(path);
    const text = (o && 'text' in o && o.text !== undefined ? o.text : JSON.stringify((r as { body?: unknown }).body ?? {})) as string;
    const headers = (o && 'headers' in o ? o.headers : undefined) ?? {};
    const res = { ok: r.status >= 200 && r.status < 300, status: r.status, headers: { get: (k: string) => headers[k.toLowerCase()] ?? null }, text: () => Promise.resolve(text) };
    return o?.delayMs ? new Promise((resolve) => setTimeout(() => resolve(res), o.delayMs)) : Promise.resolve(res);
  };
}

/** Runs the REAL injected function in an empty sandbox whose only global is the page's fetch. */
export function runReader(page: FakePage, args: { jobId: string; op: string; path: string; personFields: string[]; lookupFields: string[] }, source: string = readerMain.toString()): Promise<string> {
  const fn = runInNewContext(`(${source})`, { fetch: pageFetch(page) }) as (a: typeof args) => Promise<string>;
  return fn(args);
}

export interface TestExtension {
  session: BridgeSession;
  page: FakePage;
  executed: string[];
  tabUrl: { current: string | undefined };
}

export function makeExtension(c: Companion, o: { tabUrl?: string; page?: FakePage; now?: () => number; fetchImpl?: typeof fetch } = {}): TestExtension {
  const page: FakePage = o.page ?? { calls: [] };
  const tabUrl = { current: o.tabUrl ?? TAB_URL };
  const executed: string[] = [];
  const deps: BridgeDeps = {
    tabs: { get: () => Promise.resolve({ url: tabUrl.current }) },
    execute: (_tab, args) => {
      executed.push(args.path);
      return runReader(page, args);
    },
    fetchImpl: o.fetchImpl ?? nodeFetch(EXT_ORIGIN),
    now: o.now ?? Date.now,
    extensionId: EXT_ID,
  };
  void c;
  return { session: new BridgeSession(deps), page, executed, tabUrl };
}

export function makeStudio(c: Companion, o: { fetchImpl?: typeof fetch; origin?: string; now?: () => number } = {}) {
  const transport = new RelayTransport({ code: { pairingId: c.challenge.pairingId, nonce: c.challenge.nonce, port: c.port, host: c.challenge.host }, origin: o.origin ?? STUDIO_ORIGIN, fetchImpl: o.fetchImpl ?? nodeFetch(o.origin ?? STUDIO_ORIGIN), ...(o.now ? { now: o.now } : {}) });
  return { transport, connector: new BridgeConnector(transport) };
}

export const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));

/**
 * A worker's network stack that can be terminated: kill() destroys every in-flight request (as when Edge terminates a
 * suspended service worker) and makes later calls fail. This simulates the lifecycle; it does not prove Edge behavior.
 */
export function killableFetch(origin: string): { fetchImpl: typeof fetch; kill: () => void } {
  const live = new Set<import('node:http').ClientRequest>();
  let dead = false;
  const fetchImpl = ((input: string | URL | Request, init?: RequestInit) =>
    new Promise<Response>((resolve, reject) => {
      if (dead) return reject(new TypeError('Failed to fetch'));
      const u = new URL(String(input));
      const headers: Record<string, string> = { ...(init?.headers as Record<string, string> | undefined), origin };
      const req = request({ host: u.hostname, port: u.port, path: u.pathname + u.search, method: init?.method ?? 'GET', headers }, (res) => {
        let b = '';
        res.on('data', (c: Buffer) => (b += c.toString()));
        res.on('end', () => {
          live.delete(req);
          if (dead) return reject(new TypeError('Failed to fetch'));
          resolve({ ok: (res.statusCode ?? 0) >= 200 && (res.statusCode ?? 0) < 300, status: res.statusCode ?? 0, json: () => Promise.resolve(JSON.parse(b) as unknown), text: () => Promise.resolve(b) } as unknown as Response);
        });
      });
      live.add(req);
      req.on('error', (e) => {
        live.delete(req);
        reject(e);
      });
      if (typeof init?.body === 'string') req.write(init.body);
      req.end();
    })) as typeof fetch;
  return {
    fetchImpl,
    kill: () => {
      dead = true;
      for (const r of live) r.destroy();
      live.clear();
    },
  };
}
