import { describe, expect, it } from 'vitest';
import { BridgeBroker } from '../src/core/bridge/broker';
import { assertPlanForOp, readOpOf, restPlan, toSameOriginPath } from '../src/core/bridge/allowlist';
import { MAX_MINIMIZED_BYTES, validateJob, validateResult } from '../src/core/bridge/minimized';
import { formatBridgeCode, parseBridgeCode } from '../src/core/bridge/protocol';
import { ConnectorError } from '../src/core/connectors/types';
import { FIXTURE_LIST_ID } from './dataFixtures';

const JOB_ID = 'abcdefghijklmnopqrst';
const job = (over: Record<string, unknown> = {}) => ({ jobId: JOB_ID, op: 'LISTS', sitePath: '/sites/Projects', plan: restPlan.lists(), personFields: [], lookupFields: [], ...over });
const codeOf = (fn: () => unknown): string => {
  try {
    fn();
    return 'no-error';
  } catch (e) {
    return e instanceof ConnectorError ? e.code : 'other';
  }
};

describe('job validation (the extension and the companion use the same code)', () => {
  it('accepts the four shapes and rejects everything else', () => {
    expect(validateJob(job()).op).toBe('LISTS');
    expect(validateJob(job({ op: 'LIST_METADATA', plan: restPlan.list(FIXTURE_LIST_ID) })).op).toBe('LIST_METADATA');
    expect(validateJob(job({ op: 'LIST_FIELDS', plan: restPlan.fields(FIXTURE_LIST_ID) })).op).toBe('LIST_FIELDS');
    expect(validateJob(job({ op: 'LIST_ITEMS_PREVIEW', plan: restPlan.items(FIXTURE_LIST_ID, 26, [{ internalName: 'Title', type: 'text' }]) })).op).toBe('LIST_ITEMS_PREVIEW');
    for (const bad of [
      job({ op: 'DELETE' }),
      job({ plan: '/_api/web/lists/getbytitle(\'x\')/items(1)' }),
      job({ plan: `${restPlan.lists()}&$filter=1` }),
      job({ plan: `/_api/web/lists(guid'${FIXTURE_LIST_ID}')/items?$top=5&$select=Title,Attachments&$expand=AttachmentFiles/x` }),
      job({ plan: 'https://x.sharepoint.com/_api/web/lists?$select=Id&$expand=RootFolder&$top=5' }),
      job({ sitePath: '/sites/%2e%2e/x' }),
      job({ sitePath: '/sites/a//b' }),
      job({ sitePath: 'sites/x' }),
      job({ sitePath: '/sites/x?y=1' }),
      job({ jobId: 'short' }),
      job({ method: 'POST' }),
      job({ headers: { 'x-requestdigest': 'a' } }),
      job({ body: '{}' }),
      job({ personFields: ['__proto__'] }),
      job({ personFields: ['a b'] }),
      job({ lookupFields: Array.from({ length: 9 }, (_, i) => `F${i}`) }),
      null,
      'LISTS',
    ]) expect(codeOf(() => validateJob(bad))).toBe('invalid-input');
  });

  it('an operation cannot carry another operation\'s request', () => {
    expect(codeOf(() => assertPlanForOp('LIST_FIELDS', restPlan.lists()))).toBe('invalid-input');
    expect(readOpOf(restPlan.fields(FIXTURE_LIST_ID))).toBe('LIST_FIELDS');
    expect(readOpOf('/_api/web')).toBeNull();
    expect(toSameOriginPath('/', restPlan.lists())).toBe(restPlan.lists());
  });

  it('pairing codes round trip and reject junk (port range, host shape)', () => {
    const c = { pairingId: 'a'.repeat(22), nonce: 'b'.repeat(43), port: 51234, host: 'contoso.sharepoint.com' };
    expect(parseBridgeCode(formatBridgeCode(c))).toEqual(c);
    for (const bad of ['', 'a.b.c.d', `${c.pairingId}.${c.nonce}.80.contoso.sharepoint.com`, `${c.pairingId}.${c.nonce}.99999.contoso.sharepoint.com`, `${c.pairingId}.${c.nonce}.51234.`, `${c.pairingId}.${c.nonce}`]) expect(parseBridgeCode(bad)).toBeNull();
  });
});

describe('result validation (second and third line of defense after the tab)', () => {
  const ok = (data: unknown, op = 'LISTS') => JSON.stringify({ ok: true, jobId: JOB_ID, op, status: 200, data });
  it('refuses wrong job ids, wrong operations, extra shapes, oversize and non-JSON', () => {
    const j = { jobId: JOB_ID, op: 'LISTS' as const };
    expect(validateResult(j, ok({ value: [] })).ok).toBe(true);
    expect(codeOf(() => validateResult({ ...j, jobId: 'z'.repeat(20) }, ok({ value: [] })))).toBe('malformed-output');
    expect(codeOf(() => validateResult(j, ok({ value: [] }, 'LIST_FIELDS')))).toBe('malformed-output');
    expect(codeOf(() => validateResult(j, 'not json'))).toBe('malformed-output');
    expect(codeOf(() => validateResult(j, ok({ value: 'x' })))).toBe('malformed-output');
    expect(codeOf(() => validateResult(j, ok({ value: Array.from({ length: 501 }, () => ({ Id: '1', Title: 't' })) })))).toBe('malformed-output');
    expect(codeOf(() => validateResult(j, 'x'.repeat(MAX_MINIMIZED_BYTES + 5000)))).toBe('response-too-large');
    expect(codeOf(() => validateResult({ jobId: JOB_ID, op: 'LIST_ITEMS_PREVIEW' }, ok({ value: Array.from({ length: 26 }, () => ({ Title: 'a' })), truncated: true }, 'LIST_ITEMS_PREVIEW')))).toBe('malformed-output');
  });

  it('strips prototype keys and keeps person and lookup reductions', () => {
    const r = validateResult({ jobId: JOB_ID, op: 'LIST_ITEMS_PREVIEW' }, `{"ok":true,"jobId":"${JOB_ID}","op":"LIST_ITEMS_PREVIEW","status":200,"data":{"truncated":false,"value":[{"__proto__":"x","Title":"a","P":{"Title":"Pat"},"L":{"displayValue":"d","hasId":false}}]}}`);
    expect(r.ok && JSON.stringify(r.data)).toBe('{"truncated":false,"value":[{"Title":"a","P":{"Title":"Pat"},"L":{"displayValue":"d","hasId":false}}]}');
    expect(codeOf(() => validateResult({ jobId: JOB_ID, op: 'LIST_ITEMS_PREVIEW' }, ok({ truncated: false, value: [{ P: { Title: 'Pat', EMail: 'a@b.c' } }] }, 'LIST_ITEMS_PREVIEW')))).toBe('no-error');
  });
});

describe('broker: queueing, lifetime, disconnect', () => {
  const clock = () => {
    const c = { t: 1_000_000 };
    return { c, now: () => c.t };
  };
  const result = (jobId: string) => JSON.stringify({ ok: true, jobId, op: 'LISTS', status: 200, data: { value: [] } });

  it('hands one job to one poller and resolves with the validated result', async () => {
    const { now } = clock();
    const b = new BridgeBroker({ now });
    b.extensionConnect();
    const p = b.submit(job(), 1000);
    const polled = await b.poll(10);
    expect(polled?.jobId).toBe(JOB_ID);
    b.deliver(result(JOB_ID));
    expect((await p).ok).toBe(true);
    expect(b.status().busy).toBe(false);
  });

  it('a waiting poll receives a job submitted later; an idle poll returns null', async () => {
    const { now } = clock();
    const b = new BridgeBroker({ now });
    b.extensionConnect();
    expect(await b.poll(5)).toBeNull();
    const waiting = b.poll(1000);
    const p = b.submit(job(), 1000);
    expect((await waiting)?.jobId).toBe(JOB_ID);
    b.deliver(result(JOB_ID));
    await p;
  });

  it('rejects without an extension, while busy, on timeout and on a bad delivery', async () => {
    const { c, now } = clock();
    const b = new BridgeBroker({ now });
    expect(codeOf(() => b.submit(job()))).toBe('extension-not-connected');
    b.extensionConnect();
    const p = b.submit(job(), 30);
    expect(codeOf(() => b.submit(job({ jobId: 'q'.repeat(20) })))).toBe('bridge-busy');
    await expect(p).rejects.toMatchObject({ code: 'timeout' });
    const p2 = b.submit(job(), 1000);
    await b.poll(5);
    expect(codeOf(() => b.deliver('{"ok":true'))).toBe('malformed-output');
    await expect(p2).rejects.toMatchObject({ code: 'malformed-output' });
    c.t += 46_000; // the extension stopped polling
    expect(b.extensionConnected()).toBe(false);
  });

  it('ends after 30 idle minutes and after 2 hours even with activity, and never restarts', async () => {
    const a = clock();
    const idle = new BridgeBroker({ now: a.now });
    idle.extensionConnect();
    a.c.t += 29 * 60_000;
    expect(codeOf(() => idle.touch())).toBe('no-error');
    a.c.t += 31 * 60_000;
    expect(codeOf(() => idle.touch())).toBe('session-expired');
    expect(idle.endedReason).toBe('idle-timeout');
    a.c.t += 1;
    expect(codeOf(() => idle.extensionConnect())).toBe('session-expired');

    const m = clock();
    const max = new BridgeBroker({ now: m.now });
    max.extensionConnect();
    for (let i = 0; i < 4; i++) {
      m.c.t += 29 * 60_000;
      max.touch();
    }
    m.c.t += 5 * 60_000; // 121 minutes since the start
    expect(codeOf(() => max.touch())).toBe('session-expired');
    expect(max.endedReason).toBe('max-age');
  });

  it('disconnect fails the running job, releases a waiting poll and ends the session', async () => {
    const { now } = clock();
    const b = new BridgeBroker({ now });
    b.extensionConnect();
    const p = b.submit(job(), 1000);
    const waiting = b.poll(1000);
    void waiting;
    b.disconnect();
    await expect(p).rejects.toMatchObject({ code: 'session-expired' });
    expect(codeOf(() => b.poll(1))).toBe('session-expired');
    expect(b.status().ended).toBe('disconnected');
  });
});
