import { describe, expect, it } from 'vitest';
import { DiagnosticsLog, formatDiagnostics, newCorrelationId } from '../src/core/data/diagnostics';

describe('sanitized discovery diagnostics', () => {
  it('records operation, connector, duration, outcome, masked host and list, counts and a correlation id only', () => {
    const log = new DiagnosticsLog();
    const e = log.record({ operation: 'get-schema', connector: 'm365-cli', durationMs: 123.6, outcome: 'ok', host: 'contoso.sharepoint.com', listId: '11111111-2222-4333-8444-555555555555', fieldCount: 28, at: '2026-11-27T00:00:00.000Z', correlationId: 'sphs-abc' });
    expect(e).toEqual({ correlationId: 'sphs-abc', at: '2026-11-27T00:00:00.000Z', operation: 'get-schema', connector: 'm365-cli', durationMs: 124, outcome: 'ok', hostMasked: 'con***.sharepoint.com', listMasked: expect.stringMatching(/^ref-[0-9a-f]{8}$/) as string, fieldCount: 28 });
    const text = formatDiagnostics(log.events);
    expect(text).not.toContain('contoso.sharepoint');
    expect(text).not.toContain('11111111');
  });
  it('has no field that can carry a name, address, token, header, value or response body', () => {
    const log = new DiagnosticsLog();
    const ev = log.record({ operation: 'preview', connector: 'm365-cli', durationMs: 5, outcome: 'access-denied', host: 'contoso.sharepoint.com', rowCount: 25 });
    expect(Object.keys(ev).sort()).toEqual(['at', 'connector', 'correlationId', 'durationMs', 'hostMasked', 'operation', 'outcome', 'rowCount']);
  });
  it('scrubs anything shaped like an e-mail, URL or token even if it were injected', () => {
    const text = formatDiagnostics([{ correlationId: 'alice@example.com', at: 'https://contoso.sharepoint.com/x', operation: 'probe', connector: 'm365-cli', durationMs: 1, outcome: 'ok', hostMasked: 'eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.abc' }]);
    for (const leak of ['alice', 'example.com', 'contoso', 'eyJ']) expect(text).not.toContain(leak);
  });
  it('is bounded and can be cleared; correlation ids are random', () => {
    const log = new DiagnosticsLog();
    for (let i = 0; i < 300; i++) log.record({ operation: 'probe', connector: 'schema-import', durationMs: 1, outcome: 'ok' });
    expect(log.events.length).toBe(200);
    log.clear();
    expect(log.events.length).toBe(0);
    expect(newCorrelationId()).not.toBe(newCorrelationId());
    expect(newCorrelationId()).toMatch(/^sphs-[0-9a-f]{12}$/);
  });
});
