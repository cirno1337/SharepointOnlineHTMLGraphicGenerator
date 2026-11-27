import { describe, expect, it } from 'vitest';
import { createPairing } from '../src/core/bridge/protocol';
import { CompanionCliRunner } from '../src/core/connectors/cli/companionClient';
import { classifyCliFailure } from '../src/core/connectors/cli/operations';
import { createSchemaFile, parseSchemaFile, serializeSchemaFile } from '../src/core/data/schemaFile';
import { createDataSource } from '../src/core/data/source';
import { mapNativeType, normalizeItems, normalizeListSchema, NativeListSchemaSchema } from '../src/core/sharepoint/native';
import { fixtureNativeSchema } from './dataFixtures';

const schemaText = (title?: string) => {
  const s = normalizeListSchema(fixtureNativeSchema(), { now: () => 'x' });
  const ds = createDataSource({ id: 'a', schema: s, connector: 'schema-import', profileAlias: 'p', siteAlias: 'Projects', listTitle: title ?? 'Issues' });
  return serializeSchemaFile(createSchemaFile(ds, { now: () => 'x' }));
};

describe('audit regressions (data foundation)', () => {
  it('a benign title containing "on... = x(" is not mistaken for an event handler, a real handler still is', () => {
    expect(parseSchemaFile(schemaText('Condition = f(x) review')).ok).toBe(true);
    expect(parseSchemaFile(schemaText('Region = Asia(EMEA)')).ok).toBe(true);
    expect(parseSchemaFile(schemaText('<img src=x onerror=alert(1)>')).ok).toBe(false);
    expect(parseSchemaFile(schemaText('<a href="#" onclick = "x()">')).ok).toBe(false);
  });
  it('flattens HTML in any long-text value, not only in columns flagged as rich text', () => {
    const s = normalizeListSchema(NativeListSchemaSchema.parse({ list: { Id: 'x', Title: 'T' }, fields: [{ InternalName: 'Notes', Title: 'Notes', TypeAsString: 'Note', RichText: false }] }), { now: () => 'x' });
    const { records } = normalizeItems([{ Notes: '<div onclick="x()">Hi <b>there</b></div><script>alert(1)</script>' }, { Notes: 'a < b and c > d' }], s, ['Notes'], 5);
    expect(records[0]!.values.Notes).not.toMatch(/[<>]|onclick/);
    expect(String(records[0]!.values.Notes)).toContain('Hi there');
    expect(records[1]!.values.Notes).toBe('a < b and c > d'); // plain text with comparison signs stays as is
  });
  it('warns that dates are shown in UTC without the site time zone', () => {
    expect(mapNativeType({ InternalName: 'D', Title: 'D', TypeAsString: 'DateTime', DisplayFormat: 0 }).warnings.map((w) => w.code)).toContain('date-timezone');
    expect(mapNativeType({ InternalName: 'D', Title: 'D', TypeAsString: 'DateTime', DisplayFormat: 1 }).warnings.map((w) => w.code)).toContain('date-timezone');
  });
  it('maps Integer to a number (not an auto counter) and keeps Counter as counter', () => {
    expect(mapNativeType({ InternalName: 'I', Title: 'I', TypeAsString: 'Integer' })).toMatchObject({ type: 'number', metadata: { decimals: 0 } });
    expect(mapNativeType({ InternalName: 'C', Title: 'C', TypeAsString: 'Counter' }).type).toBe('counter');
  });
  it('classifies the Windows unsupported-character refusal as invalid input, not as an unknown failure', () => {
    expect(classifyCliFailure({ exitCode: 2, stdout: '', stderr: 'unsupported characters in an argument on Windows' })).toBe('invalid-input');
  });
  it('tells the user how to recover from a replayed or expired pairing', async () => {
    const ch = createPairing({ host: 'contoso.sharepoint.com', origin: 'http://localhost:5173', allowedOperations: ['schema'] });
    const reply = (reason: string) => (() => Promise.resolve(new Response(JSON.stringify({ ok: false, reason }), { status: 409 }))) as unknown as typeof fetch;
    for (const [reason, hint] of [['replay', 'restart the companion'], ['expired-pairing', 'restart the companion']] as const) {
      const r = new CompanionCliRunner({ port: 4000, code: { pairingId: ch.pairingId, nonce: ch.nonce }, host: ch.host, origin: ch.origin, fetchImpl: reply(reason) });
      await expect(r.execute({ type: 'status' }, { timeoutMs: 1, maxOutputBytes: 1 })).rejects.toThrow(new RegExp(hint));
    }
  });
});
