import { describe, expect, it } from 'vitest';
import { listDashboardTemplate, sourceStatus } from '../src/core/data/dashboard';
import { autoLinkable, matchSavedSources, PENDING_OP_MAX_AGE_MS, pendingOpLabel, reconnectSummary, shouldResume, type ListRef } from '../src/core/data/reconnect';
import type { DataSource } from '../src/core/data/types';
import { field, listSchema } from './listLiveFixtures';

/** V08-T01 (D-052): matching saved data sources to the lists of a connected site. */
const schema = listSchema([field('Title', 'text'), field('Status', 'choice', { metadata: { choices: ['Open', 'Done'] } })]);
function src(id: string, listTitle: string, extra: Partial<DataSource['connection']> = {}, live?: DataSource['live']): DataSource {
  return {
    id,
    displayName: listTitle,
    kind: 'sharepoint-list',
    connection: { connector: 'browser-bridge', profileAlias: 'edge session', siteAlias: 'con***/sites/Synthetic', listTitle, ...extra },
    schema,
    fieldSettings: { Title: { include: true }, Status: { include: true } },
    ...(live ? { live } : {}),
    acceptedSuggestionIds: [],
    rejectedSuggestionIds: [],
  };
}
const G1 = '11111111-2222-4333-8444-555555555555';
const G2 = '22222222-2222-4333-8444-555555555555';
const G3 = '33333333-2222-4333-8444-555555555555';
const lists: ListRef[] = [
  { id: G1, title: 'Issues', serverRelativeUrl: '/sites/Synthetic/Lists/Issues' },
  { id: G2, title: 'Tasks', serverRelativeUrl: '/sites/Synthetic/Lists/Tasks' },
  { id: G3, title: 'Tasks', serverRelativeUrl: '/sites/Synthetic/Lists/Tasks2' },
  { id: '44444444-2222-4333-8444-555555555555', title: 'Risks', serverRelativeUrl: '/sites/Synthetic/Lists/RiskRegister' },
];

describe('matchSavedSources (V08-T01)', () => {
  it('matches by the saved list address first (case, trailing slash and encoding ignored)', () => {
    const [m] = matchSavedSources([src('a', 'Renamed title', { listServerRelativeUrl: '/SITES/Synthetic/Lists/Issues/' })], lists);
    expect(m).toMatchObject({ kind: 'matched-path', listId: G1 });
    const [enc] = matchSavedSources([src('a', 'x', { listServerRelativeUrl: '/sites/Synthetic/Lists/Risk%20Register' })], [{ id: G1, title: 'y', serverRelativeUrl: '/sites/Synthetic/Lists/Risk Register' }]);
    expect(enc).toMatchObject({ kind: 'matched-path', listId: G1 });
  });

  it('matches by the full list GUID of a configured List LiveData source, never by the masked id', () => {
    const live = { kind: 'sharepoint-list-livedata' as const, webUrl: 'https://contoso.sharepoint.com/sites/Synthetic', listId: G2.toUpperCase(), acknowledgedExperimental: true };
    expect(matchSavedSources([src('a', 'Other', {}, live)], lists)[0]).toMatchObject({ kind: 'matched-id', listId: G2 });
    expect(matchSavedSources([src('b', 'Other', { listIdMasked: '2222…5555' })], lists)[0]).toMatchObject({ kind: 'missing' });
  });

  it('a unique title is a candidate for one confirmed click; two lists with the title are ambiguous; none is missing', () => {
    const [risk, tasks, gone] = matchSavedSources([src('r', 'Risks'), src('t', 'tasks'), src('g', 'Gone')], lists);
    expect(risk).toMatchObject({ kind: 'matched-title', listId: '44444444-2222-4333-8444-555555555555' });
    expect(tasks?.kind).toBe('ambiguous');
    expect(tasks?.listId).toBeUndefined();
    expect(tasks?.candidates.map((c) => c.id)).toEqual([G2, G3]);
    expect(gone).toMatchObject({ kind: 'missing', candidates: [] });
  });

  it('only address and id matches are linked in the bulk step, deterministically, in project order', () => {
    const sources = [src('t', 'Tasks'), src('i', 'Issues', { listServerRelativeUrl: '/sites/Synthetic/Lists/Issues' }), src('r', 'Risks')];
    const m = matchSavedSources(sources, lists);
    expect(autoLinkable(m).map((x) => x.sourceId)).toEqual(['i']);
    expect(reconnectSummary(m)).toEqual({ auto: 1, title: 1, ambiguous: 1, missing: 0 });
    expect(matchSavedSources(sources, lists)).toEqual(m);
  });
});

describe('pending operation after an Edge pause (V08-T03 core)', () => {
  const op = { op: { kind: 'load-schema' as const, listId: G1 }, at: 1_000 };
  it('resumes once, only on the way back to CONNECTED from a pause, and only while recent', () => {
    expect(shouldResume(op, 'RECONNECTING', 'CONNECTED', 2_000)).toBe(true);
    expect(shouldResume(op, 'PAUSED', 'CONNECTED', 2_000)).toBe(true);
    expect(shouldResume(op, 'CONNECTED', 'CONNECTED', 2_000)).toBe(false);
    expect(shouldResume(op, 'PAUSED', 'RECONNECTING', 2_000)).toBe(false);
    expect(shouldResume(op, 'PAUSED', 'CONNECTED', 1_000 + PENDING_OP_MAX_AGE_MS + 1)).toBe(false);
    expect(shouldResume(null, 'PAUSED', 'CONNECTED', 2_000)).toBe(false);
  });
  it('labels operations in plain words, without ids', () => {
    expect(pendingOpLabel(op.op)).toBe('Load schema');
    expect(pendingOpLabel({ kind: 'read-samples', sourceIds: ['a', 'b'] })).toBe('Read sample rows for 2 data sources');
    expect(pendingOpLabel({ kind: 'read-samples', sourceIds: ['ds-secret9'] })).not.toContain('ds-secret9');
  });
});

describe('source status next step (TP-004, D-052)', () => {
  const s = src('s1', 'Issues');
  const cs = listDashboardTemplate(s);
  it('tells the author what to do next for each connection state', () => {
    const at = (ctx: Parameters<typeof sourceStatus>[2], facts?: Parameters<typeof sourceStatus>[3]) => sourceStatus([s], cs, ctx, facts)[0];
    expect(at({ target: 'editor', previews: {}, connected: [] })).toMatchObject({ connection: 'not-connected', nextStep: 'connect' });
    expect(at({ target: 'editor', previews: {}, connected: [] }, { needsRelink: ['s1'] })).toMatchObject({ connection: 'needs-relink', nextStep: 'relink' });
    expect(at({ target: 'editor', previews: {}, connected: ['s1'] })).toMatchObject({ connection: 'connected', nextStep: 'read-preview' });
    expect(at({ target: 'editor', previews: {}, connected: ['s1'] }, { paused: true })).toMatchObject({ connection: 'paused', nextStep: 'reconnect-code' });
    expect(at({ target: 'editor', previews: { s1: { rows: [], partial: false, at: '' } }, connected: ['s1'] })).toMatchObject({ nextStep: 'none' });
    expect(sourceStatus([s], [], { target: 'editor', previews: {}, connected: [] })[0]?.nextStep).toBe('none');
  });
});
