import type { DataSource } from './types';

/**
 * v0.8 Phase 1 (D-052): which saved data sources can be linked again to the lists of a freshly connected site.
 * Pure and deterministic. Matching uses only what the project already stores: the list's server-relative path, the
 * full list GUID of a configured List LiveData source, and the list title. Never the masked id (it cannot identify a
 * list). A title alone links a source only when exactly one list on the site has that title, and even then the editor
 * asks for one click per source; two or more lists with the title are ambiguous and are never chosen automatically.
 */
export interface ListRef {
  id: string;
  title: string;
  serverRelativeUrl?: string;
  hidden?: boolean;
}

export type SourceMatchKind = 'matched-path' | 'matched-id' | 'matched-title' | 'ambiguous' | 'missing';

export interface SourceMatch {
  sourceId: string;
  displayName: string;
  kind: SourceMatchKind;
  /** The list to link to (matched kinds only). */
  listId?: string;
  /** Lists with the saved title (ambiguous: two or more, the author chooses). */
  candidates: ListRef[];
}

const GUID = /^\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?$/i;

function guidOf(s: string | undefined): string | null {
  const m = s ? GUID.exec(s.trim()) : null;
  return m ? (m[1] as string).toLowerCase() : null;
}

function samePath(a: string | undefined, b: string | undefined): boolean {
  if (!a || !b) return false;
  const norm = (s: string) => {
    let v = s.trim();
    try {
      v = decodeURIComponent(v);
    } catch {
      // keep the raw form
    }
    return v.replace(/\/+$/, '').toLowerCase();
  };
  return norm(a) === norm(b);
}

export function matchSavedSource(source: DataSource, lists: readonly ListRef[]): SourceMatch {
  const base = { sourceId: source.id, displayName: source.displayName };
  const byPath = lists.find((l) => samePath(source.connection.listServerRelativeUrl, l.serverRelativeUrl));
  if (byPath) return { ...base, kind: 'matched-path', listId: byPath.id, candidates: [byPath] };
  const liveId = guidOf(source.live?.listId);
  const byId = liveId ? lists.find((l) => guidOf(l.id) === liveId) : undefined;
  if (byId) return { ...base, kind: 'matched-id', listId: byId.id, candidates: [byId] };
  const title = source.connection.listTitle.trim().toLowerCase();
  const byTitle = title ? lists.filter((l) => l.title.trim().toLowerCase() === title) : [];
  if (byTitle.length === 1) return { ...base, kind: 'matched-title', listId: (byTitle[0] as ListRef).id, candidates: byTitle };
  if (byTitle.length > 1) return { ...base, kind: 'ambiguous', candidates: byTitle };
  return { ...base, kind: 'missing', candidates: [] };
}

/** One match per saved source, in the project's order. */
export function matchSavedSources(sources: readonly DataSource[], lists: readonly ListRef[]): SourceMatch[] {
  return sources.map((s) => matchSavedSource(s, lists));
}

/** Matches that can be linked in one bulk step (by path or by the configured list GUID). */
export function autoLinkable(matches: readonly SourceMatch[]): SourceMatch[] {
  return matches.filter((m) => (m.kind === 'matched-path' || m.kind === 'matched-id') && m.listId);
}

export interface ReconnectSummary {
  auto: number;
  title: number;
  ambiguous: number;
  missing: number;
}

export function reconnectSummary(matches: readonly SourceMatch[]): ReconnectSummary {
  const n = (k: SourceMatchKind[]) => matches.filter((m) => k.includes(m.kind)).length;
  return { auto: n(['matched-path', 'matched-id']), title: n(['matched-title']), ambiguous: n(['ambiguous']), missing: n(['missing']) };
}

/** A read that failed because Edge paused the extension worker; re-run once after the reconnect (memory only). */
export type PendingOp = { kind: 'load-lists' } | { kind: 'load-schema'; listId: string } | { kind: 'read-samples'; sourceIds: string[] } | { kind: 'site-links' } | { kind: 'regional'; sourceId: string };

/** A pending operation older than this is dropped instead of resumed. */
export const PENDING_OP_MAX_AGE_MS = 10 * 60_000;

export function pendingOpLabel(op: PendingOp): string {
  switch (op.kind) {
    case 'load-lists':
      return 'Load lists';
    case 'load-schema':
      return 'Load schema';
    case 'read-samples':
      return op.sourceIds.length === 1 ? 'Read sample rows' : `Read sample rows for ${op.sourceIds.length} data sources`;
    case 'site-links':
      return 'Find page links on this site';
    case 'regional':
      return 'Read regional settings';
  }
}

/** Resume only a recent operation, and only on the transition back to CONNECTED from a pause. */
export function shouldResume(pending: { op: PendingOp; at: number } | null, prevState: string, nextState: string, nowMs: number): boolean {
  return !!pending && nextState === 'CONNECTED' && (prevState === 'PAUSED' || prevState === 'RECONNECTING') && nowMs - pending.at <= PENDING_OP_MAX_AGE_MS;
}
