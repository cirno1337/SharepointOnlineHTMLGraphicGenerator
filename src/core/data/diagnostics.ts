import { maskId } from '../sharepoint/mask';
import { maskHost } from '../sharepoint/url';
import type { ConnectorErrorCode, ConnectorKind } from '../connectors/types';

/**
 * Sanitized diagnostics for discovery. An event holds only the operation type, connector kind, duration, an outcome
 * category, a masked host, a masked list id, counts and a Studio-generated correlation id. It has no field for a
 * name, address, token, header, item value or response body, so none can leak into a copied report.
 */
export type DiagnosticOperation = 'parse-url' | 'probe' | 'connect' | 'list-lists' | 'get-schema' | 'get-regional-settings' | 'list-site-pages' | 'preview' | 'import-schema';

export interface DiagnosticEvent {
  correlationId: string;
  at: string;
  operation: DiagnosticOperation;
  connector: ConnectorKind;
  durationMs: number;
  outcome: 'ok' | ConnectorErrorCode;
  hostMasked?: string;
  listMasked?: string;
  fieldCount?: number;
  rowCount?: number;
}

export function newCorrelationId(): string {
  const a = new Uint8Array(6);
  crypto.getRandomValues(a);
  return `sphs-${[...a].map((b) => b.toString(16).padStart(2, '0')).join('')}`;
}

const MAX_EVENTS = 200;

export class DiagnosticsLog {
  private items: DiagnosticEvent[] = [];

  get events(): readonly DiagnosticEvent[] {
    return this.items;
  }

  record(e: Omit<DiagnosticEvent, 'correlationId' | 'at' | 'hostMasked' | 'listMasked'> & { host?: string; listId?: string; correlationId?: string; at?: string }): DiagnosticEvent {
    const ev: DiagnosticEvent = {
      correlationId: e.correlationId ?? newCorrelationId(),
      at: e.at ?? new Date().toISOString(),
      operation: e.operation,
      connector: e.connector,
      durationMs: Math.max(0, Math.round(e.durationMs)),
      outcome: e.outcome,
      ...(e.host ? { hostMasked: maskHost(e.host) } : {}),
      ...(e.listId ? { listMasked: maskId(e.listId) } : {}),
      ...(e.fieldCount !== undefined ? { fieldCount: e.fieldCount } : {}),
      ...(e.rowCount !== undefined ? { rowCount: e.rowCount } : {}),
    };
    this.items = [...this.items, ev].slice(-MAX_EVENTS);
    return ev;
  }

  clear(): void {
    this.items = [];
  }
}

/** Text shown in the preview and copied. A final scrub removes anything shaped like an address, URL or token. */
export function formatDiagnostics(events: readonly DiagnosticEvent[]): string {
  const text = JSON.stringify({ kind: 'sphs-discovery-diagnostics', version: 1, events }, null, 2);
  return text
    .replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '[removed]')
    .replace(/https?:\/\/[^\s"]+/gi, '[removed]')
    .replace(/eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]*/g, '[removed]');
}
