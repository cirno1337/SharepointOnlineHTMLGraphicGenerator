import type { ConnectionIdentity, ConnectorKind } from './types';

/** Connector priority: Browser Bridge, then CLI for Microsoft 365, then schema import. */
export const CONNECTOR_PRIORITY: readonly ConnectorKind[] = ['browser-bridge', 'm365-cli', 'schema-import'];

export interface ConnectorAvailability {
  kind: ConnectorKind;
  available: boolean;
  identity?: ConnectionIdentity;
}

export interface SwitchPlan {
  /** Connector Studio would use next, or null when nothing is available. */
  next: ConnectorKind | null;
  requiresConfirmation: boolean;
  /** Prompt to show before switching. Empty when no confirmation is needed. */
  prompt: string;
}

/**
 * Picks the best available connector but never silently changes identity: moving from one authenticated connector
 * to another with a different masked identity (or when either identity is unknown) needs explicit confirmation.
 */
export function planConnectorSwitch(current: ConnectionIdentity | null, availability: ConnectorAvailability[]): SwitchPlan {
  const next = CONNECTOR_PRIORITY.map((k) => availability.find((a) => a.kind === k)).find((a) => a?.available);
  if (!next) return { next: null, requiresConfirmation: false, prompt: '' };
  if (!current || current.connector === next.kind) return { next: next.kind, requiresConfirmation: false, prompt: '' };
  const offline = next.kind === 'schema-import';
  if (offline) return { next: next.kind, requiresConfirmation: false, prompt: '' };
  const same = !!current.displayNameMasked && !!next.identity?.displayNameMasked && current.displayNameMasked === next.identity.displayNameMasked;
  if (same) return { next: next.kind, requiresConfirmation: false, prompt: '' };
  const label = next.kind === 'm365-cli' ? 'the Microsoft 365 CLI session' : 'the Edge SharePoint session';
  const from = current.connector === 'browser-bridge' ? 'Browser Bridge' : current.connector === 'm365-cli' ? 'The CLI' : 'The current connector';
  return {
    next: next.kind,
    requiresConfirmation: true,
    prompt: `${from} is unavailable. Continue using ${label} signed in as ${next.identity?.displayNameMasked ?? 'an unknown identity'}?`,
  };
}
