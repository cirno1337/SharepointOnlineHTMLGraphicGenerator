import type { NativeSharePointListSchema } from '../sharepoint/native';
import { parseSharePointTarget, type SharePointTarget } from '../sharepoint/url';
import { parseSchemaFile, type SchemaFile } from '../data/schemaFile';
import {
  ConnectorError,
  type ConnectorProbeResult,
  type NativeSharePointPreview,
  type SharePointConnection,
  type SharePointDiscoveryConnector,
  type SharePointListSummary,
} from './types';

/**
 * Offline connector: it can only read a previously exported `.sphs-schema.json`. It has no identity, no network
 * and no items: previewing rows is an unsupported operation by design.
 */
export class SchemaImportConnector implements SharePointDiscoveryConnector {
  readonly kind = 'schema-import' as const;
  readonly securityMode = 'offline-import' as const;
  private file: SchemaFile | null = null;

  /** Parses and validates untrusted file text; returns the file or throws a user-facing ConnectorError. */
  load(text: string): { file: SchemaFile; warnings: string[] } {
    const r = parseSchemaFile(text);
    if (!r.ok) throw new ConnectorError('invalid-input', r.error);
    this.file = r.file;
    return { file: r.file, warnings: r.warnings };
  }

  probe(): Promise<ConnectorProbeResult> {
    return Promise.resolve({ available: true, identity: { connector: 'schema-import', authenticated: false, permissionMode: 'offline' } });
  }

  connect(): Promise<SharePointConnection> {
    return Promise.resolve({ connector: 'schema-import', identity: { connector: 'schema-import', authenticated: false, permissionMode: 'offline' } });
  }

  resolveUrl(input: string): Promise<SharePointTarget> {
    const r = parseSharePointTarget(input);
    return r.ok ? Promise.resolve(r.target) : Promise.reject(new ConnectorError('invalid-input', r.message));
  }

  listLists(): Promise<SharePointListSummary[]> {
    if (!this.file) return Promise.resolve([]);
    return Promise.resolve([{ id: this.file.schema.id, title: this.file.listTitle, hidden: false }]);
  }

  getListSchema(): Promise<NativeSharePointListSchema> {
    return Promise.reject(new ConnectorError('unsupported-operation', 'A schema file is already normalized; use load() instead of reading a native schema.'));
  }

  previewItems(): Promise<NativeSharePointPreview> {
    return Promise.reject(new ConnectorError('unsupported-operation', 'A schema file contains no sample rows.'));
  }

  disconnect(): Promise<void> {
    this.file = null;
    return Promise.resolve();
  }
}
