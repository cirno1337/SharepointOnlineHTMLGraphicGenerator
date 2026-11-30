import type { ExportReadiness } from '../core/exportReadiness';

interface Props {
  readiness: ExportReadiness;
  onExport?: () => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1048576).toFixed(2)} MB`;
}

export function ExportReadinessPanel({ readiness: r, onExport }: Props) {
  const statusClass =
    r.status === 'blocked' ? 'readiness-status readiness-status--blocked' : r.status === 'ready-with-warnings' ? 'readiness-status readiness-status--warn' : 'readiness-status readiness-status--ready';

  return (
    <section aria-labelledby="val-h" className="panel" data-testid="export-readiness-panel">
      <h2 id="val-h">Ready to export?</h2>
      <div role="status" aria-live="polite" data-testid="validation-summary" className={statusClass}>
        <strong>{r.status === 'blocked' ? 'Blocked' : r.status === 'ready-with-warnings' ? 'Ready (with warnings)' : 'Ready'}</strong>: {r.headline}
      </div>

      <dl className="facts" data-testid="readiness-facts">
        <div>
          <dt>Export profile</dt>
          <dd>{r.profileLabel}</dd>
        </div>
        <div>
          <dt>Data modes</dt>
          <dd>{r.dataModesLabel}</dd>
        </div>
        <div>
          <dt>HTML size estimate</dt>
          <dd>
            {formatBytes(r.htmlBytes)} ({r.percentOfLimit}% of 10 MB limit)
          </dd>
        </div>
        <div>
          <dt>External links</dt>
          <dd>
            {r.externalLinkCount} external, {r.sameSiteLinkCount} same-site
          </dd>
        </div>
        <div>
          <dt>Accessibility</dt>
          <dd>
            {r.accessibilityStatus === 'pass'
              ? 'Local structural checks pass (full axe/keyboard audit separate)'
              : `${r.accessibilityIssues.length} local accessibility ${r.accessibilityStatus === 'errors' ? 'issue(s)' : 'warning(s)'}`}
          </dd>
        </div>
        <div>
          <dt>SharePoint compatibility</dt>
          <dd>{r.sharePointCompatibility.summary}</dd>
        </div>
        <div>
          <dt>Experimental features</dt>
          <dd>{r.experimentalFeatures.length > 0 ? r.experimentalFeatures.join('; ') : 'None'}</dd>
        </div>
      </dl>

      <div className="readiness-group" data-testid="readiness-data-at-rest">
        <h3>Data-at-rest summary</h3>
        <dl className="facts">
          <div>
            <dt>Embedded rows</dt>
            <dd>
              <strong>{r.dataAtRest.rowsEmbeddedLabel}</strong>
            </dd>
          </div>
          <div>
            <dt>Configuration values embedded</dt>
            <dd>{r.dataAtRest.configurationValuesDetail}</dd>
          </div>
          <div>
            <dt>Source identifiers embedded</dt>
            <dd>{r.dataAtRest.sourceIdentifiersDetail}</dd>
          </div>
          <div>
            <dt>Runtime data</dt>
            <dd>{r.dataAtRest.runtimeDataNotEmbedded}</dd>
          </div>
        </dl>
      </div>

      {r.sourceStates.length > 0 && (
        <div className="readiness-group" data-testid="readiness-sources">
          <h3>Source states</h3>
          <ul className="readiness-list">
            {r.sourceStates.map((s) => (
              <li key={s.id}>
                <strong>{s.name}</strong> ({s.mode}): {s.detail}
              </li>
            ))}
          </ul>
        </div>
      )}

      {(r.errors.length > 0 || r.warnings.length > 0) && (
        <div className="readiness-group">
          <h3>Errors &amp; warnings</h3>
          <ul>
            {r.errors.map((i, n) => (
              <li key={`e-${n}`} className="error">
                <strong>Error:</strong> {i.message}
              </li>
            ))}
            {r.warnings.map((i, n) => (
              <li key={`w-${n}`} className="warning">
                <strong>Warning:</strong> {i.message}
              </li>
            ))}
          </ul>
        </div>
      )}

      {onExport && (
        <div className="row">
          <button type="button" className="primary" onClick={onExport} disabled={r.errorCount > 0} data-testid="readiness-export-btn">
            Export page (.html)
          </button>
        </div>
      )}
    </section>
  );
}
