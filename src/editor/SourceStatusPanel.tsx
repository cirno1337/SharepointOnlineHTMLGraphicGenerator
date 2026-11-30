import type { SourceStatus } from '../core/data/dashboard';

const CONNECTION = { connected: 'Connected', 'not-connected': 'Not connected' } as const;
const PREVIEW = { loaded: 'Sample loaded', expired: 'Sample expired', none: 'No sample' } as const;
const LIVE = { 'not-configured': 'Not configured', configured: 'Configured', 'acknowledgement-needed': 'Acknowledgement needed' } as const;

/**
 * Data source status at a glance: one card per source with text labels (never colour alone), counts only, and the
 * problems that block an export. Nothing here reads data.
 */
export function SourceStatusPanel({ statuses }: { statuses: SourceStatus[] }) {
  if (statuses.length === 0) return null;
  return (
    <section aria-labelledby="source-status-h" data-testid="source-status">
      <h3 id="source-status-h">Data source status</h3>
      <ul className="source-status">
        {statuses.map((s) => (
          <li key={s.id} className={`source-status__item${s.problems.length ? ' source-status__item--attention' : ''}`}>
            <strong>{s.name}</strong>
            <dl>
              <dt>Schema</dt>
              <dd>{s.schema}</dd>
              <dt>Connection</dt>
              <dd>{CONNECTION[s.connection]}</dd>
              <dt>Preview</dt>
              <dd>
                {PREVIEW[s.preview]}
                {s.preview === 'loaded' ? ` (${s.previewRows} row${s.previewRows === 1 ? '' : 's'}, memory only)` : ''}
              </dd>
              <dt>List LiveData</dt>
              <dd>
                {LIVE[s.live]}
                {s.live !== 'not-configured' ? `; regional profile ${s.regional === 'set' ? 'set' : 'not set'}` : ''}
              </dd>
              <dt>Components</dt>
              <dd>
                {s.components.live} live, {s.components.snapshot} snapshot, {s.components.preview} design preview
              </dd>
            </dl>
            {s.problems.length > 0 ? (
              <ul aria-label={`Needs attention: ${s.name}`}>
                {s.problems.map((p) => (
                  <li key={p}>Needs attention: {p}</li>
                ))}
              </ul>
            ) : (
              <p className="muted">Ready: nothing blocks an export from this source.</p>
            )}
          </li>
        ))}
      </ul>
    </section>
  );
}
