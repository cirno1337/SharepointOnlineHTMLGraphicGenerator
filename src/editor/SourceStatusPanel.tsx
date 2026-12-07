import type { SourceNextStep, SourceStatus } from '../core/data/dashboard';

const CONNECTION = { connected: 'Connected', 'not-connected': 'Not connected', paused: 'Paused by Edge', 'needs-relink': 'List not found: choose the list again' } as const;
const PREVIEW = { loaded: 'Sample loaded', expired: 'Sample expired', none: 'No sample' } as const;
const LIVE = { 'not-configured': 'Not configured', configured: 'Configured', 'acknowledgement-needed': 'Acknowledgement needed' } as const;
/** v0.8 (D-052): plain-language next step; `none` shows nothing. */
export const NEXT_STEP: Record<Exclude<SourceNextStep, 'none'>, string> = {
  connect: 'Connect to the site, load the lists, then use Reconnect saved sources.',
  'reconnect-code': 'Paste the reconnect code into the extension on the SharePoint tab.',
  relink: 'Choose which list this source uses (Reconnect saved sources).',
  'read-preview': 'Read a preview to show the page components that use this source.',
  'confirm-snapshot': 'Confirm the snapshot for the components in Snapshot mode.',
};
const ACTION: Partial<Record<SourceNextStep, string>> = { 'read-preview': 'Go to preview', 'confirm-snapshot': 'Go to data modes' };

/**
 * Data source status at a glance: one card per source with text labels (never colour alone), counts only, and the
 * problems that block an export. Nothing here reads data; the optional action only opens the matching step.
 */
export function SourceStatusPanel({ statuses, onNextStep }: { statuses: SourceStatus[]; onNextStep?: (sourceId: string, step: SourceNextStep) => void }) {
  if (statuses.length === 0) return null;
  return (
    <section aria-labelledby="source-status-h" data-testid="source-status">
      <h3 id="source-status-h">Data source status</h3>
      <ul className="source-status">
        {statuses.map((s) => (
          <li key={s.id} className={`source-status__item${s.problems.length ? ' source-status__item--attention' : ''}`} data-connection={s.connection}>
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
                {`; regional settings ${s.regional === 'set' ? 'set' : 'not set'}`}
              </dd>
              <dt>Components</dt>
              <dd>
                {s.components.live} live, {s.components.snapshot} snapshot, {s.components.preview} design preview
              </dd>
            </dl>
            {s.nextStep !== 'none' && (
              <p className="source-status__next" data-testid={`next-step-${s.id}`}>
                <strong>Next step:</strong> {NEXT_STEP[s.nextStep]}{' '}
                {onNextStep && ACTION[s.nextStep] && (
                  <button type="button" onClick={() => onNextStep(s.id, s.nextStep)} aria-label={`${ACTION[s.nextStep]} for ${s.name}`}>
                    {ACTION[s.nextStep]}
                  </button>
                )}
              </p>
            )}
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
