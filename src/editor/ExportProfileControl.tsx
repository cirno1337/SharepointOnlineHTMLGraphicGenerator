import type { ExportProfile } from '../core/project';

/**
 * Export profile choice for builds where only EXPERIMENTAL List LiveData is enabled (the Live Excel panel, which
 * otherwise carries this choice, is not shown). Static Safe stays the default; Interactive Safe is an explicit choice.
 */
export function ExportProfileControl({ profile, onChange }: { profile: ExportProfile; onChange: (p: ExportProfile) => void }) {
  return (
    <section className="panel" aria-labelledby="export-profile-h" data-testid="export-profile-control">
      <h2 id="export-profile-h">Export profile</h2>
      <fieldset>
        <legend>How the exported page runs</legend>
        <label>
          <input type="radio" name="export-profile" checked={profile === 'static-safe'} onChange={() => onChange('static-safe')} /> Static Safe (recommended: no script; Snapshot and static components)
        </label>
        <label>
          <input type="radio" name="export-profile" checked={profile === 'interactive-safe'} onChange={() => onChange('interactive-safe')} /> Interactive Safe (experimental: inline runtime for Live SharePoint List; 0 rows embedded at rest)
        </label>
      </fieldset>
    </section>
  );
}
