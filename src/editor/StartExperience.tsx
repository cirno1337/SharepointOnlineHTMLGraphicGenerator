import { TEMPLATE_CATALOG, type TemplateId } from '../core/templates/catalog';

interface Props {
  open: boolean;
  onToggle: () => void;
  onBlankProject: () => void;
  onSelectTemplate: (id: TemplateId) => void;
  onConnectList: () => void;
  onImportWorkbook: () => void;
  /** v0.8 (D-054): opens the Dashboard Generation Wizard. */
  onCreateDashboard?: () => void;
  liveEnabled: boolean;
  listLiveEnabled: boolean;
}

export function StartExperience({
  open,
  onToggle,
  onBlankProject,
  onSelectTemplate,
  onConnectList,
  onImportWorkbook,
  onCreateDashboard,
  liveEnabled,
  listLiveEnabled,
}: Props) {
  if (!open) return null;
  return (
    <section aria-labelledby="start-h" className="panel start-experience" data-testid="start-experience">
      <div className="start-header">
        <div>
          <h2 id="start-h">
            Start a page <span className="badge badge-experimental">v0.6 Visual Studio preview</span>
          </h2>
          <p className="muted">
            Build self-contained HTML pages for SharePoint Online Site Pages. No automatic tenant connection is ever made; Static Safe (manual or snapshot) is the recommended default.
          </p>
        </div>
        <button type="button" onClick={onToggle} aria-label="Hide start guide">
          Hide start guide
        </button>
      </div>

      <div className="start-actions" role="group" aria-label="Quick start actions">
        <div className="start-card">
          <h3>Blank project</h3>
          <p className="muted">Start from a clean page with one heading and Static Safe defaults.</p>
          <button type="button" className="primary" onClick={onBlankProject}>
            New blank project
          </button>
        </div>

        <div className="start-card">
          <h3>Connect data source</h3>
          <p className="muted">Connect read-only at design time using your own browser session, CLI, schema JSON, or local Excel file.</p>
          <div className="row wrap">
            <button type="button" onClick={onConnectList}>
              Connect SharePoint List
            </button>
            <button type="button" onClick={onImportWorkbook}>
              Import Excel (.xlsx)
            </button>
            {onCreateDashboard && (
              <button type="button" onClick={onCreateDashboard}>
                Create dashboard from data
              </button>
            )}
          </div>
        </div>

        <div className="start-card">
          <h3>Experimental features</h3>
          <p className="muted">
            Live Excel: <span className="badge badge-experimental">{liveEnabled ? 'Experimental ON' : 'Experimental (off by default)'}</span>
            <br />
            Live SharePoint List: <span className="badge badge-experimental">{listLiveEnabled ? 'Experimental ON' : 'Experimental (off by default)'}</span>
          </p>
          <p className="muted">Live modes use undocumented SharePoint host contracts and remain experimental.</p>
        </div>
      </div>

      <div className="start-templates">
        <h3>Start from a template</h3>
        <div className="template-grid" data-testid="template-catalog">
          {TEMPLATE_CATALOG.map((t) => (
            <article key={t.id} className={`template-card${t.featured ? ' template-card--featured' : ''}`}>
              <div className="template-card__head">
                <strong>{t.name}</strong>
                <span className="badge badge-unknown">{t.category}</span>
              </div>
              <p className="muted">{t.description}</p>
              <button type="button" onClick={() => onSelectTemplate(t.id)}>
                Use “{t.name}”
              </button>
            </article>
          ))}
        </div>
      </div>
    </section>
  );
}
