import { useState } from 'react';
import { injectMockScript } from '../core/livedata/mock';

interface Props {
  html: string;
  /** Interactive Safe pages need scripts; they get `allow-scripts` only (never same-origin) plus mock host data. */
  interactive?: boolean;
  /** `<script>` defining window.__LD_RESULTS__ for the MOCK LiveData preview. Never part of an export. */
  mockScript?: string | null;
  /** Canvas Focus: the preview takes the full width and more height. */
  focus?: boolean;
}

const VIEWPORTS = [
  { id: 'fit', label: 'Fit', width: '100%' },
  { id: '320', label: '320 px', width: '320px' },
  { id: '768', label: '768 px', width: '768px' },
  { id: '1024', label: '1024 px', width: '1024px' },
  { id: '1440', label: '1440 px', width: '1440px' },
] as const;

/** Renders the real export output in a sandboxed iframe (no same-origin; scripts only for Interactive Safe). */
export function Preview({ html, interactive = false, mockScript = null, focus = false }: Props) {
  const [viewport, setViewport] = useState<(typeof VIEWPORTS)[number]['id']>('fit');
  const doc = interactive && mockScript ? injectMockScript(html, mockScript) : html;
  const width = VIEWPORTS.find((v) => v.id === viewport)?.width ?? '100%';
  return (
    <section aria-labelledby="preview-h" className={`panel preview${focus ? ' preview--focus' : ''}`}>
      <div className="preview-header">
        <h2 id="preview-h">Preview</h2>
        <div role="group" aria-label="Preview width" className="row wrap">
          {VIEWPORTS.map((v) => (
            <button key={v.id} type="button" aria-pressed={viewport === v.id} onClick={() => setViewport(v.id)}>
              {v.label}
            </button>
          ))}
        </div>
      </div>
      {interactive && (
        <p className="banner ok" data-testid="mock-banner">
          <strong>Mock LiveData preview based on an observed SharePoint payload.</strong> Not connected to SharePoint: the values below come from sanitized fixture data or a workbook you imported locally, shaped like the trimmed data seen in one tenant (LD-09). No network requests are made.
        </p>
      )}
      <div className="preview-frame-wrap">
        <iframe title="Exported page preview" sandbox={interactive ? 'allow-scripts' : ''} srcDoc={doc} style={viewport === 'fit' ? undefined : { width, maxWidth: '100%' }} />
      </div>
    </section>
  );
}
