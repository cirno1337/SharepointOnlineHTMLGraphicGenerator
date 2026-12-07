import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { injectMockScript } from '../core/livedata/mock';
import { highlightMessage, injectEditorHead, newNonce, selectedIdFromMessage, selectionScript } from './previewSelection';

interface Props {
  html: string;
  /** Interactive Safe pages need scripts; they get `allow-scripts` only (never same-origin) plus mock host data. */
  interactive?: boolean;
  /** `<script>` defining window.__LD_RESULTS__ for the MOCK LiveData preview. Never part of an export. */
  mockScript?: string | null;
  /** Canvas Focus: the preview takes the full width and more height. */
  focus?: boolean;
  /** Click-to-select (v0.7): the selected component is outlined; a click on a block reports its id. */
  selectedId?: string | null;
  onSelect?: (id: string) => void;
  /** Ids a click may select (anything else from the frame is ignored). */
  knownIds?: ReadonlySet<string>;
}

const VIEWPORTS = [
  { id: 'fit', label: 'Fit', width: '100%' },
  { id: '320', label: '320 px', width: '320px' },
  { id: '768', label: '768 px', width: '768px' },
  { id: '1024', label: '1024 px', width: '1024px' },
  { id: '1440', label: '1440 px', width: '1440px' },
] as const;

const NO_IDS: ReadonlySet<string> = new Set();

/**
 * Renders the editor version of the page in a sandboxed iframe. Never `allow-same-origin`. Scripts run only for the
 * Interactive Safe MOCK preview and, when click-to-select is on, the editor-only selection script (D-047).
 */
export function Preview({ html, interactive = false, mockScript = null, focus = false, selectedId = null, onSelect, knownIds = NO_IDS }: Props) {
  const [viewport, setViewport] = useState<(typeof VIEWPORTS)[number]['id']>('fit');
  const [nonce] = useState(newNonce);
  const frame = useRef<HTMLIFrameElement>(null);
  const selectable = typeof onSelect === 'function';

  const doc = useMemo(() => {
    const base = interactive && mockScript ? injectMockScript(html, mockScript) : html;
    return selectable ? injectEditorHead(base, [selectionScript(nonce)]) : base;
  }, [html, interactive, mockScript, selectable, nonce]);

  const latest = useRef({ onSelect, knownIds, selectedId });
  useEffect(() => {
    latest.current = { onSelect, knownIds, selectedId };
  });
  // the frame reports a click; that selection needs no scrolling (the block is already under the pointer)
  const fromFrame = useRef<string | null>(null);
  const highlight = useCallback(
    (scroll: boolean) => frame.current?.contentWindow?.postMessage(highlightMessage(nonce, latest.current.selectedId, scroll), '*'),
    [nonce],
  );
  useEffect(() => {
    if (!selectable) return;
    const scroll = fromFrame.current !== selectedId;
    fromFrame.current = null;
    frame.current?.contentWindow?.postMessage(highlightMessage(nonce, selectedId, scroll), '*');
  }, [selectable, selectedId, nonce]);
  useEffect(() => {
    if (!selectable) return;
    const onMessage = (e: MessageEvent) => {
      const id = selectedIdFromMessage(e, frame.current?.contentWindow, nonce, latest.current.knownIds);
      if (id) {
        fromFrame.current = id;
        latest.current.onSelect?.(id);
      }
    };
    window.addEventListener('message', onMessage);
    return () => window.removeEventListener('message', onMessage);
  }, [selectable, nonce]);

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
      {selectable && (
        <p className="muted preview-hint" data-testid="preview-select-hint">
          Click a block in the preview to select it. Links do not open while selecting.
        </p>
      )}
      {interactive && (
        <p className="banner ok" data-testid="mock-banner">
          <strong>Mock LiveData preview based on an observed SharePoint payload.</strong> Not connected to SharePoint: the values below come from sanitized fixture data or a workbook you imported locally, shaped like the trimmed data seen in one tenant (LD-09). No network requests are made.
        </p>
      )}
      <div className="preview-frame-wrap">
        <iframe ref={frame} onLoad={selectable ? () => highlight(false) : undefined} title="Exported page preview" sandbox={interactive || selectable ? 'allow-scripts' : ''} srcDoc={doc} style={viewport === 'fit' ? undefined : { width, maxWidth: '100%' }} />
      </div>
    </section>
  );
}
