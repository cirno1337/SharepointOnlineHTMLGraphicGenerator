import { EDITOR_ID_RE } from '../core/export/render';

/**
 * Click-to-select in the editor preview (v0.7, D-047). Editor-only: nothing here is ever part of an export.
 *
 * The preview iframe is sandboxed with `allow-scripts` and never `allow-same-origin`, so the parent cannot reach its
 * DOM. A small injected script reports clicks on `[data-sphs-editor-id]` blocks with `postMessage`; the parent accepts a
 * message only from that iframe's window, with the per-mount nonce, for an id that exists in the project.
 */

export const SELECT_MESSAGE_KIND = 'sphs-select';
export const NONCE_RE = /^[a-f0-9]{32}$/;

export function newNonce(): string {
  const b = new Uint8Array(16);
  crypto.getRandomValues(b);
  return [...b].map((x) => x.toString(16).padStart(2, '0')).join('');
}

/**
 * The injected script. A pointer click on a link never navigates and on a `<summary>` never toggles while selecting;
 * keyboard activation (Enter/Space, `detail === 0`) keeps native behaviour so the accordion stays testable with the
 * keyboard. Form controls (LiveData search, sort, pagination) keep working and still select their block. The parent
 * tells the frame which block is selected (`sphs-highlight`, same nonce, only from the parent window) so the outline
 * changes without reloading the frame; scrolling moves only the frame's own document (never `scrollIntoView`, which
 * would also scroll the editor page). Reads nothing else, stores nothing, makes no request.
 */
export function selectionScript(nonce: string): string {
  if (!NONCE_RE.test(nonce)) return '';
  return (
    '<style data-sphs-editor-only="1">[data-sphs-selected]{outline:3px solid var(--accent);outline-offset:3px}</style>\n' +
    '<script data-sphs-editor-only="1">(function(){' +
    `var N=${JSON.stringify(nonce)};` +
    "document.addEventListener('click',function(e){" +
    'var t=e.target;if(!t||!t.closest)return;' +
    "var b=t.closest('[data-sphs-editor-id]');if(!b)return;" +
    "if(e.detail>0&&!t.closest('input,select,textarea,button,label')&&t.closest('a[href],summary'))e.preventDefault();" +
    "parent.postMessage({kind:'sphs-select',nonce:N,id:b.getAttribute('data-sphs-editor-id')},'*');" +
    '},true);' +
    "window.addEventListener('message',function(e){" +
    'if(e.source!==parent)return;var d=e.data;' +
    "if(!d||d.kind!=='sphs-highlight'||d.nonce!==N)return;" +
    "var o=document.querySelectorAll('[data-sphs-selected]');for(var i=0;i<o.length;i++)o[i].removeAttribute('data-sphs-selected');" +
    "if(typeof d.id!=='string'||!/^[A-Za-z0-9_-]{1,64}$/.test(d.id))return;" +
    "var el=document.querySelector('[data-sphs-editor-id=\"'+d.id+'\"]');" +
    "if(el){el.setAttribute('data-sphs-selected','1');" +
    "if(d.scroll){var r=el.getBoundingClientRect();if(r.top<0||r.bottom>window.innerHeight)window.scrollTo(0,Math.max(0,window.scrollY+r.top-16));}}" +
    '});})();</script>'
  );
}

/** Message the parent posts to the frame to outline the selected block. */
export function highlightMessage(nonce: string, id: string | null | undefined, scroll: boolean): { kind: 'sphs-highlight'; nonce: string; id: string | null; scroll: boolean } {
  return { kind: 'sphs-highlight', nonce, id: id && EDITOR_ID_RE.test(id) ? id : null, scroll };
}

/** Inserts editor-only head parts right after `<head>` (before Studio's meta CSP, like the MOCK LiveData script). */
export function injectEditorHead(html: string, parts: readonly string[]): string {
  const extra = parts.filter(Boolean).join('\n');
  return extra ? html.replace('<head>', () => `<head>\n${extra}`) : html;
}

/** Validates a message event from the preview; returns the selected id or null. */
export function selectedIdFromMessage(e: Pick<MessageEvent, 'source' | 'data'>, frame: Window | null | undefined, nonce: string, knownIds: ReadonlySet<string>): string | null {
  if (!frame || e.source !== frame) return null;
  const d: unknown = e.data;
  if (!d || typeof d !== 'object') return null;
  const m = d as Record<string, unknown>;
  if (m.kind !== SELECT_MESSAGE_KIND || m.nonce !== nonce || typeof m.id !== 'string') return null;
  return EDITOR_ID_RE.test(m.id) && knownIds.has(m.id) ? m.id : null;
}
