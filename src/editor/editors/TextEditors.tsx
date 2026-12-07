import { isSafeHref, linkKind, type Component } from '../../core/project';
import { CalloutExtras } from '../VisualEditors';
import { SITE_LINKS_LIST_ID } from '../siteLinkList';
import type { OnChange } from './types';

type Heading = Extract<Component, { type: 'heading' }>;
type Text = Extract<Component, { type: 'text' }>;
type Callout = Extract<Component, { type: 'callout' }>;
type Link = Extract<Component, { type: 'link' }>;

export function HeadingEditor({ c, onChange }: { c: Heading; onChange: OnChange }) {
  return (
    <>
      <label className="field">
        Text
        <input value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
      </label>
      <label className="field">
        Level
        <select value={c.level} onChange={(e) => onChange({ ...c, level: Number(e.target.value) as 1 | 2 | 3 })}>
          <option value={1}>Heading 1</option>
          <option value={2}>Heading 2</option>
          <option value={3}>Heading 3</option>
        </select>
      </label>
    </>
  );
}

export function TextEditor({ c, onChange }: { c: Text; onChange: OnChange }) {
  return (
    <label className="field">
      Text
      <textarea rows={4} value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
    </label>
  );
}

export function CalloutEditor({ c, onChange }: { c: Callout; onChange: OnChange }) {
  return (
    <>
      <label className="field">
        Tone
        <select value={c.tone} onChange={(e) => onChange({ ...c, tone: e.target.value as typeof c.tone })}>
          <option value="info">Info</option>
          <option value="warning">Warning</option>
          <option value="success">Success</option>
          <option value="error">Error</option>
          <option value="neutral">Neutral</option>
        </select>
      </label>
      <label className="field">
        Text
        <textarea rows={3} value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
      </label>
      <CalloutExtras c={c} onChange={onChange} />
    </>
  );
}

export function LinkEditor({ c, onChange }: { c: Link; onChange: OnChange }) {
  return (
    <>
      <label className="field">
        Link text
        <input value={c.text} onChange={(e) => onChange({ ...c, text: e.target.value })} />
      </label>
      <label className="field">
        Target (root-relative path like /sites/… or an https:// URL)
        <input value={c.href} list={SITE_LINKS_LIST_ID} aria-invalid={!isSafeHref(c.href)} aria-describedby="href-help" onChange={(e) => onChange({ ...c, href: e.target.value })} />
      </label>
      <p id="href-help" className={isSafeHref(c.href) ? 'muted' : 'error'} role={isSafeHref(c.href) ? undefined : 'alert'}>
        {isSafeHref(c.href)
          ? linkKind(c.href) === 'external'
            ? 'External link. The destination domain must be in the site’s HTML Field Security allow list.'
            : 'Same-site link. Replace any REPLACE-WITH-… placeholder with a real path before a tenant test.'
          : 'Not a valid target. Only root-relative paths and https:// URLs are exported; the link will render as plain text.'}
      </p>
    </>
  );
}

export function StampEditor() {
  return (
    <p className="muted">Renders the export timestamp and Studio build identifier. Values are filled in at export time; the preview shows a placeholder.</p>
  );
}
