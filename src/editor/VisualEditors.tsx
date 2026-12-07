import { useId, useState } from 'react';
import { SITE_LINKS_LIST_ID } from './siteLinkList';
import { ICON_NAMES, iconLabel, isIconName, renderIcon } from '../core/icons/catalog';
import { HERO_BACKGROUNDS, isSafeHref, KPI_TRENDS, LINK_CARD_COLUMNS, linkKind, type Component } from '../core/project';

type Hero = Extract<Component, { type: 'hero' }>;
type LinkCards = Extract<Component, { type: 'linkCards' }>;
type Accordion = Extract<Component, { type: 'accordion' }>;
type Kpi = Extract<Component, { type: 'kpi' }>;
type Callout = Extract<Component, { type: 'callout' }>;

/** Static catalog markup only (never user input), so injecting it is safe. */
function IconGlyph({ name }: { name: string }) {
  return <span className="icon-glyph" aria-hidden="true" dangerouslySetInnerHTML={{ __html: renderIcon(name) }} />;
}

/** Searchable icon picker over the curated Lucide subset. Stores only the icon name. */
export function IconPicker({ label, value, onChange }: { label: string; value: string | undefined; onChange: (v: string | undefined) => void }) {
  const [q, setQ] = useState('');
  const id = useId();
  const needle = q.trim().toLowerCase().replace(/\s+/g, '-');
  const list = ICON_NAMES.filter((n) => n.includes(needle));
  return (
    <fieldset className="icon-picker">
      <legend>{label}</legend>
      <div className="row wrap icon-picker__current">
        {value && isIconName(value) ? <IconGlyph name={value} /> : null}
        <span>{value ? (isIconName(value) ? iconLabel(value) : `Unknown icon “${value}”`) : 'No icon'}</span>
        {value && (
          <button type="button" onClick={() => onChange(undefined)}>
            Remove icon
          </button>
        )}
      </div>
      <details className="icon-picker__choose">
        <summary>Choose an icon ({ICON_NAMES.length} available)</summary>
        <label className="field">
          Search icons
          <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="e.g. calendar, chart, user" />
        </label>
        <div className="icon-grid" role="radiogroup" aria-label={`${label}: icons`}>
          {list.map((n) => (
            <label key={n} className={`icon-option${value === n ? ' icon-option--active' : ''}`} title={iconLabel(n)}>
              <input type="radio" name={`icon-${id}`} value={n} checked={value === n} onChange={() => onChange(n)} />
              <IconGlyph name={n} />
              <span className="sr-only">{iconLabel(n)}</span>
            </label>
          ))}
          {list.length === 0 && <p className="muted">No icon matches “{q}”.</p>}
        </div>
      </details>
    </fieldset>
  );
}

function HrefHelp({ href, id }: { href: string; id: string }) {
  const ok = isSafeHref(href);
  return (
    <p id={id} className={ok ? 'muted' : 'error'} role={ok ? undefined : 'alert'}>
      {ok
        ? linkKind(href) === 'external'
          ? 'External link: the domain must be in the site’s HTML Field Security allow list.'
          : 'Same-site link.'
        : 'Use a root-relative path (/sites/…) or an https:// URL; otherwise it is exported as plain text.'}
    </p>
  );
}

const move = <T,>(arr: T[], i: number, d: -1 | 1): T[] => {
  const j = i + d;
  if (j < 0 || j >= arr.length) return arr;
  const out = [...arr];
  [out[i], out[j]] = [out[j] as T, out[i] as T];
  return out;
};

export function HeroEditor({ c, onChange }: { c: Hero; onChange: (c: Component) => void }) {
  const id = useId();
  return (
    <>
      <label className="field">
        Eyebrow (small text above the title, optional)
        <input value={c.eyebrow ?? ''} onChange={(e) => onChange({ ...c, eyebrow: e.target.value })} />
      </label>
      <label className="field">
        Title
        <input value={c.title} onChange={(e) => onChange({ ...c, title: e.target.value })} />
      </label>
      <label className="field">
        Heading level
        <select value={c.level} onChange={(e) => onChange({ ...c, level: e.target.value === '2' ? 2 : 1 })}>
          <option value={1}>Heading 1 (page title)</option>
          <option value={2}>Heading 2</option>
        </select>
      </label>
      <label className="field">
        Subtitle
        <textarea rows={3} value={c.subtitle ?? ''} onChange={(e) => onChange({ ...c, subtitle: e.target.value })} />
      </label>
      <div className="row wrap">
        <label className="field">
          Background
          <select value={c.background} onChange={(e) => onChange({ ...c, background: e.target.value as Hero['background'] })}>
            {HERO_BACKGROUNDS.map((b) => (
              <option key={b} value={b}>
                {b === 'gradient' ? 'Accent gradient' : b === 'accent' ? 'Solid accent' : b === 'image' ? 'Image' : 'Soft accent'}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Alignment
          <select value={c.align} onChange={(e) => onChange({ ...c, align: e.target.value === 'center' ? 'center' : 'left' })}>
            <option value="left">Left</option>
            <option value="center">Centered</option>
          </select>
        </label>
      </div>
      <IconPicker label="Hero icon (optional)" value={c.icon} onChange={(icon) => onChange({ ...c, icon })} />
      <fieldset>
        <legend>Buttons ({c.cta.length} of 2; the first is the primary button)</legend>
        {c.cta.map((a, i) => (
          <div key={i} className="timeline-step-editor" role="group" aria-label={`Button ${i + 1}`}>
            <label className="field">
              Button {i + 1} text
              <input value={a.text} onChange={(e) => onChange({ ...c, cta: c.cta.map((x, k) => (k === i ? { ...x, text: e.target.value } : x)) })} />
            </label>
            <label className="field">
              Button {i + 1} target
              <input value={a.href} list={SITE_LINKS_LIST_ID} aria-invalid={!isSafeHref(a.href)} aria-describedby={`${id}-cta${i}`} onChange={(e) => onChange({ ...c, cta: c.cta.map((x, k) => (k === i ? { ...x, href: e.target.value } : x)) })} />
            </label>
            <HrefHelp href={a.href} id={`${id}-cta${i}`} />
            <button type="button" onClick={() => onChange({ ...c, cta: c.cta.filter((_, k) => k !== i) })}>
              Remove button {i + 1}
            </button>
          </div>
        ))}
        {c.cta.length < 2 && (
          <button type="button" onClick={() => onChange({ ...c, cta: [...c.cta, { text: c.cta.length === 0 ? 'Get started' : 'Learn more', href: '/sites/REPLACE-WITH-SITE/SitePages/REPLACE-WITH-PAGE.aspx' }] })}>
            Add button
          </button>
        )}
      </fieldset>
    </>
  );
}

export function LinkCardsEditor({ c, onChange }: { c: LinkCards; onChange: (c: Component) => void }) {
  const id = useId();
  const set = (i: number, patch: Partial<LinkCards['items'][number]>) => onChange({ ...c, items: c.items.map((x, k) => (k === i ? { ...x, ...patch } : x)) });
  return (
    <>
      <label className="field">
        Title (optional)
        <input value={c.title ?? ''} onChange={(e) => onChange({ ...c, title: e.target.value })} />
      </label>
      <label className="field">
        Columns
        <select value={c.columns} onChange={(e) => onChange({ ...c, columns: e.target.value as LinkCards['columns'] })}>
          {LINK_CARD_COLUMNS.map((v) => (
            <option key={v} value={v}>
              {v === 'auto' ? 'Automatic (fits the width)' : `${v} columns`}
            </option>
          ))}
        </select>
      </label>
      <fieldset>
        <legend>Cards ({c.items.length} of 12)</legend>
        {c.items.map((it, i) => (
          <div key={i} className="timeline-step-editor" role="group" aria-label={`Card ${i + 1}`}>
            <label className="field">
              Card {i + 1} title
              <input value={it.title} onChange={(e) => set(i, { title: e.target.value })} />
            </label>
            <label className="field">
              Card {i + 1} description
              <input value={it.description ?? ''} onChange={(e) => set(i, { description: e.target.value })} />
            </label>
            <label className="field">
              Card {i + 1} target
              <input value={it.href} list={SITE_LINKS_LIST_ID} aria-invalid={!isSafeHref(it.href)} aria-describedby={`${id}-h${i}`} onChange={(e) => set(i, { href: e.target.value })} />
            </label>
            <HrefHelp href={it.href} id={`${id}-h${i}`} />
            <IconPicker label={`Card ${i + 1} icon`} value={it.icon} onChange={(icon) => set(i, { icon })} />
            <div className="row wrap">
              <button type="button" disabled={i === 0} onClick={() => onChange({ ...c, items: move(c.items, i, -1) })}>
                Move card {i + 1} up
              </button>
              <button type="button" disabled={i === c.items.length - 1} onClick={() => onChange({ ...c, items: move(c.items, i, 1) })}>
                Move card {i + 1} down
              </button>
              {c.items.length > 1 && (
                <button type="button" onClick={() => onChange({ ...c, items: c.items.filter((_, k) => k !== i) })}>
                  Remove card {i + 1}
                </button>
              )}
            </div>
          </div>
        ))}
        {c.items.length < 12 && (
          <button type="button" onClick={() => onChange({ ...c, items: [...c.items, { title: `Link ${c.items.length + 1}`, description: '', href: '/sites/REPLACE-WITH-SITE/SitePages/REPLACE-WITH-PAGE.aspx', icon: 'link' }] })}>
            Add card
          </button>
        )}
      </fieldset>
    </>
  );
}

export function AccordionEditor({ c, onChange }: { c: Accordion; onChange: (c: Component) => void }) {
  const set = (i: number, patch: Partial<Accordion['items'][number]>) => onChange({ ...c, items: c.items.map((x, k) => (k === i ? { ...x, ...patch } : x)) });
  return (
    <>
      <label className="field">
        Title (optional)
        <input value={c.title ?? ''} onChange={(e) => onChange({ ...c, title: e.target.value })} />
      </label>
      <fieldset>
        <legend>Items ({c.items.length} of 20)</legend>
        {c.items.map((it, i) => (
          <div key={i} className="timeline-step-editor" role="group" aria-label={`Item ${i + 1}`}>
            <label className="field">
              Item {i + 1} question / summary
              <input value={it.summary} onChange={(e) => set(i, { summary: e.target.value })} />
            </label>
            <label className="field">
              Item {i + 1} answer
              <textarea rows={3} value={it.body ?? ''} onChange={(e) => set(i, { body: e.target.value })} />
            </label>
            <label className="row">
              <input type="checkbox" checked={it.open === true} onChange={(e) => set(i, { open: e.target.checked })} /> Open when the page loads
            </label>
            <div className="row wrap">
              <button type="button" disabled={i === 0} onClick={() => onChange({ ...c, items: move(c.items, i, -1) })}>
                Move item {i + 1} up
              </button>
              <button type="button" disabled={i === c.items.length - 1} onClick={() => onChange({ ...c, items: move(c.items, i, 1) })}>
                Move item {i + 1} down
              </button>
              {c.items.length > 1 && (
                <button type="button" onClick={() => onChange({ ...c, items: c.items.filter((_, k) => k !== i) })}>
                  Remove item {i + 1}
                </button>
              )}
            </div>
          </div>
        ))}
        {c.items.length < 20 && (
          <button type="button" onClick={() => onChange({ ...c, items: [...c.items, { summary: `Question ${c.items.length + 1}`, body: '' }] })}>
            Add item
          </button>
        )}
      </fieldset>
    </>
  );
}

const TREND_LABEL = { up: 'Up', down: 'Down', flat: 'No change' } as const;

export function KpiExtras({ c, onChange }: { c: Kpi; onChange: (c: Component) => void }) {
  return (
    <fieldset>
      <legend>Visual extras (optional)</legend>
      <IconPicker label="KPI icon" value={c.icon} onChange={(icon) => onChange({ ...c, icon })} />
      <label className="field">
        Badge (short text, e.g. “Q4” or “Target”)
        <input value={c.badge ?? ''} maxLength={40} onChange={(e) => onChange({ ...c, badge: e.target.value })} />
      </label>
      <div className="row wrap">
        <label className="field">
          Trend
          <select value={c.trend ?? ''} onChange={(e) => onChange({ ...c, trend: KPI_TRENDS.find((t) => t === e.target.value) })}>
            <option value="">None</option>
            {KPI_TRENDS.map((t) => (
              <option key={t} value={t}>
                {TREND_LABEL[t]}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Trend text (e.g. “+12% vs Q3”)
          <input value={c.trendLabel ?? ''} maxLength={80} onChange={(e) => onChange({ ...c, trendLabel: e.target.value })} />
        </label>
      </div>
      <label className="field">
        Progress % (0-100, empty for none)
        <input
          type="number"
          min={0}
          max={100}
          value={c.progress ?? ''}
          onChange={(e) => {
            const n = e.target.value === '' ? undefined : Number(e.target.value);
            onChange({ ...c, progress: n === undefined || !Number.isFinite(n) ? undefined : Math.min(100, Math.max(0, n)) });
          }}
        />
      </label>
    </fieldset>
  );
}

const TONE_ICON = { info: 'info', warning: 'triangle-exclamation-point', success: 'circle-check', error: 'circle-x', neutral: 'lightbulb' } as const;

export function CalloutExtras({ c, onChange }: { c: Callout; onChange: (c: Component) => void }) {
  return (
    <fieldset>
      <legend>Visual extras (optional)</legend>
      <label className="field">
        Title
        <input value={c.title ?? ''} maxLength={150} onChange={(e) => onChange({ ...c, title: e.target.value })} />
      </label>
      <IconPicker label="Callout icon" value={c.icon} onChange={(icon) => onChange({ ...c, icon })} />
      {c.icon !== TONE_ICON[c.tone] && (
        <button type="button" onClick={() => onChange({ ...c, icon: TONE_ICON[c.tone] })}>
          Use the {c.tone} icon
        </button>
      )}
    </fieldset>
  );
}
