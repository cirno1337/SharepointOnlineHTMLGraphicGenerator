import { useState } from 'react';
import { newComponent, type Component, type SimpleComponentType } from '../core/project';
import type { Action } from './state';

const TYPES: { type: SimpleComponentType; label: string }[] = [
  { type: 'heading', label: 'Heading' },
  { type: 'text', label: 'Text' },
  { type: 'callout', label: 'Callout' },
  { type: 'kpi', label: 'KPI' },
  { type: 'table', label: 'Table' },
  { type: 'link', label: 'Link' },
  { type: 'hero', label: 'Hero' },
  { type: 'linkCards', label: 'Link cards' },
  { type: 'accordion', label: 'Accordion' },
  { type: 'image', label: 'Image' },
  { type: 'timeline', label: 'Timeline' },
  { type: 'section', label: 'Section' },
  { type: 'stamp', label: 'Export info' },
];
/** Offered only when VITE_EXPERIMENTAL_EXCEL_LIVE=true. */
const LIVE_TYPE: { type: SimpleComponentType; label: string } = { type: 'liveKpi', label: 'Live KPI (experimental)' };

export function summary(c: Component): string {
  switch (c.type) {
    case 'heading':
      return `H${c.level}: ${c.text}`;
    case 'text':
      return c.text.slice(0, 40);
    case 'callout':
      return `${c.tone}: ${c.text.slice(0, 30)}`;
    case 'link':
      return `Link: ${c.text.slice(0, 30)}`;
    case 'stamp':
      return 'Export info (timestamp and build)';
    case 'kpi':
      return `KPI: ${c.label}${c.binding ? ' (bound)' : ''}`;
    case 'table':
      return `Table: ${c.caption}${c.binding ? ' (bound)' : ''}`;
    case 'timeline':
      return `Timeline: ${c.caption || 'Process steps'} (${c.steps.length})`;
    case 'hero':
      return `Hero: ${c.title.slice(0, 30)}`;
    case 'linkCards':
      return `Link cards: ${c.title || 'untitled'} (${c.items.length})`;
    case 'image':
      return `Image: ${c.alt.slice(0, 30) || (c.decorative ? 'decorative' : 'no alt text')}`;
    case 'accordion':
      return `Accordion: ${c.title || 'untitled'} (${c.items.length})`;
    case 'section':
      return `Section (${c.layout}): ${c.title || 'untitled'} [${c.children.length}]`;
    case 'dataTable':
      return `Data table: ${c.caption || 'untitled'} (${c.binding.mode})`;
    case 'dataKpi':
      return `Data KPI: ${c.label} (${c.binding.mode})`;
    case 'dataCards':
      return `Data cards: ${c.caption || 'untitled'} (${c.binding.mode})`;
    case 'dataChart':
      return `Data chart: ${c.caption || 'untitled'} (${c.chart.kind}, ${c.binding.mode})`;
    case 'liveKpi':
      return `Live KPI: ${c.label} (${c.worksheet}, ${c.selector.type === 'label-adjacent' ? 'row label' : 'removed cell selection'}, experimental)`;
  }
}

interface Props {
  components: Component[];
  selectedId: string | null;
  onSelect: (id: string) => void;
  dispatch: (a: Action) => void;
  liveEnabled: boolean;
}

export function Outline({ components, selectedId, onSelect, dispatch, liveEnabled }: Props) {
  const [pendingDeleteId, setPendingDeleteId] = useState<string | null>(null);
  const sections = components.filter((c): c is Extract<Component, { type: 'section' }> => c.type === 'section');
  const selectedSection = sections.find((c) => c.id === selectedId || c.children.some((ch) => ch.id === selectedId));
  const renderRow = (c: Component, i: number, total: number, isChild = false) => (
    <>
      <div className="outline-row">
        <button type="button" className="link" onClick={() => onSelect(c.id)} aria-pressed={c.id === selectedId}>
          {summary(c)}
        </button>
        <span className="row">
          <button type="button" disabled={i === 0} aria-label={`Move up: ${summary(c)}`} onClick={() => dispatch({ type: 'move', id: c.id, dir: -1 })}>
            ↑
          </button>
          <button type="button" disabled={i === total - 1} aria-label={`Move down: ${summary(c)}`} onClick={() => dispatch({ type: 'move', id: c.id, dir: 1 })}>
            ↓
          </button>
          {isChild && (
            <button type="button" aria-label={`Move out of section: ${summary(c)}`} onClick={() => dispatch({ type: 'move-out-of-section', id: c.id })}>
              Out
            </button>
          )}
          {!isChild && c.type !== 'section' && sections.length === 1 && (
            <button
              type="button"
              aria-label={`Move into section: ${summary(c)}`}
              onClick={() => dispatch({ type: 'move-into-section', id: c.id, sectionId: sections[0]!.id })}
            >
              In
            </button>
          )}
          {!isChild && c.type !== 'section' && sections.length > 1 && (
            <select
              aria-label={`Move into section: ${summary(c)}`}
              value=""
              onChange={(e) => {
                if (e.target.value) dispatch({ type: 'move-into-section', id: c.id, sectionId: e.target.value });
              }}
            >
              <option value="">Move into section…</option>
              {sections.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.title || `Section (${s.layout})`}
                </option>
              ))}
            </select>
          )}
          <button type="button" aria-label={`Duplicate: ${summary(c)}`} onClick={() => dispatch({ type: 'duplicate', id: c.id })}>
            ⧉
          </button>
          <button
            type="button"
            aria-label={`Delete: ${summary(c)}`}
            onClick={() => {
              if (c.type === 'section' && c.children.length > 0) {
                setPendingDeleteId((prev) => (prev === c.id ? null : c.id));
              } else {
                dispatch({ type: 'remove', id: c.id });
              }
            }}
          >
            ✕
          </button>
        </span>
      </div>
      {c.type === 'section' && pendingDeleteId === c.id && (
        <div role="alertdialog" aria-label={`Confirm deleting section ${c.title || 'untitled'}`} className="inline-confirm">
          <p>
            Section “{c.title || 'untitled'}” contains {c.children.length} component{c.children.length === 1 ? '' : 's'}. Delete the section and its children, or unwrap children to the page?
          </p>
          <div className="row wrap">
            <button
              type="button"
              onClick={() => {
                dispatch({ type: 'remove', id: c.id });
                setPendingDeleteId(null);
              }}
            >
              Delete section and children
            </button>
            <button
              type="button"
              onClick={() => {
                dispatch({ type: 'unwrap-section', id: c.id });
                setPendingDeleteId(null);
              }}
            >
              Unwrap children
            </button>
            <button type="button" onClick={() => setPendingDeleteId(null)}>
              Cancel
            </button>
          </div>
        </div>
      )}
    </>
  );

  return (
    <section aria-labelledby="outline-h" className="panel" data-testid="outline-panel">
      <h2 id="outline-h">Page outline</h2>
      <div role="group" aria-label="Add component" className="add-grid">
        {(liveEnabled ? [...TYPES, LIVE_TYPE] : TYPES).map((t) => (
          <button
            key={t.type}
            type="button"
            onClick={() => {
              const created = newComponent(t.type);
              dispatch({
                type: 'insert',
                component: created,
                ...(selectedSection && t.type !== 'section' ? { sectionId: selectedSection.id } : {}),
              });
              onSelect(created.id);
            }}
          >
            Add {t.label}
          </button>
        ))}
      </div>
      {selectedSection && selectedSection.type === 'section' && (
        <p className="muted" role="status">
          Adding inside section “{selectedSection.title || 'untitled'}”. Select a top-level item or add a new Section to add at page root.
        </p>
      )}
      {components.length === 0 ? (
        <p className="muted">The page is empty. Add a component to begin.</p>
      ) : (
        <ol className="outline">
          {components.map((c, i) => (
            <li key={c.id} className={c.type === 'section' ? 'outline-section' : undefined} aria-current={c.id === selectedId ? 'true' : undefined}>
              {renderRow(c, i, components.length)}
              {c.type === 'section' && c.children.length > 0 && (
                <ol className="outline outline-nested" aria-label={`Children of ${c.title || 'Section'}`}>
                  {c.children.map((ch, ci) => (
                    <li key={ch.id} className="outline-child" aria-current={ch.id === selectedId ? 'true' : undefined}>
                      {renderRow(ch, ci, c.children.length, true)}
                    </li>
                  ))}
                </ol>
              )}
            </li>
          ))}
        </ol>
      )}
    </section>
  );
}
