import { useState } from 'react';
import type { Asset } from '../../core/assets/schema';
import {
  newComponent,
  SECTION_ALIGNS,
  SECTION_BACKGROUNDS,
  SECTION_BORDERS,
  SECTION_GAPS,
  SECTION_LAYOUTS,
  SECTION_MAX_WIDTHS,
  SECTION_PADDINGS,
  IMAGE_FOCALS,
  type Component,
  type SimpleComponentType,
} from '../../core/project';
import { AssetChooser, OverlaySelect } from '../AssetEditors';
import type { Action } from '../state';
import { componentSummaryLabel } from './summary';
import type { OnChange } from './types';

export type SectionComp = Extract<Component, { type: 'section' }>;

const SECTION_CHILD_TYPES: { type: Exclude<SimpleComponentType, 'section'>; label: string }[] = [
  { type: 'heading', label: 'Heading' },
  { type: 'text', label: 'Text' },
  { type: 'callout', label: 'Callout' },
  { type: 'kpi', label: 'KPI' },
  { type: 'table', label: 'Table' },
  { type: 'link', label: 'Link' },
  { type: 'timeline', label: 'Timeline' },
  { type: 'stamp', label: 'Export info' },
];

interface Props {
  c: SectionComp;
  assets: readonly Asset[];
  dispatch: ((a: Action) => void) | undefined;
  onSelect: ((id: string) => void) | undefined;
  liveEnabled: boolean;
  onChange: OnChange;
}

export function SectionEditor({ c, assets, dispatch, onSelect, liveEnabled, onChange }: Props) {
  const [childTypeToAdd, setChildTypeToAdd] = useState<Exclude<SimpleComponentType, 'section'>>('kpi');
  const [confirmDeleteSection, setConfirmDeleteSection] = useState(false);
  return (
    <>
      <label className="field">
        Section label (accessible name)
        <input value={c.title} onChange={(e) => onChange({ ...c, title: e.target.value })} />
      </label>
      <label className="field">
        Layout
        <select aria-label="Layout" value={c.layout} onChange={(e) => onChange({ ...c, layout: e.target.value as typeof c.layout })}>
          {SECTION_LAYOUTS.map((v) => (
            <option key={v} value={v}>
              {v === 'columns-2-1' ? 'Wide + narrow (2:1, stacks on mobile)' : v === 'columns-1-2' ? 'Narrow + wide (1:2, stacks on mobile)' : v === 'columns-2' ? '2 columns (stacks on mobile)' : v === 'columns-3' ? '3 columns (stacks on mobile)' : v === 'grid' ? 'Responsive grid' : v === 'container' ? 'Container' : 'Stack'}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Gap / spacing
        <select aria-label="Gap / spacing" value={c.gap} onChange={(e) => onChange({ ...c, gap: e.target.value as typeof c.gap })}>
          {SECTION_GAPS.map((v) => (
            <option key={v} value={v}>
              {v}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Max content width
        <select aria-label="Max content width" value={c.maxWidth} onChange={(e) => onChange({ ...c, maxWidth: e.target.value as typeof c.maxWidth })}>
          {SECTION_MAX_WIDTHS.map((v) => (
            <option key={v} value={v}>
              {v === 'narrow' ? 'Narrow (42 rem)' : v === 'medium' ? 'Medium (64 rem)' : v === 'wide' ? 'Wide (80 rem)' : 'Full width'}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Alignment
        <select aria-label="Alignment" value={c.align} onChange={(e) => onChange({ ...c, align: e.target.value as typeof c.align })}>
          {SECTION_ALIGNS.map((v) => (
            <option key={v} value={v}>
              {v}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Background
        <select aria-label="Background" value={c.background} onChange={(e) => onChange({ ...c, background: e.target.value as typeof c.background })}>
          {SECTION_BACKGROUNDS.map((v) => (
            <option key={v} value={v}>
              {v === 'image' ? 'image (with a readability overlay)' : v}
            </option>
          ))}
        </select>
      </label>
      {c.background === 'image' && (
        <>
          <AssetChooser label="Section background image" value={c.backgroundAssetId} assets={assets} dispatch={dispatch} onChoose={(backgroundAssetId) => onChange({ ...c, backgroundAssetId })} maxDimension={1920} />
          <OverlaySelect value={c.overlay ?? 'light'} onChange={(overlay) => onChange({ ...c, overlay })} />
          <label className="field">
            Image focal point
            <select aria-label="Image focal point" value={c.focal ?? 'center'} onChange={(e) => onChange({ ...c, focal: IMAGE_FOCALS.find((f) => f === e.target.value) ?? 'center' })}>
              <option value="top">Top</option>
              <option value="center">Center</option>
              <option value="bottom">Bottom</option>
            </select>
          </label>
          {(c.overlay ?? 'light') !== 'light' && <p className="muted">On a dark overlay, headings and text turn white; other blocks keep the page colours on their own panels.</p>}
        </>
      )}
      <label className="field">
        Border
        <select aria-label="Border" value={c.border} onChange={(e) => onChange({ ...c, border: e.target.value as typeof c.border })}>
          {SECTION_BORDERS.map((v) => (
            <option key={v} value={v}>
              {v}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Padding
        <select aria-label="Padding" value={c.padding} onChange={(e) => onChange({ ...c, padding: e.target.value as typeof c.padding })}>
          {SECTION_PADDINGS.map((v) => (
            <option key={v} value={v}>
              {v}
            </option>
          ))}
        </select>
      </label>
      {dispatch && (
        <fieldset className="section-contents">
          <legend>Section contents ({c.children.length})</legend>
          <div className="row wrap">
            <label className="field inline" style={{ flex: '1 1 9rem' }}>
              <span className="sr-only">Component type to add to section</span>
              <select
                aria-label="Component type to add"
                value={childTypeToAdd}
                onChange={(e) => setChildTypeToAdd(e.target.value as Exclude<SimpleComponentType, 'section'>)}
              >
                {(liveEnabled ? [...SECTION_CHILD_TYPES, { type: 'liveKpi' as const, label: 'Live KPI (experimental)' }] : SECTION_CHILD_TYPES).map((t) => (
                  <option key={t.type} value={t.type}>
                    {t.label}
                  </option>
                ))}
              </select>
            </label>
            <button
              type="button"
              onClick={() => {
                const created = newComponent(childTypeToAdd);
                dispatch({ type: 'insert', component: created, sectionId: c.id });
                onSelect?.(created.id);
              }}
            >
              Add component to section
            </button>
          </div>
          {c.children.length === 0 ? (
            <p className="muted">This section is empty. Add a component above or move an existing component into this section from Page outline.</p>
          ) : (
            <ul className="section-children-list" aria-label="Children in section">
              {c.children.map((ch, idx) => (
                <li key={ch.id}>
                  <button type="button" className="link" onClick={() => onSelect?.(ch.id)}>
                    {ch.type}: {componentSummaryLabel(ch)}
                  </button>
                  <span className="row">
                    <button type="button" disabled={idx === 0} aria-label={`Move child up: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move', id: ch.id, dir: -1 })}>
                      ↑
                    </button>
                    <button type="button" disabled={idx === c.children.length - 1} aria-label={`Move child down: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move', id: ch.id, dir: 1 })}>
                      ↓
                    </button>
                    <button type="button" aria-label={`Move child out of section: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'move-out-of-section', id: ch.id })}>
                      Out
                    </button>
                    <button type="button" aria-label={`Duplicate child: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'duplicate', id: ch.id })}>
                      ⧉
                    </button>
                    <button type="button" aria-label={`Delete child: ${componentSummaryLabel(ch)}`} onClick={() => dispatch({ type: 'remove', id: ch.id })}>
                      ✕
                    </button>
                  </span>
                </li>
              ))}
            </ul>
          )}
          <div className="row wrap">
            {c.children.length > 0 && (
              <button type="button" onClick={() => dispatch({ type: 'unwrap-section', id: c.id })}>
                Unwrap children to page
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                if (c.children.length === 0) {
                  dispatch({ type: 'remove', id: c.id });
                } else {
                  setConfirmDeleteSection((v) => !v);
                }
              }}
            >
              Delete section
            </button>
          </div>
          {confirmDeleteSection && c.children.length > 0 && (
            <div role="alertdialog" aria-label="Confirm section delete" className="inline-confirm">
              <p>Delete this section and its {c.children.length} child component(s), or unwrap them to the page?</p>
              <div className="row wrap">
                <button
                  type="button"
                  onClick={() => {
                    dispatch({ type: 'remove', id: c.id });
                    setConfirmDeleteSection(false);
                  }}
                >
                  Delete section and children
                </button>
                <button
                  type="button"
                  onClick={() => {
                    dispatch({ type: 'unwrap-section', id: c.id });
                    setConfirmDeleteSection(false);
                  }}
                >
                  Unwrap children
                </button>
                <button type="button" onClick={() => setConfirmDeleteSection(false)}>
                  Cancel
                </button>
              </div>
            </div>
          )}
        </fieldset>
      )}
    </>
  );
}
