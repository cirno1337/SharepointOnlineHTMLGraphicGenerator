import { useState, type ReactNode } from 'react';
import type { Asset } from '../../core/assets/schema';
import { isDataComponent } from '../../core/data/binding';
import type { DataSource } from '../../core/data/types';
import type { PreviewSample } from '../../core/data/viewModel';
import type { WorkbookData } from '../../core/excel/types';
import type { LiveSource } from '../../core/livedata/source';
import type { Component } from '../../core/project';
import { ImageEditor } from '../AssetEditors';
import { DataComponentEditor } from '../DataComponentEditor';
import { ExportModeControls } from '../DataComponentWizard';
import type { Action } from '../state';
import { AccordionEditor, LinkCardsEditor } from '../VisualEditors';
import type { Pick } from '../WorkbookPanel';
import { HeroInspector } from './HeroInspector';
import { KpiEditor, TableEditor } from './KpiTableEditors';
import { LiveKpiEditor } from './LiveKpiEditor';
import { SectionEditor, type SectionComp } from './SectionEditor';
import { componentSummaryLabel } from './summary';
import { CalloutEditor, HeadingEditor, LinkEditor, StampEditor, TextEditor } from './TextEditors';
import { TimelineEditor } from './TimelineEditor';

interface Props {
  component: Component | null;
  workbook: WorkbookData | null;
  pick: Pick | null;
  liveSources: LiveSource[];
  /** EXPERIMENTAL List LiveData build flag. */
  listLiveEnabled?: boolean;
  liveEnabled?: boolean;
  sections?: SectionComp[];
  parentSection?: SectionComp | null;
  onSelect?: (id: string) => void;
  dispatch?: (a: Action) => void;
  onDataSourceChange?: (ds: DataSource) => void;
  dataSources: DataSource[];
  previews: Record<string, PreviewSample | 'expired'>;
  onChange: (c: Component) => void;
  /** v0.6 page images (for the image component and image backgrounds). */
  assets?: Asset[];
}

interface EditorContext {
  workbook: WorkbookData | null;
  pick: Pick | null;
  liveSources: LiveSource[];
  liveEnabled: boolean;
  assets: readonly Asset[];
  dispatch: ((a: Action) => void) | undefined;
  onSelect: ((id: string) => void) | undefined;
  onChange: (c: Component) => void;
}

/** One editor per component type. The switch is exhaustive: a new component type does not compile without an editor. */
function componentEditor(c: Component, x: EditorContext): ReactNode {
  switch (c.type) {
    case 'heading':
      return <HeadingEditor c={c} onChange={x.onChange} />;
    case 'text':
      return <TextEditor c={c} onChange={x.onChange} />;
    case 'callout':
      return <CalloutEditor c={c} onChange={x.onChange} />;
    case 'link':
      return <LinkEditor c={c} onChange={x.onChange} />;
    case 'liveKpi':
      return <LiveKpiEditor key={c.id} c={c} liveSources={x.liveSources} onChange={x.onChange} />;
    case 'stamp':
      return <StampEditor />;
    case 'kpi':
      return <KpiEditor c={c} workbook={x.workbook} pick={x.pick} onChange={x.onChange} />;
    case 'table':
      return <TableEditor c={c} workbook={x.workbook} pick={x.pick} onChange={x.onChange} />;
    case 'timeline':
      return <TimelineEditor c={c} onChange={x.onChange} />;
    case 'hero':
      return <HeroInspector c={c} assets={x.assets} dispatch={x.dispatch} onChange={x.onChange} />;
    case 'image':
      return <ImageEditor key={c.id} c={c} assets={x.assets} dispatch={x.dispatch} onChange={x.onChange} />;
    case 'linkCards':
      return <LinkCardsEditor key={c.id} c={c} onChange={x.onChange} />;
    case 'accordion':
      return <AccordionEditor key={c.id} c={c} onChange={x.onChange} />;
    case 'section':
      return <SectionEditor key={c.id} c={c} assets={x.assets} dispatch={x.dispatch} onSelect={x.onSelect} liveEnabled={x.liveEnabled} onChange={x.onChange} />;
    case 'dataTable':
    case 'dataKpi':
    case 'dataCards':
    case 'dataChart':
      return null; // data components are edited by DataComponentEditor + ExportModeControls above
  }
}

export function Inspector({
  component,
  workbook,
  pick,
  liveSources,
  dataSources,
  previews,
  onChange,
  listLiveEnabled = false,
  liveEnabled = false,
  sections = [],
  parentSection = null,
  onSelect,
  dispatch,
  onDataSourceChange,
  assets = [],
}: Props) {
  const [targetSectionId, setTargetSectionId] = useState('');

  if (!component) {
    return (
      <section aria-labelledby="insp-h" className="panel" data-testid="inspector-panel">
        <h2 id="insp-h">Inspector</h2>
        <p className="muted">Select a component in the outline to edit it.</p>
      </section>
    );
  }
  const c = component;
  const resolvedTargetSectionId = sections.some((s) => s.id === targetSectionId) ? targetSectionId : (sections[0]?.id ?? '');
  return (
    <section aria-labelledby="insp-h" className="panel" data-testid="inspector-panel">
      <h2 id="insp-h">
        Inspector: {c.type} <span className="muted">({componentSummaryLabel(c)})</span>
      </h2>
      {dispatch && c.type !== 'section' && parentSection && (
        <div className="container-bar" data-testid="section-container-bar">
          <span>
            Inside section: <strong>{parentSection.title || parentSection.layout}</strong>
          </span>
          <button type="button" onClick={() => onSelect?.(parentSection.id)}>
            Select section
          </button>
          <button type="button" onClick={() => dispatch({ type: 'move-out-of-section', id: c.id })}>
            Move out of section
          </button>
        </div>
      )}
      {dispatch && c.type !== 'section' && !parentSection && sections.length > 0 && (
        <div className="container-bar" data-testid="section-move-in-bar">
          {sections.length > 1 && (
            <select aria-label="Target section" value={resolvedTargetSectionId} onChange={(e) => setTargetSectionId(e.target.value)} style={{ flex: '1 1 9rem' }}>
              {sections.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.title || `Section (${s.layout})`}
                </option>
              ))}
            </select>
          )}
          <button
            type="button"
            disabled={!resolvedTargetSectionId}
            onClick={() => resolvedTargetSectionId && dispatch({ type: 'move-into-section', id: c.id, sectionId: resolvedTargetSectionId })}
          >
            Move into section
          </button>
        </div>
      )}
      {isDataComponent(c) && (
        <>
          <DataComponentEditor component={c} dataSources={dataSources} onChange={onChange} />
          <ExportModeControls component={c} dataSources={dataSources} previews={previews} onChange={onChange} listLiveEnabled={listLiveEnabled} {...(onDataSourceChange ? { onDataSourceChange } : {})} />
        </>
      )}
      {componentEditor(c, { workbook, pick, liveSources, liveEnabled, assets, dispatch, onSelect, onChange })}
    </section>
  );
}
