import { useState } from 'react';
import { renderIcon } from '../core/icons/catalog';
import type { Component } from '../core/project';
import { buildSectionPreset, SECTION_PRESETS } from '../core/templates/presets';

/** "Add section": one-click blocks built from existing components, appended to the page. */
export function SectionPresetPicker({ hasH1, onInsert }: { hasH1: boolean; onInsert: (cs: Component[]) => void }) {
  const [open, setOpen] = useState(false);
  return (
    <section className="panel presets" aria-labelledby="presets-h" data-testid="section-presets">
      <div className="panel-head">
        <h2 id="presets-h">Add section</h2>
        <button type="button" aria-expanded={open} aria-controls="presets-list" onClick={() => setOpen((v) => !v)}>
          {open ? 'Hide blocks' : 'Show blocks'}
        </button>
      </div>
      <ul id="presets-list" className="preset-list" hidden={!open}>
        {SECTION_PRESETS.map((p) => (
          <li key={p.id}>
            <button type="button" className="preset" onClick={() => onInsert(buildSectionPreset(p.id, { hasH1 }))}>
              <span className="preset__icon" aria-hidden="true" dangerouslySetInnerHTML={{ __html: renderIcon(p.icon) }} />
              <span className="preset__text">
                <strong>{p.name}</strong>
                <span className="muted">{p.description}</span>
              </span>
            </button>
          </li>
        ))}
      </ul>
    </section>
  );
}
