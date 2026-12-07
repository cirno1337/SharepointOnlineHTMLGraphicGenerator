import type { Asset } from '../../core/assets/schema';
import type { Component } from '../../core/project';
import { AssetChooser, OverlaySelect } from '../AssetEditors';
import type { Action } from '../state';
import { HeroEditor } from '../VisualEditors';
import type { OnChange } from './types';

type Hero = Extract<Component, { type: 'hero' }>;

/** Hero fields, its image background (asset and scrim) and the v0.7 split layout (image beside the text). */
export function HeroInspector({ c, assets, dispatch, onChange }: { c: Hero; assets: readonly Asset[]; dispatch: ((a: Action) => void) | undefined; onChange: OnChange }) {
  const split = c.layout === 'split';
  return (
    <>
      <HeroEditor key={c.id} c={c} onChange={onChange} />
      {c.background === 'image' && (
        <>
          <AssetChooser label="Hero background image" value={c.assetId} assets={assets} dispatch={dispatch} onChoose={(assetId) => onChange({ ...c, assetId })} maxDimension={1920} />
          <OverlaySelect value={c.overlay} onChange={(overlay) => onChange({ ...c, overlay })} />
        </>
      )}
      <fieldset data-testid="hero-layout">
        <legend>Layout</legend>
        <label className="field">
          Hero layout
          <select aria-label="Hero layout" value={split ? 'split' : 'stacked'} onChange={(e) => onChange({ ...c, layout: e.target.value === 'split' ? 'split' : 'stacked' })}>
            <option value="stacked">Stacked (text only)</option>
            <option value="split">Split (text and image side by side, stacks on phones)</option>
          </select>
        </label>
        {split && (
          <>
            <label className="field">
              Image side
              <select aria-label="Image side" value={c.mediaSide ?? 'end'} onChange={(e) => onChange({ ...c, mediaSide: e.target.value === 'start' ? 'start' : 'end' })}>
                <option value="end">Right of the text</option>
                <option value="start">Left of the text</option>
              </select>
            </label>
            <AssetChooser label="Hero image" value={c.mediaAssetId} assets={assets} dispatch={dispatch} onChoose={(mediaAssetId) => onChange({ ...c, mediaAssetId })} maxDimension={1280} />
            <label className="row">
              <input type="checkbox" checked={c.mediaDecorative === true} onChange={(e) => onChange({ ...c, mediaDecorative: e.target.checked })} /> Decorative image (screen readers skip it)
            </label>
            {!c.mediaDecorative && (
              <label className="field">
                Hero image alternative text
                <textarea rows={2} value={c.mediaAlt ?? ''} aria-invalid={!(c.mediaAlt ?? '').trim()} onChange={(e) => onChange({ ...c, mediaAlt: e.target.value })} />
              </label>
            )}
          </>
        )}
      </fieldset>
    </>
  );
}
