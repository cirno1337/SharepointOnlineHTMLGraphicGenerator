import type { Asset } from '../../core/assets/schema';
import type { Component } from '../../core/project';
import { AssetChooser, OverlaySelect } from '../AssetEditors';
import type { Action } from '../state';
import { HeroEditor } from '../VisualEditors';
import type { OnChange } from './types';

type Hero = Extract<Component, { type: 'hero' }>;

/** Hero fields plus its image background (asset and scrim). */
export function HeroInspector({ c, assets, dispatch, onChange }: { c: Hero; assets: readonly Asset[]; dispatch: ((a: Action) => void) | undefined; onChange: OnChange }) {
  return (
    <>
      {c.type === 'hero' && <HeroEditor key={c.id} c={c} onChange={onChange} />}
      {c.type === 'hero' && c.background === 'image' && (
        <>
          <AssetChooser label="Hero background image" value={c.assetId} assets={assets} dispatch={dispatch} onChoose={(assetId) => onChange({ ...c, assetId })} maxDimension={1920} />
          <OverlaySelect value={c.overlay} onChange={(overlay) => onChange({ ...c, overlay })} />
        </>
      )}
    </>
  );
}
