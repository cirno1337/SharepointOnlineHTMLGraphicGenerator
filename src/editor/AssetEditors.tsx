import { useId, useState } from 'react';
import { dataUri, formatBytes, isExportableAssetMime, MAX_EMBEDDED_ENCODED_BYTES, SITE_ASSETS_NOTICE, WARN_ASSET_ENCODED_BYTES, type Asset } from '../core/assets/schema';
import { assetBudget } from '../core/export/renderImage';
import { IMAGE_ASPECTS, IMAGE_OVERLAYS, IMAGE_WIDTHS, type Component, type Project } from '../core/project';
import { ACCEPTED_UPLOAD_TYPES, compressImage, ImageUploadError } from './imageCompress';
import type { Action } from './state';

type ImageComp = Extract<Component, { type: 'image' }>;

/** Adds an asset to the project once (same content hash = same asset). */
export function withAsset(assets: readonly Asset[], a: Asset): Asset[] {
  return assets.some((x) => x.id === a.id) ? [...assets] : [...assets, a];
}

/** Upload (compressed in the browser) or pick an existing image. Stores only the asset id on the component. */
export function AssetChooser({ label, value, assets, dispatch, onChoose, maxDimension }: { label: string; value: string | undefined; assets: readonly Asset[]; dispatch?: (a: Action) => void; onChoose: (id: string) => void; maxDimension?: number }) {
  const id = useId();
  const [status, setStatus] = useState<{ kind: 'ok' | 'error' | 'busy'; text: string } | null>(null);
  const upload = async (file: File | undefined) => {
    if (!file || !dispatch) return;
    setStatus({ kind: 'busy', text: 'Optimizing the image in your browser…' });
    try {
      const a = await compressImage(file, { maxDimension: maxDimension ?? 1600 });
      dispatch({ type: 'page', patch: { assets: withAsset(assets, a) } });
      onChoose(a.id);
      setStatus({ kind: 'ok', text: `Added ${a.width}×${a.height} ${a.mime.replace('image/', '').toUpperCase()}, ${formatBytes(dataUri(a).length)} encoded${dataUri(a).length > WARN_ASSET_ENCODED_BYTES ? ' (large: consider a smaller image)' : ''}. Metadata such as location was removed.` });
    } catch (e) {
      setStatus({ kind: 'error', text: e instanceof ImageUploadError ? e.message : 'The image could not be processed.' });
    }
  };
  return (
    <fieldset className="asset-chooser">
      <legend>{label}</legend>
      <label className="field">
        Upload an image (PNG, JPEG or WebP; converted to JPEG or PNG locally, never uploaded)
        <input type="file" accept={ACCEPTED_UPLOAD_TYPES.join(',')} data-testid={`${id}-upload`} onChange={(e) => void upload(e.target.files?.[0])} />
      </label>
      <p role="status" aria-live="polite" className={status?.kind === 'error' ? 'error' : 'muted'}>
        {status?.text}
      </p>
      {assets.length > 0 && (
        <div className="asset-grid" role="radiogroup" aria-label={`${label}: uploaded images`}>
          {assets.map((a) => (
            <label key={a.id} className={`asset-option${value === a.id ? ' asset-option--active' : ''}`}>
              <input type="radio" name={`asset-${id}`} checked={value === a.id} onChange={() => onChoose(a.id)} />
              <img src={dataUri(a)} alt="" width={64} height={Math.max(1, Math.round((64 * a.height) / a.width))} />
              <span className="asset-option__name">{a.label || a.id}</span>
            </label>
          ))}
        </div>
      )}
    </fieldset>
  );
}

export function ImageEditor({ c, assets, dispatch, onChange }: { c: ImageComp; assets: readonly Asset[]; dispatch?: (a: Action) => void; onChange: (c: Component) => void }) {
  return (
    <>
      <AssetChooser label="Image" value={c.assetId} assets={assets} dispatch={dispatch} onChoose={(assetId) => onChange({ ...c, assetId })} maxDimension={1280} />
      <label className="row">
        <input type="checkbox" checked={c.decorative === true} onChange={(e) => onChange({ ...c, decorative: e.target.checked })} /> Decorative (adds no information; screen readers skip it)
      </label>
      {!c.decorative && (
        <label className="field">
          Alternative text (what the image shows, for screen readers)
          <textarea rows={2} value={c.alt} aria-invalid={!c.alt.trim()} onChange={(e) => onChange({ ...c, alt: e.target.value })} />
        </label>
      )}
      {!c.decorative && (
        <label className="field">
          Caption (optional, visible)
          <input value={c.caption ?? ''} onChange={(e) => onChange({ ...c, caption: e.target.value })} />
        </label>
      )}
      <div className="row wrap">
        <label className="field">
          Shape
          <select value={c.aspect} onChange={(e) => onChange({ ...c, aspect: e.target.value as ImageComp['aspect'] })}>
            {IMAGE_ASPECTS.map((a) => (
              <option key={a} value={a}>
                {a === 'auto' ? 'Original' : a}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Fit
          <select value={c.fit} onChange={(e) => onChange({ ...c, fit: e.target.value === 'contain' ? 'contain' : 'cover' })}>
            <option value="cover">Fill (crop)</option>
            <option value="contain">Fit (no crop)</option>
          </select>
        </label>
        <label className="field">
          Width
          <select value={c.maxWidth} onChange={(e) => onChange({ ...c, maxWidth: e.target.value as ImageComp['maxWidth'] })}>
            {IMAGE_WIDTHS.map((w) => (
              <option key={w} value={w}>
                {w === 'narrow' ? 'Narrow' : w === 'medium' ? 'Medium' : 'Full width'}
              </option>
            ))}
          </select>
        </label>
      </div>
    </>
  );
}

const OVERLAY_LABEL = { auto: 'Automatic (from the image brightness)', dark: 'Dark (white text)', light: 'Light (dark text)' } as const;

export function OverlaySelect({ value, onChange }: { value: (typeof IMAGE_OVERLAYS)[number] | undefined; onChange: (v: (typeof IMAGE_OVERLAYS)[number]) => void }) {
  return (
    <label className="field">
      Readability overlay
      <select value={value ?? 'auto'} onChange={(e) => onChange((IMAGE_OVERLAYS.find((o) => o === e.target.value) ?? 'auto') as (typeof IMAGE_OVERLAYS)[number])}>
        {IMAGE_OVERLAYS.map((o) => (
          <option key={o} value={o}>
            {OVERLAY_LABEL[o]}
          </option>
        ))}
      </select>
    </label>
  );
}

/** Natural usage text: "Used as background", "Used in 2 images + background", "Unused (not exported)". */
export function usageText(imageUses: number, background: boolean): string {
  if (imageUses === 0 && !background) return 'Unused (not exported)';
  if (imageUses === 0) return 'Used as background';
  const images = `Used in ${imageUses} image${imageUses === 1 ? '' : 's'}`;
  return background ? `${images} + background` : images;
}

/** Decodes a stored asset back into a Blob (in memory only) so it can be re-encoded. */
function assetBlob(a: Asset): File {
  const bin = atob(a.base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return new File([bytes], a.label || `${a.id}.${a.mime.replace('image/', '')}`, { type: a.mime });
}

/**
 * v0.7: replace an image everywhere it is used (re-encoded locally to JPEG/PNG), and convert a legacy WebP image in one
 * click. Each is a single `replace-asset` action, so one Undo restores the previous image.
 */
function AssetReplaceControls({ asset, dispatch }: { asset: Asset; dispatch: (a: Action) => void }) {
  const id = useId();
  const [status, setStatus] = useState<{ kind: 'ok' | 'error' | 'busy'; text: string } | null>(null);
  const run = async (file: Blob & { name?: string }, label: string | undefined, done: string) => {
    setStatus({ kind: 'busy', text: 'Optimizing the image in your browser…' });
    try {
      const next = await compressImage(file, { maxDimension: 1920 });
      dispatch({ type: 'replace-asset', fromId: asset.id, asset: label ? { ...next, label } : next });
      setStatus({ kind: 'ok', text: done });
    } catch (e) {
      setStatus({ kind: 'error', text: e instanceof ImageUploadError ? e.message : 'The image could not be processed.' });
    }
  };
  const name = asset.label || 'image';
  return (
    <span className="asset-actions">
      {!isExportableAssetMime(asset.mime) && (
        <button type="button" onClick={() => void run(assetBlob(asset), asset.label, `Converted ${name} to JPEG/PNG.`)}>
          Convert {name} to JPEG/PNG
        </button>
      )}
      <label className="button-like">
        Replace {name}…
        <input id={id} className="sr-only" type="file" accept={ACCEPTED_UPLOAD_TYPES.join(',')} aria-label={`Replace ${name}`} onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (f) void run(f, undefined, `Replaced ${name} everywhere it is used.`); }} />
      </label>
      <span role="status" aria-live="polite" className={status?.kind === 'error' ? 'error' : 'muted'}>
        {status?.text}
      </span>
    </span>
  );
}

/** Page images: sizes, usage, the embedded-image budget, replacement, and removal of unused images. */
export function AssetsPanel({ project, dispatch, currentAssets }: { project: Project; dispatch: (a: Action) => void; /** The live asset list (project may be a settled copy). */ currentAssets?: readonly Asset[] }) {
  const assets = project.page.assets ?? [];
  const budget = assetBudget(project);
  const pct = Math.min(100, Math.round((budget.embeddedBytes / MAX_EMBEDDED_ENCODED_BYTES) * 100));
  return (
    <section aria-labelledby="assets-h" className="panel" data-testid="assets-panel">
      <h2 id="assets-h">Images</h2>
      <div className="notice-box" data-testid="assets-site-assets-notice">
        <strong>SharePoint Site Assets &amp; CSP:</strong> {SITE_ASSETS_NOTICE}
      </div>
      {assets.length === 0 ? (
        <p className="muted">No images yet. Add an Image component, or choose an image background for a Hero or Section.</p>
      ) : (
        <>
          <p>
            Embedded in the page: <strong>{formatBytes(budget.embeddedBytes)}</strong> of {formatBytes(MAX_EMBEDDED_ENCODED_BYTES)} ({pct}%).
          </p>
          <ul className="asset-list">
            {assets.map((a) => {
              const e = [...budget.entries, ...budget.unused].find((x) => x.id === a.id);
              const used = e && e.embeddedBytes > 0;
              return (
                <li key={a.id}>
                  <img src={dataUri(a)} alt="" width={48} height={Math.max(1, Math.round((48 * a.height) / a.width))} />
                  <span>
                    <strong>{a.label || a.id}</strong>
                    <br />
                    <span className="muted">
                      {a.width}×{a.height}, {formatBytes(dataUri(a).length)}
                      {', '}
                      {usageText(e?.imageUses ?? 0, e?.background ?? false)}
                    </span>
                  </span>
                  <AssetReplaceControls asset={a} dispatch={dispatch} />
                  {!used && (
                    <button type="button" onClick={() => dispatch({ type: 'page', patch: { assets: (currentAssets ?? assets).filter((x) => x.id !== a.id) } })}>
                      Remove {a.label || 'image'}
                    </button>
                  )}
                </li>
              );
            })}
          </ul>
        </>
      )}
    </section>
  );
}
