import { CHART_PALETTES, type ChartPalette } from '../core/data/binding';
import type { Project } from '../core/project';
import { FONT_LABELS, PRESETS } from '../core/theme/presets';
import { FONT_STACKS, SURFACE_STYLES, THEME_DENSITIES, THEME_PRESETS, THEME_RADII, type Theme, type ThemePreset } from '../core/theme/schema';
import { resolveTheme, type ThemeAdjustment } from '../core/theme/tokens';
import type { Action } from './state';

interface Props {
  page: Project['page'];
  dispatch: (a: Action) => void;
}

const TOKEN_LABEL: Record<ThemeAdjustment['token'], string> = {
  link: 'Links',
  focus: 'Focus outline',
  ink: 'Body text',
  muted: 'Secondary text',
  accentSoft: 'Accent background',
  control: 'Form control borders',
  warning: 'Warning colour',
  success: 'Success colour',
  danger: 'Error colour',
};
const RADIUS_LABEL = { none: 'Square', small: 'Small', medium: 'Medium', large: 'Large' } as const;
const SURFACE_LABEL = { flat: 'Flat', outlined: 'Outlined', elevated: 'Soft shadow' } as const;
const DENSITY_LABEL = { compact: 'Compact', comfortable: 'Comfortable', spacious: 'Spacious' } as const;
const PALETTE_LABEL: Record<ChartPalette, string> = { default: 'Default', ocean: 'Ocean', earth: 'Earth', 'high-contrast': 'High contrast' };

/** Page theme: preset, typography, corners, surfaces, density, chart colours and the contrast report. */
export function ThemePanel({ page, dispatch }: Props) {
  const theme: Theme = page.theme ?? { preset: 'classic' };
  const preset = PRESETS[theme.preset];
  const resolved = resolveTheme(page.theme, page.accent);
  const set = (patch: Partial<Theme>) => {
    const next: Theme = { ...theme, ...patch };
    for (const k of Object.keys(next) as (keyof Theme)[]) if (next[k] === undefined) delete next[k];
    dispatch({ type: 'page', patch: { theme: next } });
  };
  const choosePreset = (id: ThemePreset) => {
    // Keep a custom accent; follow the preset's suggested accent only when the author has not changed it.
    const accent = page.accent.toLowerCase() === preset.suggestedAccent.toLowerCase() ? PRESETS[id].suggestedAccent : page.accent;
    dispatch({ type: 'page', patch: { theme: { preset: id }, accent } });
  };
  const opt = <T extends string>(v: string, values: readonly T[]): T | undefined => (values.includes(v as T) ? (v as T) : undefined);

  return (
    <section aria-labelledby="theme-h" className="panel theme-panel" data-testid="theme-panel">
      <h2 id="theme-h">Theme</h2>
      <div className="field theme-accent">
        <label htmlFor="theme-accent-input">Accent</label>
        <span className="row">
          <input id="theme-accent-input" type="color" value={page.accent} onChange={(e) => dispatch({ type: 'page', patch: { accent: e.target.value } })} />
          <span className="mono" aria-hidden="true">{page.accent}</span>
        </span>
      </div>
      <fieldset className="theme-presets">
        <legend>Look</legend>
        {THEME_PRESETS.map((id) => {
          const p = PRESETS[id];
          const swatches = [id === theme.preset ? page.accent : p.suggestedAccent, p.ink, p.surface, p.line];
          return (
            <label key={id} className={`theme-preset${id === theme.preset ? ' theme-preset--active' : ''}`}>
              <input type="radio" name="theme-preset" value={id} checked={id === theme.preset} onChange={() => choosePreset(id)} />
              <span className="theme-preset__swatches" aria-hidden="true">
                {swatches.map((c, i) => (
                  <span key={i} className="theme-swatch" style={{ background: c }} />
                ))}
              </span>
              <span className="theme-preset__text">
                <strong>{p.label}</strong>
                <span className="muted">{p.description}</span>
              </span>
            </label>
          );
        })}
      </fieldset>
      <label className="field">
        Body font
        <select value={theme.font ?? ''} onChange={(e) => set({ font: opt(e.target.value, FONT_STACKS) })}>
          <option value="">Preset default ({FONT_LABELS[preset.font]})</option>
          {FONT_STACKS.map((f) => (
            <option key={f} value={f}>
              {FONT_LABELS[f]}
            </option>
          ))}
        </select>
      </label>
      <label className="field">
        Heading font
        <select value={theme.headingFont ?? ''} onChange={(e) => set({ headingFont: opt(e.target.value, FONT_STACKS) })}>
          <option value="">{preset.headingFont ? `Preset default (${FONT_LABELS[preset.headingFont]})` : 'Same as body'}</option>
          {FONT_STACKS.map((f) => (
            <option key={f} value={f}>
              {FONT_LABELS[f]}
            </option>
          ))}
        </select>
      </label>
      <div className="theme-grid">
        <label className="field">
          Corners
          <select value={theme.radius ?? ''} onChange={(e) => set({ radius: opt(e.target.value, THEME_RADII) })}>
            <option value="">Preset ({RADIUS_LABEL[preset.radius]})</option>
            {THEME_RADII.map((r) => (
              <option key={r} value={r}>
                {RADIUS_LABEL[r]}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Surfaces
          <select value={theme.surfaceStyle ?? ''} onChange={(e) => set({ surfaceStyle: opt(e.target.value, SURFACE_STYLES) })}>
            <option value="">Preset ({SURFACE_LABEL[preset.surfaceStyle]})</option>
            {SURFACE_STYLES.map((s) => (
              <option key={s} value={s}>
                {SURFACE_LABEL[s]}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Spacing
          <select value={theme.density ?? ''} onChange={(e) => set({ density: opt(e.target.value, THEME_DENSITIES) })}>
            <option value="">Preset ({DENSITY_LABEL[preset.density]})</option>
            {THEME_DENSITIES.map((d) => (
              <option key={d} value={d}>
                {DENSITY_LABEL[d]}
              </option>
            ))}
          </select>
        </label>
        <label className="field">
          Chart colours
          <select value={theme.chartPalette ?? ''} onChange={(e) => set({ chartPalette: opt(e.target.value, CHART_PALETTES) })}>
            <option value="">Preset ({PALETTE_LABEL[preset.chartPalette]})</option>
            {CHART_PALETTES.map((c) => (
              <option key={c} value={c}>
                {PALETTE_LABEL[c]}
              </option>
            ))}
          </select>
        </label>
      </div>
      <div className="theme-contrast" role="status" data-testid="theme-contrast">
        {resolved.adjustments.length === 0 ? (
          <p className="muted">
            {theme.preset === 'classic' ? 'Classic keeps the original v0.5 look. ' : ''}All text meets WCAG AA contrast (4.5:1) and focus outlines reach 3:1.
          </p>
        ) : (
          <>
            <p>The contrast guard adjusted colours so the page stays readable:</p>
            <ul className="theme-adjustments">
              {resolved.adjustments.map((a) => (
                <li key={a.token}>
                  {TOKEN_LABEL[a.token]}: <span className="mono">{a.to}</span> instead of <span className="mono">{a.from}</span> (needs {a.min}:1).
                </li>
              ))}
            </ul>
          </>
        )}
      </div>
    </section>
  );
}
