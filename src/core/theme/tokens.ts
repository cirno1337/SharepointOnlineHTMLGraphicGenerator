import type { ChartPalette } from '../data/binding';
import { AA_NON_TEXT, AA_TEXT, contrastRatio, ensureContrast, isHex, LIGHT_SCRIM_WORST, mix, readableOn } from './contrast';
import { FONT_STACK_CSS, PRESETS } from './presets';
import type { Theme, ThemePreset } from './schema';

/** Every value the export CSS needs from a theme. All colours are plain hex; all other values are constants. */
export interface ThemeTokens {
  preset: ThemePreset;
  accent: string;
  /** Text colour on an accent fill (hero, primary buttons). Black or white, whichever reaches at least 4.58:1. */
  onAccent: string;
  /** Second gradient stop: darker than the accent under white text, lighter under black text. */
  accentEnd: string;
  bg: string;
  /** Page background (a light tint in some modern presets); equals bg otherwise. */
  canvas: string;
  /** Keep the v0.5 accent rule under h1. */
  h1Rule: boolean;
  ink: string;
  muted: string;
  line: string;
  surface: string;
  subtle: string;
  accentSoft: string;
  link: string;
  /** Link and secondary text inside a light image scrim (guarded against its worst-case composite). */
  linkOnScrim: string;
  mutedOnScrim: string;
  focus: string;
  control: string;
  warning: string;
  success: string;
  danger: string;
  font: string;
  headingFont: string;
  headingWeight: number;
  radius: string;
  radiusLarge: string;
  mainPadding: string;
  mainGap: string;
  surfaceStyle: 'flat' | 'outlined' | 'elevated';
  chartPalette: ChartPalette;
}

/** What the contrast guard changed, so the editor and validator can tell the author. */
export interface ThemeAdjustment {
  token: 'link' | 'focus' | 'ink' | 'muted' | 'accentSoft' | 'control' | 'warning' | 'success' | 'danger';
  from: string;
  to: string;
  min: number;
}

export interface ResolvedTheme {
  tokens: ThemeTokens;
  /** True when the output must be byte-identical to v0.5 (classic preset, no overrides). */
  pureClassic: boolean;
  adjustments: ThemeAdjustment[];
}

const RADIUS: Record<'none' | 'small' | 'medium' | 'large', [string, string]> = {
  none: ['0', '0'],
  small: ['4px', '6px'],
  medium: ['8px', '12px'],
  large: ['12px', '16px'],
};
const DENSITY: Record<'compact' | 'comfortable' | 'spacious', [string, string]> = {
  compact: ['1rem .75rem 2rem', '.9rem'],
  comfortable: ['1.5rem 1rem 3rem', '1.25rem'],
  spacious: ['2rem 1.25rem 4rem', '1.75rem'],
};

const DEFAULT_ACCENT = '#0f6cbd';

/**
 * Resolves a page theme and accent into tokens. Classic keeps the v0.5 literals untouched. Every other preset derives
 * link, focus and soft-accent colours from the accent and runs the contrast guard, so no preset + accent combination
 * can export text below 4.5:1 or a focus indicator below 3:1 against the page surfaces.
 */
export function resolveTheme(theme: Theme | undefined, accentIn: string): ResolvedTheme {
  const preset: ThemePreset = theme?.preset && PRESETS[theme.preset] ? theme.preset : 'classic';
  const p = PRESETS[preset];
  const accent = isHex(accentIn) && accentIn.length === 7 ? accentIn : DEFAULT_ACCENT;
  const font = theme?.font ?? p.font;
  const headingFont = theme?.headingFont ?? p.headingFont ?? font;
  const radius = theme?.radius ?? p.radius;
  const density = theme?.density ?? p.density;
  const surfaceStyle = theme?.surfaceStyle ?? p.surfaceStyle;
  const chartPalette = theme?.chartPalette ?? p.chartPalette;
  const pureClassic =
    preset === 'classic' && font === p.font && headingFont === p.font && theme?.headingFont === undefined && radius === p.radius && density === p.density && surfaceStyle === p.surfaceStyle && chartPalette === p.chartPalette;

  const adjustments: ThemeAdjustment[] = [];
  const guard = (token: ThemeAdjustment['token'], color: string, bgs: string[], min: number): string => {
    const r = ensureContrast(color, bgs, min);
    if (r.adjusted) adjustments.push({ token, from: color, to: r.color, min });
    return r.color;
  };

  let accentSoft: string;
  let link: string;
  let focus: string;
  let ink = p.ink;
  let muted = p.muted;
  let control = p.control;
  let warning = p.warning;
  let success = p.success;
  let danger = p.danger;
  if (preset === 'classic') {
    // v0.5 literals (D-039): fixed, independent of the accent, and already AA on every classic surface.
    accentSoft = p.accentSoft ?? '#eff6fc';
    link = p.link ?? '#0a4f8f';
    focus = p.focus ?? '#005a9e';
  } else {
    // A soft accent wash that keeps muted text readable: lighten until muted reaches 4.5:1, never darker than 90 % bg.
    accentSoft = mix(accent, p.bg, 0.9);
    for (let t = 0.9; t < 0.99 && contrastRatio(p.muted, accentSoft) < AA_TEXT; t += 0.01) accentSoft = mix(accent, p.bg, t);
    const surfaces = [p.bg, p.canvas ?? p.bg, p.surface, p.subtle, accentSoft];
    ink = guard('ink', p.ink, surfaces, AA_TEXT);
    muted = guard('muted', p.muted, surfaces, AA_TEXT);
    link = guard('link', accent, surfaces, AA_TEXT);
    focus = guard('focus', accent, [p.bg, p.canvas ?? p.bg, p.surface, p.subtle], AA_NON_TEXT);
    control = guard('control', p.control, [p.bg, p.surface], AA_NON_TEXT);
    // status colours are also used as text (KPI trend, badges): text contrast on every card surface
    warning = guard('warning', p.warning, [p.bg, p.canvas ?? p.bg, p.surface, p.subtle], AA_TEXT);
    success = guard('success', p.success, [p.bg, p.canvas ?? p.bg, p.surface, p.subtle], AA_TEXT);
    danger = guard('danger', p.danger, [p.bg, p.canvas ?? p.bg, p.surface, p.subtle], AA_TEXT);
  }
  // Text placed on the light image scrim: silently darkened when needed (a local variant, not a theme change).
  const linkOnScrim = ensureContrast(link, [LIGHT_SCRIM_WORST], AA_TEXT).color;
  const mutedOnScrim = ensureContrast(muted, [LIGHT_SCRIM_WORST], AA_TEXT).color;
  const [r, rl] = RADIUS[radius];
  const [mainPadding, mainGap] = DENSITY[density];
  return {
    pureClassic,
    adjustments,
    tokens: {
      preset,
      accent,
      onAccent: readableOn(accent),
      accentEnd: readableOn(accent) === '#ffffff' ? mix(accent, '#000000', 0.35) : mix(accent, '#ffffff', 0.45),
      bg: p.bg,
      canvas: p.canvas ?? p.bg,
      h1Rule: p.h1Rule,
      ink,
      muted,
      line: p.line,
      surface: p.surface,
      subtle: p.subtle,
      accentSoft,
      link,
      linkOnScrim,
      mutedOnScrim,
      focus,
      control,
      warning,
      success,
      danger,
      font: FONT_STACK_CSS[font],
      headingFont: FONT_STACK_CSS[headingFont],
      headingWeight: p.headingWeight,
      radius: r,
      radiusLarge: rl,
      mainPadding,
      mainGap,
      surfaceStyle,
      chartPalette,
    },
  };
}
