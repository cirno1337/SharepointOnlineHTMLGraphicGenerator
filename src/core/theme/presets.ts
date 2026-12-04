import type { ChartPalette } from '../data/binding';
import type { FontStack, ThemePreset } from './schema';

/** Plain hex values per preset. Text colours are checked by tests/theme.test.ts against every surface. */
export interface PresetDef {
  label: string;
  description: string;
  /** Applied to page.accent by the editor when the author picks this preset (the author can change it after). */
  suggestedAccent: string;
  bg: string;
  ink: string;
  muted: string;
  line: string;
  surface: string;
  subtle: string;
  /** Fixed in classic (v0.5 value); derived from the accent in every other preset. */
  accentSoft: string | null;
  /** Fixed in classic (v0.5 values); derived from the accent and contrast-guarded in every other preset. */
  link: string | null;
  focus: string | null;
  control: string;
  warning: string;
  success: string;
  danger: string;
  font: FontStack;
  radius: 'none' | 'small' | 'medium' | 'large';
  surfaceStyle: 'flat' | 'outlined' | 'elevated';
  density: 'compact' | 'comfortable' | 'spacious';
  chartPalette: ChartPalette;
  headingWeight: 600 | 700;
  /** Heading font when the author does not pick one (defaults to the body font). */
  headingFont?: FontStack;
  /** Page background behind the content; a light tint lets white elevated cards stand out. Defaults to bg. */
  canvas?: string;
  /** Heavy accent rule under the h1 (v0.5 look). Modern presets drop it. */
  h1Rule: boolean;
}

export const PRESETS: Record<ThemePreset, PresetDef> = {
  classic: {
    label: 'Classic',
    description: 'The original Studio look (v0.5). Kept for existing pages.',
    suggestedAccent: '#0f6cbd',
    bg: '#fff',
    ink: '#1b1b1b',
    muted: '#4a4a4a',
    line: '#c8c6c4',
    surface: '#f3f2f1',
    subtle: '#faf9f8',
    accentSoft: '#eff6fc',
    link: '#0a4f8f',
    focus: '#005a9e',
    control: '#616161',
    warning: '#8a5a00',
    success: '#0b6a0b',
    danger: '#a4262c',
    font: 'segoe',
    radius: 'small',
    surfaceStyle: 'outlined',
    density: 'comfortable',
    chartPalette: 'default',
    headingWeight: 600,
    h1Rule: true,
  },
  'fluent-light': {
    label: 'Fluent Light',
    description: 'Clean Microsoft 365 look: soft greys, rounded cards, gentle shadows.',
    suggestedAccent: '#0f6cbd',
    bg: '#ffffff',
    ink: '#242424',
    muted: '#5c5c5c',
    line: '#d1d1d1',
    surface: '#f5f5f5',
    subtle: '#ffffff',
    accentSoft: null,
    link: null,
    focus: null,
    control: '#616161',
    warning: '#835b00',
    success: '#0e700e',
    danger: '#b10e1c',
    font: 'segoe',
    radius: 'medium',
    surfaceStyle: 'elevated',
    density: 'comfortable',
    chartPalette: 'default',
    headingWeight: 600,
    canvas: '#f3f3f3',
    h1Rule: false,
  },
  slate: {
    label: 'Slate',
    description: 'Cool blue-grey neutrals for reports and dashboards.',
    suggestedAccent: '#334e68',
    bg: '#ffffff',
    ink: '#1f2933',
    muted: '#52606d',
    line: '#cbd2d9',
    surface: '#eaeff5',
    subtle: '#ffffff',
    accentSoft: null,
    link: null,
    focus: null,
    control: '#616e7c',
    warning: '#8a5a00',
    success: '#0b6a0b',
    danger: '#a4262c',
    font: 'system',
    radius: 'small',
    surfaceStyle: 'outlined',
    density: 'comfortable',
    chartPalette: 'ocean',
    headingWeight: 700,
    canvas: '#f4f6f9',
    h1Rule: false,
  },
  teal: {
    label: 'Teal',
    description: 'Fresh teal accents for portals and onboarding pages.',
    suggestedAccent: '#00666b',
    bg: '#ffffff',
    ink: '#14262a',
    muted: '#4b5f63',
    line: '#c5d5d7',
    surface: '#eef5f5',
    subtle: '#f7fbfb',
    accentSoft: null,
    link: null,
    focus: null,
    control: '#5f7377',
    warning: '#8a5a00',
    success: '#0b6a0b',
    danger: '#a4262c',
    font: 'humanist',
    radius: 'medium',
    surfaceStyle: 'outlined',
    density: 'comfortable',
    chartPalette: 'ocean',
    headingWeight: 600,
    h1Rule: false,
  },
  warm: {
    label: 'Warm',
    description: 'Warm sand neutrals with a copper accent for news and culture pages.',
    suggestedAccent: '#a33b00',
    bg: '#fffdfa',
    ink: '#2b2118',
    muted: '#5e5246',
    line: '#ddd3c7',
    surface: '#f7f1ea',
    subtle: '#fcf8f3',
    accentSoft: null,
    link: null,
    focus: null,
    control: '#6f6254',
    warning: '#7a5000',
    success: '#2f6b0b',
    danger: '#a4262c',
    font: 'humanist',
    radius: 'large',
    surfaceStyle: 'flat',
    density: 'spacious',
    chartPalette: 'earth',
    headingWeight: 700,
    headingFont: 'serif',
    h1Rule: true,
  },
  contrast: {
    label: 'High contrast',
    description: 'Maximum legibility: black text, strong borders, underlined links.',
    suggestedAccent: '#0b3d91',
    bg: '#ffffff',
    ink: '#000000',
    muted: '#262626',
    line: '#595959',
    surface: '#f2f2f2',
    subtle: '#fafafa',
    accentSoft: null,
    link: null,
    focus: null,
    control: '#000000',
    warning: '#6b4500',
    success: '#085208',
    danger: '#8e1c22',
    font: 'system',
    radius: 'small',
    surfaceStyle: 'outlined',
    density: 'comfortable',
    chartPalette: 'high-contrast',
    headingWeight: 700,
    h1Rule: true,
  },
};

/** System font stacks (no downloads). Names only; every value is a constant, never author input. */
export const FONT_STACK_CSS: Record<FontStack, string> = {
  segoe: '"Segoe UI",system-ui,-apple-system,Arial,sans-serif',
  system: 'system-ui,-apple-system,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif',
  humanist: '"Segoe UI Variable Text","Segoe UI",Seravek,"Gill Sans Nova",Ubuntu,Calibri,"DejaVu Sans",sans-serif',
  geometric: 'Avenir,Montserrat,Corbel,"URW Gothic","Segoe UI",sans-serif',
  serif: 'Charter,"Bitstream Charter","Sitka Text",Cambria,Georgia,serif',
};

export const FONT_LABELS: Record<FontStack, string> = {
  segoe: 'Segoe UI (Microsoft 365)',
  system: 'System UI',
  humanist: 'Humanist sans',
  geometric: 'Geometric sans',
  serif: 'Serif (Charter / Cambria)',
};
