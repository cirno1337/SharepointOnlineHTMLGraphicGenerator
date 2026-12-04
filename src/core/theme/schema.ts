import { z } from 'zod';
import { CHART_PALETTES } from '../data/binding';

/**
 * Page theme (v0.6, D-040). Every field is optional: an absent `theme` (all projects saved before v0.6) and an absent
 * field mean "the preset's default", and the `classic` preset reproduces the v0.5 export byte for byte (D-039).
 */
export const THEME_PRESETS = ['classic', 'fluent-light', 'slate', 'teal', 'warm', 'contrast'] as const;
export type ThemePreset = (typeof THEME_PRESETS)[number];

/** System font stacks only: nothing is downloaded, so no font-src and no external resource. */
export const FONT_STACKS = ['segoe', 'system', 'humanist', 'geometric', 'serif'] as const;
export type FontStack = (typeof FONT_STACKS)[number];

export const THEME_RADII = ['none', 'small', 'medium', 'large'] as const;
export const SURFACE_STYLES = ['flat', 'outlined', 'elevated'] as const;
export const THEME_DENSITIES = ['compact', 'comfortable', 'spacious'] as const;

/**
 * Unknown values (a project from a newer Studio, or a hand-edited file) fall back to the preset default instead of
 * failing the whole project load. Only enum constants ever reach the CSS, never the raw value.
 */
export const ThemeSchema = z.object({
  preset: z.enum(THEME_PRESETS).catch('classic').default('classic'),
  font: z.enum(FONT_STACKS).optional().catch(undefined),
  headingFont: z.enum(FONT_STACKS).optional().catch(undefined),
  radius: z.enum(THEME_RADII).optional().catch(undefined),
  surfaceStyle: z.enum(SURFACE_STYLES).optional().catch(undefined),
  density: z.enum(THEME_DENSITIES).optional().catch(undefined),
  /** Default palette for charts that do not choose their own. */
  chartPalette: z.enum(CHART_PALETTES).optional().catch(undefined),
});
export type Theme = z.infer<typeof ThemeSchema>;

/** The theme new projects and v0.6 templates start with (owner decision, 2026-12-04). Legacy projects stay classic. */
export const NEW_PROJECT_THEME: Theme = { preset: 'fluent-light' };
