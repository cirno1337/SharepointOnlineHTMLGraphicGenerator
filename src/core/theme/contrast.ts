/**
 * WCAG 2.x contrast maths (relative luminance and contrast ratio) and the colour helpers the theme engine uses to
 * derive tokens. Pure functions on #rrggbb strings; no CSS colour functions (color-mix, oklch) are ever emitted, so
 * the export only depends on plain hex values.
 */

export type Rgb = readonly [number, number, number];

const HEX = /^#(?:[0-9a-fA-F]{6}|[0-9a-fA-F]{3})$/;

export function isHex(v: string): boolean {
  return HEX.test(v);
}

/** Accepts #rrggbb and the short #rgb form (classic keeps v0.5's literal `#fff`). */
export function parseHex(hex: string): Rgb {
  if (!HEX.test(hex)) throw new Error(`Not a hex colour: ${hex.slice(0, 20)}`);
  const full = hex.length === 4 ? `#${hex[1]}${hex[1]}${hex[2]}${hex[2]}${hex[3]}${hex[3]}` : hex;
  return [parseInt(full.slice(1, 3), 16), parseInt(full.slice(3, 5), 16), parseInt(full.slice(5, 7), 16)];
}

export function toHex([r, g, b]: Rgb): string {
  const h = (n: number) => Math.round(Math.min(255, Math.max(0, n))).toString(16).padStart(2, '0');
  return `#${h(r)}${h(g)}${h(b)}`;
}

/** WCAG 2.x relative luminance (sRGB). */
export function luminance(hex: string): number {
  const lin = (c: number) => {
    const s = c / 255;
    return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  };
  const [r, g, b] = parseHex(hex);
  return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
}

/** WCAG contrast ratio, 1..21. */
export function contrastRatio(a: string, b: string): number {
  const la = luminance(a);
  const lb = luminance(b);
  const [hi, lo] = la > lb ? [la, lb] : [lb, la];
  return (hi + 0.05) / (lo + 0.05);
}

/** Linear mix in sRGB: t = 0 gives `a`, t = 1 gives `b`. */
export function mix(a: string, b: string, t: number): string {
  const x = parseHex(a);
  const y = parseHex(b);
  return toHex([x[0] + (y[0] - x[0]) * t, x[1] + (y[1] - x[1]) * t, x[2] + (y[2] - x[2]) * t]);
}

/** Text thresholds (WCAG 1.4.3) and the non-text threshold (WCAG 1.4.11). */
export const AA_TEXT = 4.5;
export const AA_LARGE_TEXT = 3;
export const AA_NON_TEXT = 3;

/**
 * Returns `color` if it reaches `min` against every background; otherwise the closest colour (mixed toward black on
 * light backgrounds, toward white on dark ones) that does. `adjusted` tells the author the guard changed something.
 */
export function ensureContrast(color: string, backgrounds: readonly string[], min: number): { color: string; adjusted: boolean } {
  const ok = (c: string) => backgrounds.every((bg) => contrastRatio(c, bg) >= min);
  if (ok(color)) return { color, adjusted: false };
  const darkBg = backgrounds.every((bg) => luminance(bg) < 0.18);
  const target = darkBg ? '#ffffff' : '#000000';
  for (let i = 1; i <= 100; i += 1) {
    const c = mix(color, target, i / 100);
    if (ok(c)) return { color: c, adjusted: true };
  }
  return { color: target, adjusted: true };
}

/** Black or white, whichever reads better on `bg` (used for text on accent fills). */
export function readableOn(bg: string): string {
  return contrastRatio('#ffffff', bg) >= contrastRatio('#000000', bg) ? '#ffffff' : '#000000';
}

/** Worst-case composite under the light image scrim (rgba(255,255,255,.9) over black); text is guarded against it. */
export const LIGHT_SCRIM_WORST = '#e6e6e6';
