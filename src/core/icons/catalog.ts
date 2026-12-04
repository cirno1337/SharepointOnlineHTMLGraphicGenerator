import { escapeHtml } from '../export/escape';
import { LUCIDE_ICONS } from './lucide.generated';

/**
 * Curated Lucide icon subset (D-041). Projects store only a name; markup is produced here from static geometry through
 * one fixed SVG template with Lucide's standard stroke attributes. Nothing a user types ever becomes SVG.
 */
export const ICON_NAMES: readonly string[] = Object.freeze(Object.keys(LUCIDE_ICONS).sort());

export function isIconName(name: unknown): name is string {
  return typeof name === 'string' && Object.prototype.hasOwnProperty.call(LUCIDE_ICONS, name);
}

/** Human label for pickers: "triangle-exclamation-point" -> "Triangle exclamation point". */
export function iconLabel(name: string): string {
  const s = name.replace(/-/g, ' ');
  return s.charAt(0).toUpperCase() + s.slice(1);
}

const NUM = /^-?(?:\d+(?:\.\d+)?|\.\d+)$/;
const SAFE: Record<string, Record<string, RegExp>> = {
  path: { d: /^[MmLlHhVvCcSsQqTtAaZz0-9.,\s-]+$/ },
  circle: { cx: NUM, cy: NUM, r: NUM },
  ellipse: { cx: NUM, cy: NUM, rx: NUM, ry: NUM },
  rect: { x: NUM, y: NUM, width: NUM, height: NUM, rx: NUM, ry: NUM },
  line: { x1: NUM, y1: NUM, x2: NUM, y2: NUM },
  polyline: { points: /^[0-9.,\s-]+$/ },
  polygon: { points: /^[0-9.,\s-]+$/ },
};

function shape([tag, attrs]: readonly [string, Readonly<Record<string, string>>]): string {
  const allow = SAFE[tag];
  if (!allow) return '';
  const parts: string[] = [];
  for (const [k, v] of Object.entries(attrs)) {
    const re = k === 'fill' ? /^currentColor$/ : allow[k];
    if (!re || !re.test(v)) return ''; // defense in depth: the generator already enforces this
    parts.push(`${k}="${v}"`);
  }
  return `<${tag} ${parts.join(' ')}/>`;
}

export interface IconOptions {
  /** Extra class names (constants from the exporter only). */
  className?: string;
  /** Accessible name. Without it the icon is decorative (aria-hidden). */
  label?: string;
}

/** Inline SVG for a catalog icon, or '' for an unknown name (validation reports it). */
export function renderIcon(name: string | undefined, opts: IconOptions = {}): string {
  if (!name || !isIconName(name)) return '';
  const cls = `sphs-icon${opts.className ? ` ${opts.className}` : ''}`;
  const a11y = opts.label ? `role="img" aria-label="${escapeHtml(opts.label)}"` : 'aria-hidden="true"';
  const body = (LUCIDE_ICONS[name] ?? []).map(shape).join('');
  return `<svg class="${escapeHtml(cls)}" viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" ${a11y} focusable="false">${body}</svg>`;
}
