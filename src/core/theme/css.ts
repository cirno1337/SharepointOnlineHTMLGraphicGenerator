import type { ResolvedTheme, ThemeTokens } from './tokens';

/**
 * CSS templates use `__TOKEN__` placeholders. For the classic theme every placeholder resolves to the exact v0.5
 * literal, so classic exports stay byte-identical (tests/theme-golden.test.ts).
 */
export function applyTokens(template: string, t: ThemeTokens): string {
  const map: Record<string, string> = {
    __ACCENT__: t.accent,
    __ON_ACCENT__: t.onAccent,
    __BG__: t.bg,
    __INK__: t.ink,
    __MUTED__: t.muted,
    __LINE__: t.line,
    __SURFACE__: t.surface,
    __SUBTLE__: t.subtle,
    __ACCENT_SOFT__: t.accentSoft,
    __LINK__: t.link,
    __FOCUS__: t.focus,
    __CONTROL__: t.control,
    __WARNING__: t.warning,
    __SUCCESS__: t.success,
    __DANGER__: t.danger,
    __FONT__: t.font,
    __R__: t.radius,
    __RL__: t.radiusLarge,
    __MAIN_PAD__: t.mainPadding,
    __MAIN_GAP__: t.mainGap,
  };
  return template.replace(/__[A-Z_]+__/g, (m) => map[m] ?? m);
}

/** Which optional CSS blocks the page uses, so theme rules only name classes that exist on the page. */
export interface ThemeCssUse {
  data: boolean;
  sections: boolean;
  timelines: boolean;
}

/**
 * Rules added only for non-classic themes (appended last so they win over the base rules with equal specificity).
 * Constants only: no url(), no @import, no @font-face, no colour functions.
 */
export function themeExtraCss(theme: ResolvedTheme, use: ThemeCssUse): string {
  if (theme.pureClassic) return '';
  const t = theme.tokens;
  const cardLike = ['.sphs-kpi', '.sphs-callout', ...(use.data ? ['.sphs-card', '.sphs-data-state'] : []), ...(use.timelines ? ['.sphs-timeline__step'] : [])].join(',');
  const framedSections = use.sections ? ',.sphs-section--border-subtle,.sphs-section--border-accent' : '';
  const rules = [`h1,h2,h3{font-family:${t.headingFont};font-weight:${t.headingWeight}}`, `a:hover{color:${t.ink}}`];
  if (use.sections) rules.push(`.sphs-section--bg-accent{color:${t.ink}}`);
  const CARD_LIKE = cardLike;
  if (t.surfaceStyle === 'elevated') {
    rules.push(`${CARD_LIKE}${framedSections}{box-shadow:0 1px 2px rgba(0,0,0,.08),0 2px 8px rgba(0,0,0,.06)}`);
    rules.push(`.sphs-kpi,.sphs-callout{background:${t.bg}}`);
  } else if (t.surfaceStyle === 'flat') {
    rules.push(`${CARD_LIKE}{border-top-color:transparent;border-right-color:transparent;border-bottom-color:transparent}`);
  }
  if (t.preset === 'contrast') rules.push('a{text-decoration-thickness:2px;text-underline-offset:2px}');
  return rules.join('\n');
}
