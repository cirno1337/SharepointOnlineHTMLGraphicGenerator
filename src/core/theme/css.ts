import type { ResolvedTheme, ThemeTokens } from './tokens';

/**
 * CSS templates use `__TOKEN__` placeholders. For the classic theme every placeholder resolves to the exact v0.5
 * literal, so classic exports stay byte-identical (tests/theme-golden.test.ts).
 */
export function applyTokens(template: string, t: ThemeTokens): string {
  const map: Record<string, string> = {
    __ACCENT__: t.accent,
    __ACCENT_END__: t.accentEnd,
    __ON_ACCENT__: t.onAccent,
    __BG__: t.bg,
    __CANVAS__: t.canvas,
    __INK__: t.ink,
    __MUTED__: t.muted,
    __LINE__: t.line,
    __SURFACE__: t.surface,
    __SUBTLE__: t.subtle,
    __ACCENT_SOFT__: t.accentSoft,
    __LINK__: t.link,
    __LINK_SCRIM__: t.linkOnScrim,
    __MUTED_SCRIM__: t.mutedOnScrim,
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
  live?: boolean;
  linkCards?: boolean;
  accordion?: boolean;
  calloutTones?: boolean;
}

/** The categorical status colours of data cards (`.sphs-accent-N` in DATA_CSS); non-classic themes use tokens for the first four. */
const CARD_ACCENTS = ['#0f6cbd', '#0b6a0b', '#8a5a00', '#a4262c', '#5c2e91', '#005b70', '#4a4a4a'];
const ELEVATION = '0 1px 2px rgba(0,0,0,.08),0 2px 8px rgba(0,0,0,.06)';

/**
 * Rules added only for non-classic themes (appended last so they win over the base rules with equal specificity).
 * Constants only: no url(), no @import, no @font-face, no colour functions.
 *
 * Accent strips: a thick border-left on a rounded box tapers into hook-shaped corners. Non-classic themes draw the
 * strip as an inset shadow over a uniform 1px border instead; KPI cards drop the strip entirely (clean card + icon).
 */
export function themeExtraCss(theme: ResolvedTheme, use: ThemeCssUse): string {
  if (theme.pureClassic) return '';
  const t = theme.tokens;
  const striped = ['.sphs-kpi', '.sphs-callout', ...(use.data ? ['.sphs-card'] : []), ...(use.timelines ? ['.sphs-timeline__step'] : [])].join(',');
  const raised = [striped, ...(use.data ? ['.sphs-data-state'] : []), ...(use.linkCards ? ['.sphs-linkcard'] : []), ...(use.accordion ? ['.sphs-accordion__item'] : [])].join(',');
  const elevation = t.surfaceStyle === 'elevated' ? ELEVATION : '0 0 0 transparent';
  const rules = [
    `:root{--sphs-elev:${elevation}}`,
    `h1,h2,h3{font-family:${t.headingFont};font-weight:${t.headingWeight}}`,
    `a:hover{color:${t.ink}}`,
  ];
  if (t.canvas !== t.bg) rules.push(`body{background:${t.canvas}}`, `table{background:${t.bg}}`);
  if (!t.h1Rule) rules.push('h1{border-bottom:0;padding-bottom:0}');
  // A straight ::before strip clipped by the rounded corners (overflow:hidden); an inset shadow would follow the
  // inner radius and bend into "(" hooks.
  rules.push(`${striped}{position:relative;overflow:hidden;border-left-width:1px;border-left-color:var(--line)}`);
  rules.push(`${striped.split(',').map((s) => `${s}::before`).join(',')}{content:"";position:absolute;inset:0 auto 0 0;width:4px;background:var(--sphs-strip,transparent)}`);
  rules.push(`${raised}{box-shadow:var(--sphs-elev)}`);
  // KPI cards in a multi-column row share one height (the base rule aligns a KPI to the start)
  if (use.sections) rules.push('.sphs-section--columns-2>.sphs-kpi,.sphs-section--columns-3>.sphs-kpi,.sphs-section--grid>.sphs-kpi{align-self:stretch}');
  rules.push(`.sphs-callout{--sphs-strip:var(--accent)}.sphs-callout--warning{--sphs-strip:${t.warning}}.sphs-callout--success{--sphs-strip:${t.success}}`);
  if (use.calloutTones) rules.push(`.sphs-callout--error{--sphs-strip:${t.danger}}.sphs-callout--neutral{--sphs-strip:var(--line)}`);
  if (use.live) rules.push(`.sphs-live--warning{--sphs-strip:${t.warning}}.sphs-live--critical{--sphs-strip:${t.danger}}`);
  if (use.data) {
    // v0.8 (D-055): status strips follow the theme tokens (accent, success, warning, danger) instead of fixed colours;
    // the classic theme never reaches this function, so its DATA_CSS stays byte-identical
    const accents = [t.accent, t.success, t.warning, t.danger, CARD_ACCENTS[4], CARD_ACCENTS[5], t.muted];
    rules.push(accents.map((c, i) => `.sphs-card.sphs-accent-${i}{--sphs-strip:${c}}`).join(''));
    // the status pill uses the KPI badge tokens
    rules.push(`.sphs-card__status{color:${t.muted}}`);
  }
  if (use.timelines) rules.push(`.sphs-timeline__step--complete{--sphs-strip:${t.success}}.sphs-timeline__step--in-progress{--sphs-strip:var(--accent)}.sphs-timeline__step--blocked{--sphs-strip:${t.danger}}`);
  if (use.sections) {
    rules.push(`.sphs-section--border-subtle{box-shadow:var(--sphs-elev)}`);
    rules.push(`.sphs-section--border-accent{border-top-width:1px;border-top-color:var(--line);box-shadow:inset 0 4px 0 var(--accent),var(--sphs-elev)}`);
    if (t.canvas !== t.bg) rules.push(`.sphs-section--bg-none.sphs-section--border-subtle,.sphs-section--bg-none.sphs-section--border-accent{background:${t.bg}}`);
  }
  if (t.surfaceStyle === 'elevated') rules.push(`.sphs-kpi,.sphs-callout{background:${t.bg}}`);
  else if (t.surfaceStyle === 'flat') {
    rules.push(`${raised}{border-color:transparent}`);
    // without borders, cards that default to the page background need a fill to stay distinguishable
    const filled = [...(use.data ? ['.sphs-card'] : []), ...(use.timelines ? ['.sphs-timeline__step'] : []), ...(use.linkCards ? ['.sphs-linkcard'] : []), ...(use.accordion ? ['.sphs-accordion__item'] : [])];
    if (filled.length) rules.push(`${filled.join(',')}{background:${t.surface}}`);
  }
  if (t.preset === 'contrast') rules.push('a{text-decoration-thickness:2px;text-underline-offset:2px}');
  return rules.join('\n');
}
