import { newId, type Component, type LeafComponent, type SectionComponent } from '../project';

/**
 * Section presets (v0.6 Phase 4): one-click blocks built only from existing components, with synthetic placeholder
 * content and REPLACE-WITH links. Every preset passes validation on its own; the hero uses h2 when the page already
 * has an h1, so inserting a preset never creates a duplicate page heading.
 */
export type SectionPresetId = 'hero-cta' | 'kpi-row' | 'quick-links' | 'faq' | 'split-2-1' | 'timeline';

export interface SectionPreset {
  id: SectionPresetId;
  name: string;
  description: string;
  icon: string;
}

export const SECTION_PRESETS: readonly SectionPreset[] = [
  { id: 'hero-cta', name: 'Hero banner + CTA', description: 'A page banner with a title, subtitle and two buttons.', icon: 'sparkles' },
  { id: 'kpi-row', name: 'KPI summary row', description: 'Three key figures with icons, a trend and a progress bar.', icon: 'chart-column' },
  { id: 'quick-links', name: 'Quick links grid', description: 'A heading and four link cards with icons.', icon: 'link' },
  { id: 'faq', name: 'FAQ accordion', description: 'A heading and three expandable questions.', icon: 'circle-question-mark' },
  { id: 'split-2-1', name: '2:1 highlight split', description: 'A main story next to a highlighted side note.', icon: 'layout-dashboard' },
  { id: 'timeline', name: 'Milestone timeline', description: 'A heading and a four-step process timeline.', icon: 'calendar-check' },
];

const LINK = (page: string) => `/sites/REPLACE-WITH-SITE/SitePages/${page}.aspx`;

function section(title: string, layout: SectionComponent['layout'], children: LeafComponent[], extra: Partial<SectionComponent> = {}): SectionComponent {
  return { id: newId(), type: 'section', title, layout, gap: 'normal', maxWidth: 'full', align: 'left', background: 'none', border: 'none', padding: 'none', children, ...extra };
}

export function buildSectionPreset(id: SectionPresetId, opts: { hasH1: boolean }): Component[] {
  switch (id) {
    case 'hero-cta':
      return [
        {
          id: newId(),
          type: 'hero',
          title: 'Welcome to the team site',
          level: opts.hasH1 ? 2 : 1,
          eyebrow: 'Team portal',
          subtitle: 'News, guides and the tools we use every day, in one place.',
          cta: [
            { text: 'Get started', href: LINK('Start') },
            { text: 'Contact us', href: LINK('Contact') },
          ],
          background: 'gradient',
          align: 'left',
          icon: 'sparkles',
        },
      ];
    case 'kpi-row':
      return [
        section('Key figures', 'columns-3', [
          { id: newId(), type: 'kpi', label: 'Open requests', value: '42', prefix: '', suffix: '', icon: 'clipboard-list', trend: 'down', trendLabel: '-8 vs last week' },
          { id: newId(), type: 'kpi', label: 'Completed this quarter', value: '87', prefix: '', suffix: '%', icon: 'circle-check', progress: 87 },
          { id: newId(), type: 'kpi', label: 'Satisfaction', value: '4.6', prefix: '', suffix: ' / 5', icon: 'star', trend: 'up', trendLabel: '+0.2 vs last quarter' },
        ]),
      ];
    case 'quick-links':
      return [
        section('Quick links', 'stack', [
          { id: newId(), type: 'heading', level: 2, text: 'Quick links' },
          {
            id: newId(),
            type: 'linkCards',
            columns: 'auto',
            items: [
              { title: 'Policies', description: 'Guidelines and procedures.', href: LINK('Policies'), icon: 'book-open' },
              { title: 'Support', description: 'Get help from the service desk.', href: LINK('Support'), icon: 'life-buoy' },
              { title: 'Calendar', description: 'Events and deadlines.', href: LINK('Calendar'), icon: 'calendar' },
              { title: 'Documents', description: 'Templates and shared files.', href: LINK('Documents'), icon: 'folder' },
            ],
          },
        ]),
      ];
    case 'faq':
      return [
        section('Frequently asked questions', 'stack', [
          { id: newId(), type: 'heading', level: 2, text: 'Frequently asked questions' },
          {
            id: newId(),
            type: 'accordion',
            items: [
              { summary: 'Who can see this page?', body: 'Everyone with access to this SharePoint site.' },
              { summary: 'How do I request a change?', body: 'Contact the page owner listed at the bottom of the page.' },
              { summary: 'How often is it updated?', body: 'The content is reviewed every month.' },
            ],
          },
        ]),
      ];
    case 'split-2-1':
      return [
        { id: newId(), type: 'heading', level: 2, text: 'Highlights' },
        section('Highlights', 'columns-2-1', [
          { id: newId(), type: 'text', text: 'Write the main story here: what changed, why it matters and what readers should do next. Keep paragraphs short so the page stays easy to scan on a phone.' },
          { id: newId(), type: 'callout', tone: 'info', title: 'Good to know', text: 'Use the side column for a deadline, a contact or a short tip.', icon: 'lightbulb' },
        ]),
      ];
    case 'timeline':
      return [
        { id: newId(), type: 'heading', level: 2, text: 'Milestones' },
        {
          id: newId(),
          type: 'timeline',
          caption: 'Project milestones',
          steps: [
            { title: 'Plan', status: 'complete', date: 'Week 1', description: 'Agree on scope and owners.' },
            { title: 'Build', status: 'in-progress', date: 'Week 2-3', description: 'Create the pages and content.' },
            { title: 'Review', status: 'pending', date: 'Week 4', description: 'Accessibility and content review.' },
            { title: 'Publish', status: 'pending', date: 'Week 5', description: 'Upload to Site Pages and announce.' },
          ],
        },
      ];
  }
}
