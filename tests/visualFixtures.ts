import type { Component, Project } from '../src/core/project';
import type { Theme } from '../src/core/theme/schema';

/** A synthetic page that uses every v0.6 Phase 2 component and extra. No tenant data. */
export function visualShowcase(theme?: Theme, accent = '#0f6cbd'): Project {
  const components: Component[] = [
    {
      id: 'hero',
      type: 'hero',
      title: 'Contoso Employee Hub',
      level: 1,
      eyebrow: 'Human Resources',
      subtitle: 'News, policies and self-service tools for every employee, in one place.',
      cta: [
        { text: 'Start onboarding', href: '/sites/hr/SitePages/Onboarding.aspx' },
        { text: 'Contact HR', href: '/sites/hr/SitePages/Contact.aspx' },
      ],
      background: 'gradient',
      align: 'left',
      icon: 'users',
    },
    {
      id: 'kpis',
      type: 'section',
      title: 'Key figures',
      layout: 'columns-3',
      gap: 'normal',
      maxWidth: 'full',
      align: 'left',
      background: 'none',
      border: 'none',
      padding: 'none',
      children: [
        { id: 'k1', type: 'kpi', label: 'Open requests', value: '42', prefix: '', suffix: '', icon: 'clipboard-list', badge: 'This week', trend: 'down', trendLabel: '-8 vs last week' },
        { id: 'k2', type: 'kpi', label: 'Onboarding completed', value: '87', prefix: '', suffix: '%', icon: 'graduation-cap', progress: 87 },
        { id: 'k3', type: 'kpi', label: 'Satisfaction', value: '4.6', prefix: '', suffix: ' / 5', icon: 'star', trend: 'up', trendLabel: '+0.2 vs Q3' },
      ],
    },
    {
      id: 'split',
      type: 'section',
      title: 'Quick access',
      layout: 'columns-2-1',
      gap: 'normal',
      maxWidth: 'full',
      align: 'left',
      background: 'none',
      border: 'none',
      padding: 'none',
      children: [
        {
          id: 'links',
          type: 'linkCards',
          title: 'Popular links',
          columns: '2',
          items: [
            { title: 'Policies', description: 'Handbook and procedures.', href: '/sites/hr/SitePages/Policies.aspx', icon: 'book-open' },
            { title: 'Benefits', description: 'Health, pension and perks.', href: '/sites/hr/SitePages/Benefits.aspx', icon: 'heart' },
            { title: 'Learning', description: 'Courses and certifications.', href: 'https://learn.microsoft.com/training/', icon: 'graduation-cap' },
            { title: 'IT support', description: 'Get help with devices.', href: '/sites/it/SitePages/Support.aspx', icon: 'life-buoy' },
          ],
        },
        { id: 'c1', type: 'callout', tone: 'info', title: 'Open enrolment', text: 'Benefits enrolment closes on 15 December.', icon: 'calendar-check' },
      ],
    },
    {
      id: 'faq',
      type: 'accordion',
      title: 'Frequently asked questions',
      items: [
        { summary: 'How do I request leave?', body: 'Use the Leave request link in Quick access. Your manager approves it.', open: true },
        { summary: 'Where is the employee handbook?', body: 'Under Policies.' },
        { summary: 'Who do I contact about payroll?', body: 'Email the payroll team from the Contact HR page.' },
      ],
    },
    { id: 'c2', type: 'callout', tone: 'warning', title: 'System maintenance', text: 'The HR portal is unavailable on Saturday from 08:00 to 10:00.', icon: 'triangle-exclamation-point' },
    { id: 'c3', type: 'callout', tone: 'error', text: 'Expense claims submitted after 20 December are paid in January.' },
    { id: 'c4', type: 'callout', tone: 'neutral', title: 'Tip', text: 'Bookmark this page for quick access.', icon: 'lightbulb' },
  ];
  return {
    schemaVersion: 1,
    name: 'Visual showcase',
    page: { title: 'Contoso Employee Hub', lang: 'en', accent, ...(theme ? { theme } : {}), exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}
