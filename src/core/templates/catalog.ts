import type { DataCardsComponent, DataChartComponent, DataKpiComponent, DataTableComponent } from '../data/binding';
import { buildSnapshot } from '../data/snapshot';
import type { DataSource, StudioRecord } from '../data/types';
import type { PreviewSample } from '../data/viewModel';
import type { Component, LeafComponent, Project, SectionComponent } from '../project';
import { buildBaselineProject } from './baseline';

export type TemplateId =
  | 'technical-preview-demo'
  | 'project-status'
  | 'sharepoint-list-dashboard'
  | 'power-platform-portal'
  | 'employee-onboarding'
  | 'troubleshooting-portal'
  | 'team-hub'
  | 'compatibility-baseline';

export interface TemplateEntry {
  id: TemplateId;
  name: string;
  category: 'Showcase' | 'Dashboard' | 'Portal' | 'Diagnostics';
  description: string;
  featured?: boolean;
}

export const TEMPLATE_CATALOG: readonly TemplateEntry[] = [
  {
    id: 'team-hub',
    name: 'Team / Department Hub',
    category: 'Portal',
    description: 'Modern intranet hub: hero with buttons, KPI row with trends, quick-link cards, news split, FAQ accordion and milestones (Fluent Light theme).',
    featured: true,
  },
  {
    id: 'technical-preview-demo',
    name: 'Technical Preview Demo',
    category: 'Showcase',
    description: 'End-to-end showcase with hero, KPI row, charts, table, cards, link cards, FAQ, timeline and responsive sections using synthetic data.',
  },
  {
    id: 'project-status',
    name: 'Project Status Dashboard',
    category: 'Dashboard',
    description: 'Executive summary with 3-column KPI row, milestone timeline, risks table, and status callout.',
  },
  {
    id: 'sharepoint-list-dashboard',
    name: 'SharePoint List Dashboard',
    category: 'Dashboard',
    description: 'Pre-configured SharePoint List schema with data-bound KPIs, category chart, cards, and table (synthetic snapshot ready to replace).',
  },
  {
    id: 'power-platform-portal',
    name: 'Power Platform Solution Portal',
    category: 'Portal',
    description: 'Solution inventory, environment matrix, ALM release process timeline, and governance links.',
  },
  {
    id: 'employee-onboarding',
    name: 'Employee Onboarding',
    category: 'Portal',
    description: 'Welcome hero, 30/60/90-day onboarding milestones, first-week checklist, and support contacts.',
  },
  {
    id: 'troubleshooting-portal',
    name: 'Troubleshooting Portal',
    category: 'Portal',
    description: 'Service alert callout, known issues & workarounds table, escalation workflow, and self-service links.',
  },
  {
    id: 'compatibility-baseline',
    name: 'SharePoint Compatibility Baseline',
    category: 'Diagnostics',
    description: 'Synthetic diagnostic page for validating SharePoint Online HTML Pages rendering, escaping, CSP, and links.',
  },
];

function syntheticDeliverySource(): { source: DataSource; sample: PreviewSample } {
  const source: DataSource = {
    id: 'ds-demo-delivery',
    displayName: 'Contoso Delivery Tracker (Synthetic)',
    kind: 'sharepoint-list',
    connection: {
      connector: 'schema-import',
      profileAlias: 'synthetic-demo',
      siteAlias: 'con***.sharepoint.com/sites/Delivery',
      listTitle: 'Delivery Initiatives',
    },
    schema: {
      id: 'ds-demo-delivery',
      displayName: 'Contoso Delivery Tracker (Synthetic)',
      sourceKind: 'sharepoint-list',
      refreshedAt: '2026-11-30T09:00:00.000Z',
      fields: [
        { id: 'Title', internalName: 'Title', displayName: 'Initiative', type: 'text', nullable: false, required: true, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'Text' }, system: false, confidence: 'native-schema', warnings: [] },
        { id: 'Phase', internalName: 'Phase', displayName: 'Phase', type: 'choice', nullable: false, required: true, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'Choice' }, system: false, confidence: 'native-schema', warnings: [], metadata: { choices: ['Discovery', 'Build', 'Pilot', 'Rollout'] } },
        { id: 'Status', internalName: 'Status', displayName: 'Status', type: 'choice', nullable: false, required: true, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'Choice' }, system: false, confidence: 'native-schema', warnings: [], metadata: { choices: ['On Track', 'At Risk', 'Completed'] } },
        { id: 'Owner', internalName: 'Owner', displayName: 'Lead', type: 'person', nullable: true, required: false, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'User' }, system: false, confidence: 'native-schema', warnings: [] },
        { id: 'Budget', internalName: 'Budget', displayName: 'Budget (USD)', type: 'currency', nullable: true, required: false, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'Currency' }, system: false, confidence: 'native-schema', warnings: [], metadata: { decimals: 0 } },
        { id: 'DueDate', internalName: 'DueDate', displayName: 'Target Date', type: 'date', nullable: true, required: false, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'DateTime' }, system: false, confidence: 'native-schema', warnings: [] },
        { id: 'Notes', internalName: 'Notes', displayName: 'Summary', type: 'long-text', nullable: true, required: false, readOnly: false, hidden: false, multiple: false, source: { provider: 'sharepoint-list', nativeType: 'Note' }, system: false, confidence: 'native-schema', warnings: [] },
      ],
    },
    fieldSettings: {
      Title: { include: true },
      Phase: { include: true },
      Status: { include: true },
      Owner: { include: true },
      Budget: { include: true },
      DueDate: { include: true },
      Notes: { include: true },
    },
    acceptedSuggestionIds: [],
    rejectedSuggestionIds: [],
  };
  const rows: StudioRecord[] = [
    { id: '1', values: { Title: 'Intranet Navigation Refresh', Phase: 'Rollout', Status: 'On Track', Owner: 'Alex Example', Budget: 42000, DueDate: '2026-12-10', Notes: 'Global header and quick-links rollout across regional hubs.' } },
    { id: '2', values: { Title: 'HR Policy Self-Service', Phase: 'Pilot', Status: 'On Track', Owner: 'Sam Sample', Budget: 28000, DueDate: '2026-12-14', Notes: 'Static-safe onboarding and FAQ pages for new hires.' } },
    { id: '3', values: { Title: 'Vendor Compliance Tracker', Phase: 'Build', Status: 'At Risk', Owner: 'Jordan Taylor', Budget: 65000, DueDate: '2026-12-18', Notes: 'Awaiting regional date format verification in test list.' } },
    { id: '4', values: { Title: 'Quarterly Ops Scorecard', Phase: 'Rollout', Status: 'Completed', Owner: 'Pat Morgan', Budget: 19000, DueDate: '2026-11-22', Notes: 'Published to Site Pages using verified Snapshot binding.' } },
    { id: '5', values: { Title: 'IT Service Desk Portal', Phase: 'Pilot', Status: 'On Track', Owner: 'Casey Lee', Budget: 34000, DueDate: '2026-12-20', Notes: 'Accessible troubleshooting matrix and escalation steps.' } },
    { id: '6', values: { Title: 'Facilities Space Planner', Phase: 'Discovery', Status: 'At Risk', Owner: 'Robin Kim', Budget: 51000, DueDate: '2027-01-08', Notes: 'Schema review complete; confirming read-only field selection.' } },
  ];
  return { source, sample: { fields: ['Title', 'Phase', 'Status', 'Owner', 'Budget', 'DueDate', 'Notes'], rows, partial: false, at: '2026-11-30T09:00:00.000Z' } };
}

function snapOf<T extends DataKpiComponent | DataTableComponent | DataCardsComponent | DataChartComponent>(comp: T, source: DataSource, sample: PreviewSample): T {
  const snap = buildSnapshot(comp, source, sample);
  return { ...comp, binding: { ...comp.binding, mode: 'snapshot', snapshot: { ...snap, confirmedAt: '2026-11-30T09:00:00.000Z', takenAt: '2026-11-30T09:00:00.000Z' } } };
}

function sec(id: string, title: string, layout: SectionComponent['layout'], children: LeafComponent[], extra: Partial<Omit<SectionComponent, 'id' | 'type' | 'title' | 'layout' | 'children'>> = {}): SectionComponent {
  return {
    id,
    type: 'section',
    title,
    layout,
    gap: extra.gap ?? 'normal',
    maxWidth: extra.maxWidth ?? 'wide',
    align: extra.align ?? 'left',
    background: extra.background ?? 'none',
    border: extra.border ?? 'none',
    padding: extra.padding ?? 'normal',
    children,
  };
}

function buildTechnicalPreviewDemo(): Project {
  const { source, sample } = syntheticDeliverySource();
  const kpiTotal = snapOf<DataKpiComponent>({ id: 'tp-k1', type: 'dataKpi', label: 'Total initiatives', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: '0', binding: { dataSourceId: source.id, fields: [], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const kpiOnTrack = snapOf<DataKpiComponent>({ id: 'tp-k2', type: 'dataKpi', label: 'On track', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: '0', binding: { dataSourceId: source.id, fields: [], filters: [{ field: 'Status', op: 'equals', value: 'On Track' }], sorts: [], mode: 'snapshot' } }, source, sample);
  const kpiBudget = snapOf<DataKpiComponent>({ id: 'tp-k3', type: 'dataKpi', label: 'Total portfolio budget', calc: { fn: 'sum', field: 'Budget' }, prefix: '$', suffix: '', emptyText: '$0', binding: { dataSourceId: source.id, fields: ['Budget'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);

  const chartPhase = snapOf<DataChartComponent>({ id: 'tp-ch1', type: 'dataChart', caption: 'Budget by delivery phase', chart: { kind: 'bar', groupBy: 'Phase', agg: 'sum', valueField: 'Budget', order: 'value' }, showTable: true, emptyText: 'No data.', binding: { dataSourceId: source.id, fields: ['Phase', 'Budget'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const chartStatus = snapOf<DataChartComponent>({ id: 'tp-ch2', type: 'dataChart', caption: 'Initiatives by status', chart: { kind: 'doughnut', groupBy: 'Status', agg: 'count', order: 'value' }, showTable: true, emptyText: 'No data.', binding: { dataSourceId: source.id, fields: ['Status'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);

  const table = snapOf<DataTableComponent>({ id: 'tp-tbl', type: 'dataTable', caption: 'Q4 delivery portfolio (synthetic snapshot)', showHeader: true, density: 'comfortable', striped: true, maxRows: 25, emptyText: 'No initiatives.', binding: { dataSourceId: source.id, fields: ['Title', 'Phase', 'Status', 'Owner', 'Budget', 'DueDate'], filters: [], sorts: [{ field: 'DueDate', direction: 'asc' }], mode: 'snapshot' } }, source, sample);

  const cards = snapOf<DataCardsComponent>({ id: 'tp-cards', type: 'dataCards', caption: 'Workstream highlights', titleField: 'Title', subtitleField: 'Phase', bodyField: 'Notes', statusField: 'Status', metaField: 'Owner', columns: 3, density: 'comfortable', statusAccent: true, maxCards: 6, emptyText: 'No cards.', binding: { dataSourceId: source.id, fields: ['Title', 'Phase', 'Notes', 'Status', 'Owner'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);

  const components: Component[] = [
    {
      id: 'tp-hero',
      type: 'hero',
      title: 'Contoso Digital Workplace — Q4 Delivery Hub',
      level: 1,
      eyebrow: 'Q4 delivery portfolio',
      subtitle: 'A v0.6 showcase built with synthetic data: themes, icons, KPIs, accessible SVG charts, snapshot tables, cards and milestones in one self-contained Static Safe page.',
      cta: [
        { text: 'Publishing guidelines', href: '/sites/REPLACE-WITH-SITE/SitePages/Publishing-Guide.aspx' },
        { text: 'Delivery calendar', href: '/sites/REPLACE-WITH-SITE/SitePages/Delivery-Calendar.aspx' },
      ],
      background: 'gradient',
      align: 'left',
      icon: 'rocket',
    },
    sec('tp-kpi-row', 'Key metrics', 'columns-3', [kpiTotal, kpiOnTrack, kpiBudget], { padding: 'none' }),
    sec('tp-charts', 'Portfolio charts', 'columns-2', [chartPhase, chartStatus], { background: 'subtle', border: 'subtle' }),
    { id: 'tp-callout', type: 'callout', tone: 'info', title: 'Static Safe export', icon: 'shield-check', text: 'Static Safe snapshot export: zero external scripts or API calls. To enable client-side search, sorting, and pagination on live SharePoint lists, switch to Experimental Live SharePoint List mode in a flagged build.' },
    sec('tp-table-sec', 'Portfolio table', 'container', [
      { id: 'tp-h-tbl', type: 'heading', level: 2, text: 'Delivery initiatives' },
      table,
    ], { background: 'surface', border: 'subtle' }),
    sec('tp-cards-sec', 'Workstream cards', 'container', [
      { id: 'tp-h-cards', type: 'heading', level: 2, text: 'Workstream highlights' },
      cards,
    ], { padding: 'none' }),
    sec('tp-timeline-sec', 'Release milestones', 'container', [
      { id: 'tp-h-tl', type: 'heading', level: 2, text: 'Release process' },
      {
        id: 'tp-tl',
        type: 'timeline',
        caption: 'Technical Preview publishing workflow',
        steps: [
          { title: 'Schema & field approval', status: 'complete', date: 'Week 1', description: 'Select read-only columns from synthetic or local data sources.' },
          { title: 'Compose responsive sections', status: 'complete', date: 'Week 2', description: 'Arrange KPI rows, charts, tables, and cards with mobile stacking.' },
          { title: 'Accessibility & Export Readiness check', status: 'in-progress', date: 'Week 3', description: 'Verify headings, captions, CSP, and zero data at rest.' },
          { title: 'Upload to SharePoint Site Pages', status: 'pending', date: 'Week 4', description: 'Validate rendering and permissions in the target tenant.' },
        ],
      },
    ], { border: 'subtle' }),
    sec('tp-more', 'Resources and questions', 'columns-2-1', [
      {
        id: 'tp-links',
        type: 'linkCards',
        title: 'Delivery resources',
        columns: '2',
        items: [
          { title: 'Publishing guide', description: 'How pages move to Site Pages.', href: '/sites/REPLACE-WITH-SITE/SitePages/Publishing-Guide.aspx', icon: 'book-open' },
          { title: 'Accessibility checklist', description: 'WCAG 2.1 AA review steps.', href: '/sites/REPLACE-WITH-SITE/SitePages/Accessibility.aspx', icon: 'list-checks' },
          { title: 'Data sources', description: 'Approved lists and owners.', href: '/sites/REPLACE-WITH-SITE/SitePages/Data-Sources.aspx', icon: 'database' },
          { title: 'Microsoft Learn', description: 'SharePoint documentation.', href: 'https://learn.microsoft.com/sharepoint/', icon: 'graduation-cap' },
        ],
      },
      {
        id: 'tp-faq',
        type: 'accordion',
        title: 'Questions',
        items: [
          { summary: 'Is this live data?', body: 'No. Every figure is a confirmed snapshot of synthetic rows embedded in the page.' },
          { summary: 'Does the page run scripts?', body: 'No. Static Safe exports contain no JavaScript at all.' },
        ],
      },
    ], { padding: 'none' }),
    { id: 'tp-stamp', type: 'stamp' },
  ];

  return {
    schemaVersion: 1,
    name: 'Technical Preview Demo',
    page: { title: 'Contoso Q4 Delivery Hub', lang: 'en', accent: '#0f6cbd', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [source], components },
  };
}

function buildProjectStatusTemplate(): Project {
  const components: Component[] = [
    { id: 'ps-hero', type: 'hero', title: 'Project Status Dashboard', level: 1, eyebrow: 'Workspace Modernization', subtitle: 'Weekly executive status summary (synthetic sample data).', cta: [{ text: 'Project charter', href: '/sites/REPLACE-WITH-SITE/SitePages/Charter.aspx' }], background: 'surface', align: 'left', icon: 'chart-column' },
    sec('ps-kpis', 'Metrics', 'columns-3', [
      { id: 'ps-k1', type: 'kpi', label: 'Overall health', value: 'Green', prefix: '', suffix: '', icon: 'circle-check', badge: 'On track' },
      { id: 'ps-k2', type: 'kpi', label: 'Milestones complete', value: '7 / 10', prefix: '', suffix: '', icon: 'flag', progress: 70 },
      { id: 'ps-k3', type: 'kpi', label: 'Open risks', value: '2', prefix: '', suffix: ' items', icon: 'triangle-exclamation-point', trend: 'down', trendLabel: '-1 since last week' },
    ], { padding: 'none' }),
    { id: 'ps-call', type: 'callout', tone: 'success', title: 'On schedule', icon: 'circle-check', text: 'On schedule for pilot launch. Connect an Excel workbook or SharePoint List to replace these manual metrics.' },
    sec('ps-body', 'Details', 'columns-2-1', [
      {
        id: 'ps-tbl',
        type: 'table',
        caption: 'Active workstreams and owners',
        columns: ['Workstream', 'Owner', 'Status', 'Target'],
        rows: [
          ['Information Architecture', 'Alex Example', 'Complete', '2026-11-20'],
          ['Site Pages Templates', 'Sam Sample', 'In progress', '2026-12-04'],
          ['Pilot Readiness', 'Pat Morgan', 'Pending', '2026-12-15'],
        ],
      },
      {
        id: 'ps-tl',
        type: 'timeline',
        caption: 'Delivery milestones',
        steps: [
          { title: 'Kickoff & scope', status: 'complete', date: 'Nov 1', description: 'Confirmed core pages and governance boundaries.' },
          { title: 'Template authoring', status: 'in-progress', date: 'Nov 30', description: 'Reviewing responsive and accessible exports.' },
          { title: 'Tenant pilot', status: 'pending', date: 'Dec 15', description: 'Controlled Site Pages verification.' },
        ],
      },
    ], { padding: 'none' }),
    { id: 'ps-links', type: 'linkCards', title: 'Project resources', columns: '3', items: [
      { title: 'Project charter', description: 'Scope, goals and sponsors.', href: '/sites/REPLACE-WITH-SITE/SitePages/Charter.aspx', icon: 'file-text' },
      { title: 'RAID log', description: 'Risks, actions, issues, decisions.', href: '/sites/REPLACE-WITH-SITE/SitePages/RAID.aspx', icon: 'clipboard-list' },
      { title: 'Steering committee', description: 'Meeting notes and decisions.', href: '/sites/REPLACE-WITH-SITE/SitePages/Steering.aspx', icon: 'users' },
    ] },
    { id: 'ps-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Project Status Dashboard',
    page: { title: 'Project Status Dashboard', lang: 'en', accent: '#334e68', theme: { preset: 'slate' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildSharePointListDashboardTemplate(): Project {
  const { source, sample } = syntheticDeliverySource();
  const k1 = snapOf<DataKpiComponent>({ id: 'sld-k1', type: 'dataKpi', label: 'List items', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: '0', binding: { dataSourceId: source.id, fields: [], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const k2 = snapOf<DataKpiComponent>({ id: 'sld-k2', type: 'dataKpi', label: 'Budget total', calc: { fn: 'sum', field: 'Budget' }, prefix: '$', suffix: '', emptyText: '$0', binding: { dataSourceId: source.id, fields: ['Budget'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const ch = snapOf<DataChartComponent>({ id: 'sld-ch', type: 'dataChart', caption: 'Items by phase', chart: { kind: 'bar', groupBy: 'Phase', agg: 'count' }, showTable: true, emptyText: 'No items.', binding: { dataSourceId: source.id, fields: ['Phase'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const tbl = snapOf<DataTableComponent>({ id: 'sld-tbl', type: 'dataTable', caption: 'List items (synthetic snapshot)', showHeader: true, density: 'comfortable', striped: true, maxRows: 25, emptyText: 'No rows.', binding: { dataSourceId: source.id, fields: ['Title', 'Phase', 'Status', 'Owner', 'DueDate'], filters: [], sorts: [{ field: 'Title', direction: 'asc' }], mode: 'snapshot' } }, source, sample);

  const components: Component[] = [
    { id: 'sld-hero', type: 'hero', title: 'SharePoint List Dashboard', level: 1, subtitle: 'Pre-built dashboard bound to a synthetic SharePoint List schema. Connect your own list in Data sources to refresh or switch export mode.', cta: [], background: 'surface', align: 'left', icon: 'database' },
    sec('sld-kpis', 'Summary KPIs', 'columns-2', [k1, k2], { padding: 'none' }),
    ch,
    tbl,
    { id: 'sld-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'SharePoint List Dashboard',
    page: { title: 'SharePoint List Dashboard', lang: 'en', accent: '#0f6cbd', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [source], components },
  };
}

function buildPowerPlatformPortalTemplate(): Project {
  const components: Component[] = [
    { id: 'pp-hero', type: 'hero', title: 'Power Platform Solution Portal', level: 1, eyebrow: 'Center of Excellence', subtitle: 'Central hub for low-code solutions, environment inventory, ALM deployment stages and maker support (synthetic portal).', cta: [{ text: 'Request a solution', href: '/sites/REPLACE-WITH-SITE/SitePages/CoE-Request.aspx' }, { text: 'Maker guidelines', href: '/sites/REPLACE-WITH-SITE/SitePages/Maker-Guidelines.aspx' }], background: 'gradient', align: 'left', icon: 'workflow' },
    sec('pp-kpis', 'Solution metrics', 'columns-3', [
      { id: 'pp-k1', type: 'kpi', label: 'Managed solutions', value: '14', prefix: '', suffix: '', icon: 'layers', trend: 'up', trendLabel: '+3 this quarter' },
      { id: 'pp-k2', type: 'kpi', label: 'Active makers', value: '38', prefix: '', suffix: '', icon: 'users' },
      { id: 'pp-k3', type: 'kpi', label: 'DLP compliance', value: '100%', prefix: '', suffix: '', icon: 'shield-check', progress: 100 },
    ], { padding: 'none' }),
    { id: 'pp-call', type: 'callout', tone: 'warning', title: 'Production deployments', icon: 'triangle-exclamation-point', text: 'Reminder: All production deployments require managed solutions and security review sign-off.' },
    sec('pp-grid', 'Inventory and ALM', 'columns-2', [
      {
        id: 'pp-tbl',
        type: 'table',
        caption: 'Core solutions',
        columns: ['Solution', 'Owner', 'Tier', 'Environment'],
        rows: [
          ['Expense Approvals', 'Finance Ops', 'Core', 'Production'],
          ['Facility Requests', 'Workplace Team', 'Standard', 'Production'],
          ['Asset Check-in', 'IT Operations', 'Pilot', 'UAT'],
        ],
      },
      {
        id: 'pp-tl',
        type: 'timeline',
        caption: 'ALM promotion stages',
        steps: [
          { title: 'Maker Dev', status: 'complete', date: 'Stage 1', description: 'Build and unit-test unmanaged solution in Dev.' },
          { title: 'Automated Checks & UAT', status: 'in-progress', date: 'Stage 2', description: 'Run Solution Checker and user acceptance testing.' },
          { title: 'Production Release', status: 'pending', date: 'Stage 3', description: 'Deploy managed package with CoE approval.' },
        ],
      },
    ], { padding: 'none' }),
    { id: 'pp-faq', type: 'accordion', title: 'Governance FAQ', items: [
      { summary: 'Which environment should I build in?', body: 'Start in your personal developer environment, then promote through the ALM stages above.' },
      { summary: 'Which connectors may I use?', body: 'Business connectors listed in the DLP policy. Ask the CoE before using others.' },
      { summary: 'Who approves a production release?', body: 'The solution owner and the CoE security reviewer.' },
    ] },
    { id: 'pp-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Power Platform Solution Portal',
    page: { title: 'Power Platform Solution Portal', lang: 'en', accent: '#5c2e91', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildEmployeeOnboardingTemplate(): Project {
  const components: Component[] = [
    { id: 'eo-hero', type: 'hero', title: 'Welcome to Contoso — Employee Onboarding', level: 1, eyebrow: 'Your first 90 days', subtitle: 'A step-by-step guide with milestones, a first-week checklist and the people who can help.', cta: [{ text: 'Start your checklist', href: '/sites/REPLACE-WITH-SITE/SitePages/First-Week.aspx' }, { text: 'Meet your team', href: '/sites/REPLACE-WITH-SITE/SitePages/Team.aspx' }], background: 'gradient', align: 'left', icon: 'graduation-cap' },
    { id: 'eo-call', type: 'callout', tone: 'info', title: 'Need help on day 1?', icon: 'life-buoy', text: 'Need workstation or badge help? Contact your onboarding buddy or open an IT request on Day 1.' },
    sec('eo-main', 'Onboarding plan', 'columns-2', [
      {
        id: 'eo-tl',
        type: 'timeline',
        caption: '30 / 60 / 90-day milestones',
        steps: [
          { title: 'Week 1: Setup & Orientation', status: 'in-progress', date: 'Days 1–5', description: 'Verify account access, complete security basics, and meet your team.' },
          { title: '30 Days: Core Workflows', status: 'pending', date: 'Day 30', description: 'Shadow key team rituals and ship your first starter task.' },
          { title: '90 Days: Full Ownership', status: 'pending', date: 'Day 90', description: 'Lead a sprint goal and share onboarding feedback.' },
        ],
      },
      {
        id: 'eo-tbl',
        type: 'table',
        caption: 'First-week checklist',
        columns: ['Task', 'Owner', 'Due'],
        rows: [
          ['Confirm MFA & email sign-in', 'New Hire', 'Day 1'],
          ['Review team handbook', 'New Hire', 'Day 2'],
          ['1:1 with manager & buddy', 'Manager', 'Day 3'],
          ['Select learning path', 'New Hire', 'Day 5'],
        ],
      },
    ], { padding: 'none' }),
    { id: 'eo-links', type: 'linkCards', title: 'Useful links', columns: 'auto', items: [
      { title: 'People & Benefits', description: 'Handbook, leave and benefits.', href: '/sites/REPLACE-WITH-SITE/SitePages/Benefits.aspx', icon: 'heart' },
      { title: 'IT setup', description: 'Devices, accounts and MFA.', href: '/sites/REPLACE-WITH-SITE/SitePages/IT-Setup.aspx', icon: 'laptop' },
      { title: 'Learning paths', description: 'Courses for your role.', href: '/sites/REPLACE-WITH-SITE/SitePages/Learning.aspx', icon: 'book-open' },
    ] },
    { id: 'eo-faq', type: 'accordion', title: 'New starter questions', items: [
      { summary: 'When do I get my laptop?', body: 'IT prepares it before your first day; collect it at reception.' },
      { summary: 'Who is my onboarding buddy?', body: 'Your manager introduces your buddy on day 1.' },
    ] },
    { id: 'eo-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Employee Onboarding',
    page: { title: 'Employee Onboarding', lang: 'en', accent: '#00666b', theme: { preset: 'teal' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildTroubleshootingPortalTemplate(): Project {
  const components: Component[] = [
    { id: 'tr-hero', type: 'hero', title: 'IT & Workspace Troubleshooting Portal', level: 1, subtitle: 'Self-service diagnostics, known issues and escalation procedures for common workplace tools.', cta: [{ text: 'Submit a ticket', href: '/sites/REPLACE-WITH-SITE/SitePages/Support-Ticket.aspx' }], background: 'surface', align: 'left', icon: 'wrench' },
    { id: 'tr-call', type: 'callout', tone: 'warning', title: 'Active advisory', icon: 'triangle-exclamation-point', text: 'Active advisory: Clear cached browser sessions after password resets before re-opening SharePoint tabs.' },
    {
      id: 'tr-tbl',
      type: 'table',
      caption: 'Known issues and verified workarounds',
      columns: ['Symptom', 'Likely cause', 'Resolution'],
      rows: [
        ['Page shows "Not connected"', 'Session timed out after idle limit', 'Re-open the tab and start a fresh connection'],
        ['External link blocked', 'Domain missing from HTML Field Security', 'Ask site admin to approve destination domain'],
        ['Table clipped on mobile', 'Wide column values', 'Scroll horizontally inside the table region'],
      ],
    },
    {
      id: 'tr-tl',
      type: 'timeline',
      caption: 'Incident escalation workflow',
      steps: [
        { title: 'Check known issues above', status: 'complete', date: 'Self-service', description: 'Confirm whether a documented workaround resolves the symptom.' },
        { title: 'Gather non-sensitive context', status: 'in-progress', date: 'Triage', description: 'Record browser version, page URL path, and timestamp (never tokens or passwords).' },
        { title: 'Submit Service Desk ticket', status: 'pending', date: 'Escalation', description: 'Route to Tier 2 SharePoint support.' },
      ],
    },
    { id: 'tr-links', type: 'linkCards', title: 'Self-service', columns: 'auto', items: [
      { title: 'Reset your password', description: 'Self-service password reset.', href: '/sites/REPLACE-WITH-SITE/SitePages/Password-Reset.aspx', icon: 'key-round' },
      { title: 'Service status', description: 'Current incidents and maintenance.', href: '/sites/REPLACE-WITH-SITE/SitePages/Service-Status.aspx', icon: 'monitor' },
      { title: 'Submit a ticket', description: 'Reach the Service Desk.', href: '/sites/REPLACE-WITH-SITE/SitePages/Support-Ticket.aspx', icon: 'message-square' },
    ] },
    { id: 'tr-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Troubleshooting Portal',
    page: { title: 'Troubleshooting Portal', lang: 'en', accent: '#a4262c', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildTeamHubTemplate(): Project {
  const components: Component[] = [
    { id: 'th-hero', type: 'hero', title: 'Contoso Employee Hub', level: 1, eyebrow: 'Human Resources', subtitle: 'News, policies and self-service tools for every employee, in one place.', cta: [{ text: 'Start onboarding', href: '/sites/REPLACE-WITH-SITE/SitePages/Onboarding.aspx' }, { text: 'Contact HR', href: '/sites/REPLACE-WITH-SITE/SitePages/Contact.aspx' }], background: 'gradient', align: 'left', icon: 'users' },
    sec('th-kpis', 'Key figures', 'columns-3', [
      { id: 'th-k1', type: 'kpi', label: 'Open requests', value: '42', prefix: '', suffix: '', icon: 'clipboard-list', badge: 'This week', trend: 'down', trendLabel: '-8 vs last week' },
      { id: 'th-k2', type: 'kpi', label: 'Onboarding completed', value: '87', prefix: '', suffix: '%', icon: 'graduation-cap', progress: 87 },
      { id: 'th-k3', type: 'kpi', label: 'Satisfaction', value: '4.6', prefix: '', suffix: ' / 5', icon: 'star', trend: 'up', trendLabel: '+0.2 vs Q3' },
    ], { padding: 'none', maxWidth: 'full' }),
    sec('th-quick', 'Quick access', 'columns-2-1', [
      { id: 'th-links', type: 'linkCards', title: 'Popular links', columns: '2', items: [
        { title: 'Policies', description: 'Handbook and procedures.', href: '/sites/REPLACE-WITH-SITE/SitePages/Policies.aspx', icon: 'book-open' },
        { title: 'Benefits', description: 'Health, pension and perks.', href: '/sites/REPLACE-WITH-SITE/SitePages/Benefits.aspx', icon: 'heart' },
        { title: 'Learning', description: 'Courses and certifications.', href: 'https://learn.microsoft.com/training/', icon: 'graduation-cap' },
        { title: 'IT support', description: 'Get help with devices.', href: '/sites/REPLACE-WITH-SITE/SitePages/IT-Support.aspx', icon: 'life-buoy' },
      ] },
      { id: 'th-enrol', type: 'callout', tone: 'info', title: 'Open enrolment', icon: 'calendar-check', text: 'Benefits enrolment closes on 15 December.' },
    ], { padding: 'none', maxWidth: 'full' }),
    { id: 'th-news-h', type: 'heading', level: 2, text: 'Latest news' },
    sec('th-news', 'Latest news', 'columns-2-1', [
      { id: 'th-news-text', type: 'text', text: 'Hybrid work guidelines were updated this month. The new guidance covers office days, desk booking and how to request equipment for home. Read the summary and talk to your manager about what changes for your team.' },
      { id: 'th-news-tip', type: 'callout', tone: 'neutral', title: 'Tip', icon: 'lightbulb', text: 'Bookmark this page for quick access.' },
    ], { padding: 'none', maxWidth: 'full' }),
    { id: 'th-faq', type: 'accordion', title: 'Frequently asked questions', items: [
      { summary: 'How do I request leave?', body: 'Use the Leave request link in Popular links. Your manager approves it.', open: true },
      { summary: 'Where is the employee handbook?', body: 'Under Policies.' },
      { summary: 'Who do I contact about payroll?', body: 'Email the payroll team from the Contact HR page.' },
    ] },
    { id: 'th-tl', type: 'timeline', caption: 'Year-end milestones', steps: [
      { title: 'Performance reviews', status: 'complete', date: 'November', description: 'Self-assessments and manager reviews.' },
      { title: 'Benefits enrolment', status: 'in-progress', date: 'Until 15 December', description: 'Choose next year\'s benefits.' },
      { title: 'Holiday schedule', status: 'pending', date: 'December', description: 'Office closures are published in the calendar.' },
    ] },
    { id: 'th-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Team / Department Hub',
    page: { title: 'Contoso Employee Hub', lang: 'en', accent: '#0f6cbd', theme: { preset: 'fluent-light' }, exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

export function buildTemplateProject(id: TemplateId): Project {
  switch (id) {
    case 'team-hub':
      return buildTeamHubTemplate();
    case 'technical-preview-demo':
      return buildTechnicalPreviewDemo();
    case 'project-status':
      return buildProjectStatusTemplate();
    case 'sharepoint-list-dashboard':
      return buildSharePointListDashboardTemplate();
    case 'power-platform-portal':
      return buildPowerPlatformPortalTemplate();
    case 'employee-onboarding':
      return buildEmployeeOnboardingTemplate();
    case 'troubleshooting-portal':
      return buildTroubleshootingPortalTemplate();
    case 'compatibility-baseline':
      return buildBaselineProject();
  }
}
