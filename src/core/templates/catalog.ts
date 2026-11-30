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
    id: 'technical-preview-demo',
    name: 'Technical Preview Demo',
    category: 'Showcase',
    description: 'End-to-end showcase with hero, KPI row, charts, table, cards, timeline, callout, and responsive sections using synthetic data.',
    featured: true,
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
    sec('tp-hero', 'Hero banner', 'container', [
      { id: 'tp-h1', type: 'heading', level: 1, text: 'Contoso Digital Workplace — Q4 Delivery Hub' },
      { id: 'tp-intro', type: 'text', text: 'Technical Preview v0.5 showcase built with synthetic data. Demonstrates responsive multi-column sections, KPIs, accessible SVG charts, snapshot data tables, cards, and process milestones in a self-contained Static Safe HTML page.' },
      { id: 'tp-hero-link', type: 'link', text: 'Site Pages publishing guidelines (placeholder)', href: '/sites/REPLACE-WITH-SITE/SitePages/Publishing-Guide.aspx' },
    ], { background: 'accent', border: 'accent', padding: 'spacious' }),
    sec('tp-kpi-row', 'Key metrics', 'columns-3', [kpiTotal, kpiOnTrack, kpiBudget], { padding: 'none' }),
    sec('tp-charts', 'Portfolio charts', 'columns-2', [chartPhase, chartStatus], { background: 'subtle', border: 'subtle' }),
    { id: 'tp-callout', type: 'callout', tone: 'info', text: 'Static Safe snapshot export: zero external scripts or API calls. To enable client-side search, sorting, and pagination on live SharePoint lists, switch to Experimental Live SharePoint List mode in a flagged build.' },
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
          { title: '1. Schema & field approval', status: 'complete', date: 'Week 1', description: 'Select read-only columns from synthetic or local data sources.' },
          { title: '2. Compose responsive sections', status: 'complete', date: 'Week 2', description: 'Arrange KPI rows, charts, tables, and cards with mobile stacking.' },
          { title: '3. Accessibility & Export Readiness check', status: 'in-progress', date: 'Week 3', description: 'Verify headings, captions, CSP, and zero data at rest.' },
          { title: '4. Upload to SharePoint Site Pages', status: 'pending', date: 'Week 4', description: 'Validate rendering and permissions in the target tenant.' },
        ],
      },
    ], { border: 'subtle' }),
    { id: 'tp-stamp', type: 'stamp' },
  ];

  return {
    schemaVersion: 1,
    name: 'Technical Preview Demo',
    page: { title: 'Contoso Q4 Delivery Hub', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources: [source], components },
  };
}

function buildProjectStatusTemplate(): Project {
  const components: Component[] = [
    sec('ps-hero', 'Header', 'container', [
      { id: 'ps-h1', type: 'heading', level: 1, text: 'Project Status Dashboard' },
      { id: 'ps-intro', type: 'text', text: 'Weekly executive status summary for Contoso Workspace Modernization (synthetic sample data).' },
    ], { background: 'accent', border: 'accent' }),
    sec('ps-kpis', 'Metrics', 'columns-3', [
      { id: 'ps-k1', type: 'kpi', label: 'Overall health', value: 'Green', prefix: '', suffix: '' },
      { id: 'ps-k2', type: 'kpi', label: 'Milestones complete', value: '7 / 10', prefix: '', suffix: '' },
      { id: 'ps-k3', type: 'kpi', label: 'Open risks', value: '2', prefix: '', suffix: ' items' },
    ], { padding: 'none' }),
    { id: 'ps-call', type: 'callout', tone: 'success', text: 'On schedule for pilot launch. Connect an Excel workbook or SharePoint List to replace these manual metrics.' },
    sec('ps-body', 'Details', 'columns-2', [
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
    { id: 'ps-link', type: 'link', text: 'Project charter (replace path)', href: '/sites/REPLACE-WITH-SITE/SitePages/Charter.aspx' },
    { id: 'ps-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Project Status Dashboard',
    page: { title: 'Project Status Dashboard', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildSharePointListDashboardTemplate(): Project {
  const { source, sample } = syntheticDeliverySource();
  const k1 = snapOf<DataKpiComponent>({ id: 'sld-k1', type: 'dataKpi', label: 'List items', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: '0', binding: { dataSourceId: source.id, fields: [], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const k2 = snapOf<DataKpiComponent>({ id: 'sld-k2', type: 'dataKpi', label: 'Budget total', calc: { fn: 'sum', field: 'Budget' }, prefix: '$', suffix: '', emptyText: '$0', binding: { dataSourceId: source.id, fields: ['Budget'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const ch = snapOf<DataChartComponent>({ id: 'sld-ch', type: 'dataChart', caption: 'Items by phase', chart: { kind: 'bar', groupBy: 'Phase', agg: 'count' }, showTable: true, emptyText: 'No items.', binding: { dataSourceId: source.id, fields: ['Phase'], filters: [], sorts: [], mode: 'snapshot' } }, source, sample);
  const tbl = snapOf<DataTableComponent>({ id: 'sld-tbl', type: 'dataTable', caption: 'List items (synthetic snapshot)', showHeader: true, density: 'comfortable', striped: true, maxRows: 25, emptyText: 'No rows.', binding: { dataSourceId: source.id, fields: ['Title', 'Phase', 'Status', 'Owner', 'DueDate'], filters: [], sorts: [{ field: 'Title', direction: 'asc' }], mode: 'snapshot' } }, source, sample);

  const components: Component[] = [
    sec('sld-hero', 'Header', 'container', [
      { id: 'sld-h1', type: 'heading', level: 1, text: 'SharePoint List Dashboard' },
      { id: 'sld-intro', type: 'text', text: 'Pre-built dashboard bound to a synthetic SharePoint List schema. Connect your own list in Data sources to refresh or switch export mode.' },
    ], { background: 'surface', border: 'accent' }),
    sec('sld-kpis', 'Summary KPIs', 'columns-2', [k1, k2], { padding: 'none' }),
    ch,
    tbl,
    { id: 'sld-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'SharePoint List Dashboard',
    page: { title: 'SharePoint List Dashboard', lang: 'en', accent: '#0f6cbd', exportProfile: 'static-safe', liveSources: [], dataSources: [source], components },
  };
}

function buildPowerPlatformPortalTemplate(): Project {
  const components: Component[] = [
    sec('pp-hero', 'Banner', 'container', [
      { id: 'pp-h1', type: 'heading', level: 1, text: 'Power Platform Solution Portal' },
      { id: 'pp-intro', type: 'text', text: 'Central hub for low-code solutions, environment inventory, ALM deployment stages, and maker support (synthetic portal).' },
    ], { background: 'accent', border: 'accent' }),
    sec('pp-kpis', 'Solution metrics', 'columns-3', [
      { id: 'pp-k1', type: 'kpi', label: 'Managed solutions', value: '14', prefix: '', suffix: '' },
      { id: 'pp-k2', type: 'kpi', label: 'Active makers', value: '38', prefix: '', suffix: '' },
      { id: 'pp-k3', type: 'kpi', label: 'DLP compliance', value: '100%', prefix: '', suffix: '' },
    ], { padding: 'none' }),
    { id: 'pp-call', type: 'callout', tone: 'warning', text: 'Reminder: All production deployments require managed solutions and security review sign-off.' },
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
    { id: 'pp-link', type: 'link', text: 'Center of Excellence request form (replace path)', href: '/sites/REPLACE-WITH-SITE/SitePages/CoE-Request.aspx' },
    { id: 'pp-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Power Platform Solution Portal',
    page: { title: 'Power Platform Solution Portal', lang: 'en', accent: '#5c2e91', exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildEmployeeOnboardingTemplate(): Project {
  const components: Component[] = [
    sec('eo-hero', 'Welcome banner', 'container', [
      { id: 'eo-h1', type: 'heading', level: 1, text: 'Welcome to Contoso — Employee Onboarding' },
      { id: 'eo-intro', type: 'text', text: 'Your step-by-step guide for your first 90 days, essential checklists, and team contacts.' },
    ], { background: 'accent', border: 'accent' }),
    { id: 'eo-call', type: 'callout', tone: 'info', text: 'Need workstation or badge help? Contact your onboarding buddy or open an IT request on Day 1.' },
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
    { id: 'eo-link', type: 'link', text: 'People & Benefits handbook (replace path)', href: '/sites/REPLACE-WITH-SITE/SitePages/Benefits.aspx' },
    { id: 'eo-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Employee Onboarding',
    page: { title: 'Employee Onboarding', lang: 'en', accent: '#0b6a0b', exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

function buildTroubleshootingPortalTemplate(): Project {
  const components: Component[] = [
    sec('tp-hdr', 'Header', 'container', [
      { id: 'tr-h1', type: 'heading', level: 1, text: 'IT & Workspace Troubleshooting Portal' },
      { id: 'tr-intro', type: 'text', text: 'Self-service diagnostics, known issues, and escalation procedures for common workplace tools.' },
    ], { background: 'surface', border: 'accent' }),
    { id: 'tr-call', type: 'callout', tone: 'warning', text: 'Active advisory: Clear cached browser sessions after password resets before re-opening SharePoint tabs.' },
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
        { title: '1. Check known issues above', status: 'complete', date: 'Self-service', description: 'Confirm whether a documented workaround resolves the symptom.' },
        { title: '2. Gather non-sensitive context', status: 'in-progress', date: 'Triage', description: 'Record browser version, page URL path, and timestamp (never tokens or passwords).' },
        { title: '3. Submit Service Desk ticket', status: 'pending', date: 'Escalation', description: 'Route to Tier 2 SharePoint support.' },
      ],
    },
    { id: 'tr-link', type: 'link', text: 'Submit a support ticket (replace path)', href: '/sites/REPLACE-WITH-SITE/SitePages/Support-Ticket.aspx' },
    { id: 'tr-stamp', type: 'stamp' },
  ];
  return {
    schemaVersion: 1,
    name: 'Troubleshooting Portal',
    page: { title: 'Troubleshooting Portal', lang: 'en', accent: '#a4262c', exportProfile: 'static-safe', liveSources: [], dataSources: [], components },
  };
}

export function buildTemplateProject(id: TemplateId): Project {
  switch (id) {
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
