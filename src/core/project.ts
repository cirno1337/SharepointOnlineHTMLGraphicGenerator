import { z } from 'zod';
import { MAX_LIVE_SOURCES } from './livedata/constants';
import { DataCardsSchema, DataChartSchema, DataKpiSchema, DataTableSchema } from './data/binding';
import { DataSourceSchema, MAX_DATA_SOURCES } from './data/types';
import { defaultLabelAdjacent, LiveSelectorSchema } from './livedata/selector';
import { LiveSourceSchema } from './livedata/source';
import { NEW_PROJECT_THEME, ThemeSchema } from './theme/schema';
import { AssetSchema, MAX_ASSETS } from './assets/schema';

/** A scalar spreadsheet value after sanitising. Dates are ISO strings; formulas are cached results. */
export const CellValueSchema = z.union([z.string(), z.number(), z.boolean(), z.null()]);
export type CellValue = z.infer<typeof CellValueSchema>;

const MAX_TEXT = 5000;
const text = (max = MAX_TEXT) => z.string().max(max);

export const SelectionSchema = z.discriminatedUnion('selectionType', [
  z.object({ selectionType: z.literal('cell'), worksheet: text(255), address: z.string().regex(/^[A-Z]{1,3}[1-9][0-9]{0,6}$/) }),
  z.object({ selectionType: z.literal('namedRange'), name: text(255) }),
  z.object({ selectionType: z.literal('table'), table: text(255) }),
]);
export type Selection = z.infer<typeof SelectionSchema>;

export const SnapshotValueSchema = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('scalar'), value: CellValueSchema }),
  z.object({
    kind: z.literal('table'),
    columns: z.array(text(255)).max(100),
    rows: z.array(z.array(CellValueSchema).max(100)).max(5000),
  }),
]);
export type SnapshotValue = z.infer<typeof SnapshotValueSchema>;

/** Provenance + embedded values. No live connection is ever implied by this object. */
export const BindingSchema = z.object({
  provider: z.literal('excel-snapshot'),
  workbookName: text(255),
  lastImportedAt: z.string().max(40),
  selection: SelectionSchema,
  snapshot: SnapshotValueSchema,
});
export type Binding = z.infer<typeof BindingSchema>;

/**
 * Links are navigation only. Allowed: root-relative paths ("/sites/...") and https URLs.
 * Rejected: javascript:, data:, protocol-relative (//host), backslashes, whitespace, other schemes.
 */
const HREF_RE = /^(?:\/(?![/\\])[^\s]*|https:\/\/[^\s/?#]+[^\s]*)$/;
export const HrefSchema = z.string().max(2000).regex(HREF_RE, 'Use a root-relative path (/sites/...) or an https:// URL.');
export function isSafeHref(href: string): boolean {
  return HREF_RE.test(href) && href.length <= 2000;
}
export function linkKind(href: string): 'external' | 'same-site' {
  return href.startsWith('https://') ? 'external' : 'same-site';
}

const base = { id: z.string().min(1).max(64) };

/**
 * v0.6 (D-041): an icon is a catalog name, never markup. A malformed value is dropped on load instead of failing the
 * project; a well-formed name that is not in the catalog is a validation error (icon-unknown) and renders nothing.
 */
export const IconNameSchema = z.string().max(40).regex(/^[a-z0-9-]+$/);
const icon = () => IconNameSchema.optional().catch(undefined);

export const HeroCtaSchema = z.object({ text: text(100), href: HrefSchema });
export const LinkCardItemSchema = z.object({ title: text(150), description: text(400).optional(), href: HrefSchema, icon: icon() });
export type LinkCardItem = z.infer<typeof LinkCardItemSchema>;
export const AccordionItemSchema = z.object({ summary: text(200), body: text(4000).optional(), open: z.boolean().optional() });
export type AccordionItem = z.infer<typeof AccordionItemSchema>;
export const HERO_BACKGROUNDS = ['gradient', 'accent', 'surface', 'image'] as const;
/** Scrim over an image background: auto picks dark or light from the image's measured luminance. */
export const IMAGE_OVERLAYS = ['auto', 'dark', 'light'] as const;
/** v0.7: where an image background is anchored (center = the v0.6 default, emits no class). */
export const IMAGE_FOCALS = ['top', 'center', 'bottom'] as const;
/** v0.7: Hero layout. Absent = stacked (the v0.6 output); split puts an <img> beside the text. */
export const HERO_LAYOUTS = ['stacked', 'split'] as const;
export const HERO_MEDIA_SIDES = ['start', 'end'] as const;
export const IMAGE_ASPECTS = ['auto', '16:9', '4:3', '1:1', '3:1'] as const;
export const IMAGE_WIDTHS = ['narrow', 'medium', 'full'] as const;
/** An asset reference; '' means not chosen yet (validation error image-asset-missing). */
const assetRef = () => z.string().max(20).regex(/^(?:a_[0-9a-f]{16})?$/);
export const LINK_CARD_COLUMNS = ['auto', '2', '3', '4'] as const;
export const KPI_TRENDS = ['up', 'down', 'flat'] as const;
export const CALLOUT_TONES = ['info', 'warning', 'success', 'error', 'neutral'] as const;

export const TimelineStepSchema = z.object({
  title: text(200),
  status: z.enum(['pending', 'in-progress', 'complete', 'blocked']).default('pending'),
  date: text(60).default(''),
  description: text(1000).default(''),
});
export type TimelineStep = z.infer<typeof TimelineStepSchema>;

export const LeafComponentSchema = z.discriminatedUnion('type', [
  z.object({ ...base, type: z.literal('heading'), text: text(300), level: z.union([z.literal(1), z.literal(2), z.literal(3)]) }),
  z.object({ ...base, type: z.literal('text'), text: text() }),
  z.object({
    ...base,
    type: z.literal('callout'),
    tone: z.enum(CALLOUT_TONES),
    text: text(),
    /** v0.6 optional extras; absent in older projects, which render exactly as before. */
    title: text(150).optional(),
    icon: icon(),
  }),
  z.object({ ...base, type: z.literal('link'), text: text(300), href: HrefSchema }),
  z.object({ ...base, type: z.literal('stamp') }),
  z.object({
    ...base,
    type: z.literal('kpi'),
    label: text(200),
    value: text(200),
    prefix: text(20).default(''),
    suffix: text(20).default(''),
    binding: BindingSchema.optional(),
    /** v0.6 optional extras (never colour-only: trend and progress always carry text). */
    icon: icon(),
    badge: text(40).optional(),
    trend: z.enum(KPI_TRENDS).optional().catch(undefined),
    trendLabel: text(80).optional(),
    progress: z.number().finite().min(0).max(100).optional().catch(undefined),
  }),
  z.object({
    ...base,
    type: z.literal('table'),
    caption: text(300),
    columns: z.array(text(255)).max(100),
    rows: z.array(z.array(CellValueSchema).max(100)).max(5000),
    binding: BindingSchema.optional(),
  }),
  /**
   * EXPERIMENTAL SharePoint Live Excel KPI (observed contract revision 1). Reads one cell of the
   * workbook data the SharePoint viewer injects at view time. The optional fallback is a labelled
   * snapshot value; it is never shown as live data.
   */
  z.object({
    ...base,
    type: z.literal('liveKpi'),
    label: text(200),
    sourceId: z.string().max(64),
    worksheet: text(255),
    selector: LiveSelectorSchema,
    prefix: text(20).default(''),
    suffix: text(20).default(''),
    numberFormat: z.enum(['auto', 'integer', 'decimal1', 'decimal2']).default('auto'),
    emptyText: text(100).default('No value'),
    errorText: text(200).default(''),
    showLoadedAt: z.boolean().default(true),
    showRefresh: z.boolean().default(true),
    warnAt: z.number().finite().optional(),
    criticalAt: z.number().finite().optional(),
    fallback: z.object({ value: text(200), importedAt: z.string().max(40).optional() }).optional(),
  }),
  z.object({
    ...base,
    type: z.literal('timeline'),
    caption: text(200).default('Process steps'),
    steps: z.array(TimelineStepSchema).min(1).max(20),
  }),
  /** v0.6 Phase 2: script-free page-building components (Static Safe). */
  z.object({
    ...base,
    type: z.literal('hero'),
    title: text(300),
    level: z.union([z.literal(1), z.literal(2)]).default(1),
    eyebrow: text(100).optional(),
    subtitle: text(600).optional(),
    cta: z.array(HeroCtaSchema).max(2).default([]),
    background: z.enum(HERO_BACKGROUNDS).default('gradient'),
    align: z.enum(['left', 'center']).default('left'),
    icon: icon(),
    /** v0.6 Phase 3: image background (background === 'image'). */
    assetId: assetRef().optional().catch(undefined),
    overlay: z.enum(IMAGE_OVERLAYS).optional().catch(undefined),
    /** v0.7 Phase 2: split layout with an <img> beside the text (Static Safe; stacks on narrow screens). */
    layout: z.enum(HERO_LAYOUTS).optional().catch(undefined),
    mediaAssetId: assetRef().optional().catch(undefined),
    mediaAlt: text(400).optional(),
    mediaDecorative: z.boolean().optional(),
    mediaSide: z.enum(HERO_MEDIA_SIDES).optional().catch(undefined),
  }),
  z.object({
    ...base,
    type: z.literal('image'),
    assetId: assetRef().catch(''),
    alt: text(400).default(''),
    /** Decorative images get alt="" and no caption requirement. */
    decorative: z.boolean().optional(),
    caption: text(300).optional(),
    aspect: z.enum(IMAGE_ASPECTS).default('auto'),
    fit: z.enum(['cover', 'contain']).default('cover'),
    maxWidth: z.enum(IMAGE_WIDTHS).default('full'),
  }),
  z.object({
    ...base,
    type: z.literal('linkCards'),
    title: text(200).optional(),
    columns: z.enum(LINK_CARD_COLUMNS).default('auto'),
    items: z.array(LinkCardItemSchema).min(1).max(12),
  }),
  z.object({
    ...base,
    type: z.literal('accordion'),
    title: text(200).optional(),
    items: z.array(AccordionItemSchema).min(1).max(20),
  }),
  /** Data-bound components (M5): schema and field choices only; rows are memory-only unless a snapshot was confirmed. */
  DataTableSchema,
  DataKpiSchema,
  DataCardsSchema,
  DataChartSchema,
]);
export type LeafComponent = z.infer<typeof LeafComponentSchema>;

export const SECTION_LAYOUTS = ['stack', 'container', 'columns-2', 'columns-3', 'grid', 'columns-2-1', 'columns-1-2'] as const;
export const SECTION_GAPS = ['compact', 'normal', 'spacious'] as const;
export const SECTION_MAX_WIDTHS = ['narrow', 'medium', 'wide', 'full'] as const;
export const SECTION_ALIGNS = ['left', 'center'] as const;
export const SECTION_BACKGROUNDS = ['none', 'surface', 'subtle', 'accent', 'image'] as const;
export const SECTION_BORDERS = ['none', 'subtle', 'accent'] as const;
export const SECTION_PADDINGS = ['none', 'compact', 'normal', 'spacious'] as const;

export const SectionComponentSchema = z.object({
  ...base,
  type: z.literal('section'),
  title: text(200).default(''),
  layout: z.enum(SECTION_LAYOUTS).default('stack'),
  gap: z.enum(SECTION_GAPS).default('normal'),
  maxWidth: z.enum(SECTION_MAX_WIDTHS).default('medium'),
  align: z.enum(SECTION_ALIGNS).default('left'),
  background: z.enum(SECTION_BACKGROUNDS).default('none'),
  border: z.enum(SECTION_BORDERS).default('none'),
  padding: z.enum(SECTION_PADDINGS).default('normal'),
  /** v0.6 Phase 3: image background (background === 'image'), always under the light scrim so every child keeps its colours. */
  backgroundAssetId: assetRef().optional().catch(undefined),
  /** v0.7 Phase 2: scrim (absent = light, the v0.6 output) and focal point (absent = center) of the image background. */
  overlay: z.enum(IMAGE_OVERLAYS).optional().catch(undefined),
  focal: z.enum(IMAGE_FOCALS).optional().catch(undefined),
  children: z.array(LeafComponentSchema).max(50).default([]),
});
export type SectionComponent = z.infer<typeof SectionComponentSchema>;

export const ComponentSchema = z.discriminatedUnion('type', [...LeafComponentSchema.options, SectionComponentSchema]);
export type Component = z.infer<typeof ComponentSchema>;
export type ComponentType = Component['type'];
/** Component types created with the Outline's Add buttons. Data components are created from a data source instead. */
export type SimpleComponentType = Exclude<ComponentType, 'dataTable' | 'dataKpi' | 'dataCards' | 'dataChart'>;

export const ProjectSchema = z.object({
  schemaVersion: z.literal(1),
  name: text(200),
  page: z.object({
    title: text(200),
    lang: z.string().regex(/^[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,8})*$/).default('en'),
    accent: z.string().regex(/^#[0-9a-fA-F]{6}$/).default('#0f6cbd'),
    /** v0.6 theme (D-040). Absent in every project saved before v0.6, which means the byte-identical classic look. */
    theme: ThemeSchema.optional(),
    /** static-safe: no script, snapshot data only (default). interactive-safe: experimental LiveData runtime. */
    exportProfile: z.enum(['static-safe', 'interactive-safe']).default('static-safe'),
    liveSources: z.array(LiveSourceSchema).max(MAX_LIVE_SOURCES).default([]),
    /** Design-time data sources: schema and field choices only, never sample rows. Not used by the exporter. */
    dataSources: z.array(DataSourceSchema).max(MAX_DATA_SOURCES).default([]),
    /** v0.6 embedded images, stored once (deduplicated by content hash). Absent in older projects. */
    assets: z.array(AssetSchema).max(MAX_ASSETS).optional(),
    components: z.array(ComponentSchema).max(500),
  }),
});
export type Project = z.infer<typeof ProjectSchema>;
export type ExportProfile = Project['page']['exportProfile'];

export function emptyProject(): Project {
  return {
    schemaVersion: 1,
    name: 'Untitled project',
    page: {
      title: 'Project status',
      lang: 'en',
      accent: '#0f6cbd',
      theme: { ...NEW_PROJECT_THEME },
      exportProfile: 'static-safe',
      liveSources: [],
      dataSources: [],
      components: [{ id: 'c1', type: 'heading', level: 1, text: 'Project status' }],
    },
  };
}

let counter = 0;
export function newId(): string {
  counter += 1;
  return `c${Date.now().toString(36)}${counter}`;
}

export function newComponent(type: SimpleComponentType): Component {
  const id = newId();
  switch (type) {
    case 'heading':
      return { id, type, level: 2, text: 'New heading' };
    case 'text':
      return { id, type, text: 'Write something here.' };
    case 'callout':
      return { id, type, tone: 'info', text: 'Important note.' };
    case 'link':
      return { id, type, text: 'Link text', href: '/sites/REPLACE-WITH-SITE/SitePages/REPLACE-WITH-PAGE.aspx' };
    case 'stamp':
      return { id, type };
    case 'kpi':
      return { id, type, label: 'Metric', value: '0', prefix: '', suffix: '' };
    case 'table':
      return { id, type, caption: 'Data table', columns: ['Column A', 'Column B'], rows: [['A1', 'B1']] };
    case 'liveKpi':
      return {
        id,
        type,
        label: 'Live metric',
        sourceId: '',
        worksheet: 'Summary',
        selector: defaultLabelAdjacent(''),
        prefix: '',
        suffix: '',
        numberFormat: 'auto',
        emptyText: 'No value',
        errorText: '',
        showLoadedAt: true,
        showRefresh: true,
      };
    case 'timeline':
      return {
        id,
        type,
        caption: 'Process steps',
        steps: [
          { title: 'Prepare data source', status: 'complete', date: 'Step 1', description: 'Connect a workbook or SharePoint list schema.' },
          { title: 'Configure layout & components', status: 'in-progress', date: 'Step 2', description: 'Review KPIs, charts, tables, and accessibility.' },
          { title: 'Validate & export HTML', status: 'pending', date: 'Step 3', description: 'Verify Export Readiness and upload to Site Pages.' },
        ],
      };
    case 'hero':
      return {
        id,
        type,
        title: 'Welcome to our site',
        level: 1,
        eyebrow: 'Team portal',
        subtitle: 'Everything you need in one place: news, guides and the tools we use every day.',
        cta: [
          { text: 'Get started', href: '/sites/REPLACE-WITH-SITE/SitePages/Start.aspx' },
          { text: 'Contact us', href: '/sites/REPLACE-WITH-SITE/SitePages/Contact.aspx' },
        ],
        background: 'gradient',
        align: 'left',
      };
    case 'linkCards':
      return {
        id,
        type,
        title: 'Quick links',
        columns: 'auto',
        items: [
          { title: 'Policies', description: 'Guidelines and procedures.', href: '/sites/REPLACE-WITH-SITE/SitePages/Policies.aspx', icon: 'book-open' },
          { title: 'Support', description: 'Get help from the service desk.', href: '/sites/REPLACE-WITH-SITE/SitePages/Support.aspx', icon: 'life-buoy' },
          { title: 'Calendar', description: 'Upcoming events and deadlines.', href: '/sites/REPLACE-WITH-SITE/SitePages/Calendar.aspx', icon: 'calendar' },
        ],
      };
    case 'accordion':
      return {
        id,
        type,
        title: 'Frequently asked questions',
        items: [
          { summary: 'Who can see this page?', body: 'Everyone with access to this SharePoint site.' },
          { summary: 'How do I request a change?', body: 'Contact the page owner listed at the bottom of the page.' },
        ],
      };
    case 'image':
      return { id, type, assetId: '', alt: '', aspect: 'auto', fit: 'cover', maxWidth: 'full' };
    case 'section':
      return {
        id,
        type,
        title: 'Section',
        layout: 'columns-2',
        gap: 'normal',
        maxWidth: 'medium',
        align: 'left',
        background: 'subtle',
        border: 'subtle',
        padding: 'normal',
        children: [],
      };
  }
}

/** Flattens top-level components and section children in accessible document order. */
export function flattenComponents(components: readonly Component[]): Component[] {
  const out: Component[] = [];
  for (const c of components) {
    out.push(c);
    if (c.type === 'section') {
      for (const ch of c.children) out.push(ch);
    }
  }
  return out;
}

/** Finds a component by id at top level or inside a section. */
export function findComponent(components: readonly Component[], id: string | null): Component | null {
  if (!id) return null;
  for (const c of components) {
    if (c.id === id) return c;
    if (c.type === 'section') {
      const hit = c.children.find((ch) => ch.id === id);
      if (hit) return hit;
    }
  }
  return null;
}

/** Maps a leaf transform over top-level components and section children. */
export function mapComponents(components: readonly Component[], fn: (c: Component) => Component): Component[] {
  return components.map((c) => {
    const mapped = fn(c);
    if (mapped.type === 'section') {
      return { ...mapped, children: mapped.children.map((ch) => fn(ch) as LeafComponent) };
    }
    return mapped;
  });
}

/**
 * Projects saved before LD-09 stored a Live KPI position as `cell` (an Excel A1 address). That selection is
 * unsupported. Such a component is loaded with the explicit `deprecated-cell` selector so nothing is lost, it is
 * reported as a warning, and it stays blocked from export. It is NEVER converted into another selector: the author
 * must choose and configure a label selector manually. No schema version change is needed.
 */
export const LEGACY_CELL_NOTICE = 'This Live KPI came from an older project that selected a cell by its Excel address, which is no longer supported. It stays blocked from export until you choose “Row label + adjacent value”.';

function migrateLegacyLiveKpis(json: unknown): { json: unknown; legacyComponentIds: string[] } {
  const ids: string[] = [];
  const page = (json as { page?: { components?: unknown } } | null)?.page;
  if (!page || !Array.isArray(page.components)) return { json, legacyComponentIds: ids };
  const migrateOne = (c: unknown): unknown => {
    if (c && typeof c === 'object' && (c as { type?: unknown }).type === 'liveKpi' && !('selector' in c) && typeof (c as { cell?: unknown }).cell === 'string') {
      const { cell, ...rest } = c as Record<string, unknown> & { cell: string };
      if (typeof rest.id === 'string') ids.push(rest.id);
      return { ...rest, selector: { type: 'deprecated-cell', address: cell.slice(0, 40) } };
    }
    if (c && typeof c === 'object' && (c as { type?: unknown }).type === 'section' && Array.isArray((c as { children?: unknown }).children)) {
      return { ...(c as object), children: ((c as { children: unknown[] }).children).map(migrateOne) };
    }
    return c;
  };
  const components = page.components.map(migrateOne);
  return { json: { ...(json as object), page: { ...page, components } }, legacyComponentIds: ids };
}

/**
 * Data at rest (ZERO_DATA_AT_REST): a project never keeps list rows for a Live SharePoint List component. Only a
 * component in Snapshot mode may hold rows, and only an explicitly confirmed snapshot. Applied when saving and loading.
 */
export function projectAtRest(p: Project): Project {
  let changed = false;
  const stripOne = (c: Component): Component => {
    if (c.type === 'section') {
      const children = c.children.map((ch) => stripOne(ch) as LeafComponent);
      return { ...c, children };
    }
    if (!('binding' in c) || !c.binding || typeof c.binding !== 'object' || !('mode' in c.binding) || c.binding.mode !== 'live' || !('snapshot' in c.binding) || c.binding.snapshot === undefined) return c;
    changed = true;
    const binding = { ...c.binding };
    delete (binding as { snapshot?: unknown }).snapshot;
    return { ...c, binding } as typeof c;
  };
  const components = p.page.components.map(stripOne);
  return changed ? { ...p, page: { ...p.page, components } } : p;
}

export function parseProject(json: unknown): { ok: true; project: Project; legacyComponentIds: string[] } | { ok: false; error: string } {
  const migrated = migrateLegacyLiveKpis(json);
  const r = ProjectSchema.safeParse(migrated.json);
  if (r.success) return { ok: true, project: projectAtRest(r.data), legacyComponentIds: migrated.legacyComponentIds };
  return { ok: false, error: r.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).slice(0, 5).join('; ') };
}
