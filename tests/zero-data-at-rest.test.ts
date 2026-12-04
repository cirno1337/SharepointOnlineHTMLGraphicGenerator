import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { JSDOM, VirtualConsole } from 'jsdom';
import { describe, expect, it } from 'vitest';
import type { DataCardsComponent, DataChartComponent, DataComponent, DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import { DiagnosticsLog, formatDiagnostics } from '../src/core/data/diagnostics';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { DataSource, StudioRecord } from '../src/core/data/types';
import type { DataContext, PreviewSample } from '../src/core/data/viewModel';
import { exportContext, renderPage } from '../src/core/export/render';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { LIST_RUNTIME_SOURCE } from '../src/core/livedata/list/runtime';
import { emptyProject, parseProject, projectAtRest, type Project } from '../src/core/project';
import { createTenantTestExport } from '../src/core/tenant/report';
import { validateHtml, validateProject } from '../src/core/validate';
import { field, listSchema } from './listLiveFixtures';

/**
 * ZERO_DATA_AT_REST (release-blocking). In Live SharePoint List mode no list-item value may be at rest: not in the
 * saved project, the exported HTML, the manifest, component data attributes, the runtime, validation or tenant-test
 * reports, or diagnostics. Distinctive synthetic sentinels are fed through every path. Configuration values (e.g. a
 * filter "Status equals Open") are CONFIGURATION_VALUE and allowed; list values are ROW_DATA_VALUE and are not.
 */
const S = {
  row: 'SPHS_SECRET_ROW_ALPHA_73821',
  person: 'SPHS_SECRET_PERSON_BETA_94811',
  unused: 'SPHS_SECRET_UNUSED_COLUMN_55192',
  lookup: 'SPHS_SECRET_LOOKUP_84216',
} as const;
const SENTINELS = Object.values(S);
const CONFIG_VALUE = 'Open'; // CONFIGURATION_VALUE: intentionally embedded filter value

const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const KEY = listSpItemUrl(WEB, LIST_ID);

const schema = listSchema([field('Title', 'text'), field('Status', 'choice'), field('Owner', 'person'), field('Project', 'lookup'), field('Secret', 'text'), field('ID', 'counter', { system: true })]);
const source: DataSource = {
  id: 'zd1',
  displayName: 'Synthetic list',
  kind: 'sharepoint-list',
  connection: { connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
  schema,
  fieldSettings: { Title: { include: true }, Status: { include: true }, Owner: { include: true }, Project: { include: true }, Secret: { include: false }, ID: { include: false } },
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true },
  regional: { v: 1, origin: 'author-entered', dateOrder: 'dmy', dateSeparator: '/', timeSeparator: ':', time24: true, decimalSeparator: '.', thousandSeparator: ',', liveDataTimeZoneSemantics: 'unknown', evidence: {} },
};
const b = (fields: string[], extra: Partial<DataTableComponent['binding']> = {}) => ({ dataSourceId: 'zd1', fields, filters: [], sorts: [], mode: 'live' as const, ...extra });
const table: DataTableComponent = { id: 't', type: 'dataTable', caption: 'Items', showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'No rows to show.', binding: b(['Title', 'Owner', 'Project'], { filters: [{ field: 'Status', op: 'equals', value: CONFIG_VALUE }] }) };
const kpi: DataKpiComponent = { id: 'k', type: 'dataKpi', label: 'Open', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: 'No value', binding: b([]) };
const chart: DataChartComponent = { id: 'g', type: 'dataChart', caption: 'Items by owner', chart: { kind: 'bar', groupBy: 'Owner', agg: 'count' }, showTable: true, emptyText: 'No data to chart.', binding: b(['Owner']) };
const cards: DataCardsComponent = { id: 'c', type: 'dataCards', caption: 'Cards', titleField: 'Title', statusField: 'Status', metaField: 'Owner', columns: 3, density: 'comfortable', statusAccent: true, maxCards: 12, emptyText: 'No items to show.', binding: b(['Title', 'Status', 'Owner']) };

// 1. Browser Bridge preview rows (memory only) carrying every sentinel
const previewRows: StudioRecord[] = Array.from({ length: 5 }, (_, i) => ({ id: String(i + 1), values: { Title: `${S.row}-${i}`, Status: i % 2 ? 'Open' : 'Done', Owner: S.person, Project: S.lookup, Secret: S.unused, ID: i + 1 } }));
const preview: PreviewSample = { rows: previewRows, partial: false, at: '2026-11-30T06:00:00.000Z' };

function projectWith(components: DataComponent[]): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: 'interactive-safe', dataSources: [source], components: [...p.page.components, ...components] } };
}

/** A project in which a live component still carries a snapshot full of sentinels (e.g. edited JSON or a mode switch). */
function dirtyProject(): Project {
  const snapComp = { ...table, binding: { ...table.binding, mode: 'snapshot' as const } };
  const snap = buildSnapshot(snapComp, source, preview);
  const liveWithSnap: DataTableComponent = { ...table, binding: { ...table.binding, snapshot: snap } };
  const chartSnap = buildSnapshot({ ...chart, binding: { ...chart.binding, mode: 'snapshot' as const } }, source, preview);
  return projectWith([liveWithSnap, kpi, cards, { ...chart, binding: { ...chart.binding, snapshot: chartSnap } }]);
}

function assertNoSentinel(where: string, text: string): void {
  for (const s of SENTINELS) expect(text.includes(s), `${s} found in ${where}`).toBe(false);
}

const hostResults = () => ({
  [KEY]: {
    spItemUrl: KEY,
    format: 'rows',
    content: JSON.stringify({ headers: ['ID', 'Title', 'Status', 'Owner', 'Project', 'Secret'], rows: Array.from({ length: 4 }, (_, i) => [String(i + 1), `${S.row}-${i}`, 'Open', S.person, S.lookup, S.unused]) }),
  },
});

describe('ZERO_DATA_AT_REST: Live SharePoint List mode', () => {
  it('positive control: the sentinels really are in the preview rows and would show in the editor canvas', () => {
    const ctx: DataContext = { target: 'editor', previews: { zd1: preview }, connected: ['zd1'], live: { zd1: { records: previewRows, deliveredRows: 5, loadedAt: preview.at, mock: true } } };
    const canvas = renderPage(projectWith([table]), undefined, ctx);
    expect(canvas).toContain(S.row); // memory-only editor canvas (mock LiveData preview), never at rest
  });

  it('project state and serialization: no row value survives save or load, even when a live component carried a snapshot', () => {
    const saved = JSON.stringify(projectAtRest(dirtyProject()), null, 2);
    assertNoSentinel('saved project JSON', saved);
    expect(saved).toContain('"mode": "live"');
    expect(saved).toContain(`"value": "${CONFIG_VALUE}"`); // CONFIGURATION_VALUE is intentionally persisted
    expect(saved).toContain(LIST_ID); // tenant-specific metadata, required to live-bind
    const loaded = parseProject(JSON.parse(JSON.stringify(dirtyProject())));
    expect(loaded.ok).toBe(true);
    if (loaded.ok) assertNoSentinel('loaded project', JSON.stringify(loaded.project));
  });

  it('exported HTML, manifest, component data attributes and the runtime contain no row value (including when images are embedded)', () => {
    const p = dirtyProject();
    const asset = { id: 'a_0000000000000001', mime: 'image/png' as const, width: 1, height: 1, base64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', label: 'icon.png' };
    const withImage: Project = {
      ...p,
      page: {
        ...p.page,
        assets: [asset],
        components: [...p.page.components, { id: 'img1', type: 'image', assetId: asset.id, alt: 'Decorative badge', aspect: 'auto', fit: 'cover', maxWidth: 'full' }],
      },
    };
    const html = renderPage(withImage, exportContext(new Date('2026-11-30T06:00:00Z')), undefined, { listLive: true });
    expect(html).not.toContain('Content-Security-Policy');
    expect(validateHtml(html, { profile: 'interactive-safe' }).filter((i) => i.severity === 'error')).toEqual([]);
    assertNoSentinel('exported HTML', html);
    const manifest = /<script type="application\/json" class="ka-livedata-manifest">([\s\S]*?)<\/script>/.exec(html)?.[1] ?? '';
    expect(JSON.parse(manifest)).toEqual([{ kind: 'list', spItemUrl: KEY, webUrl: WEB, listId: LIST_ID }]);
    for (const m of html.matchAll(/data-sphs-cfg="([^"]*)"/g)) {
      assertNoSentinel('data-sphs-cfg', m[1] ?? '');
      expect(m[1]).not.toContain('snapshot');
    }
    assertNoSentinel('List runtime source', LIST_RUNTIME_SOURCE);
    // the unused, unselected column name is not exported either
    expect(html).not.toContain('Secret');
  });

  it('validation report, tenant-test report and diagnostics contain no row value', async () => {
    const p = dirtyProject();
    const html = renderPage(p, undefined, undefined, { listLive: true });
    const issues = [...validateProject(p, { listLiveEnabled: true }), ...validateHtml(html, { profile: 'interactive-safe' })];
    assertNoSentinel('validation issues', JSON.stringify(issues));
    expect(issues.some((i) => i.code === 'data-config-values' && i.message.includes(`"${CONFIG_VALUE}"`))).toBe(true); // config values are visibly identified
    const t = await createTenantTestExport(p, exportContext(new Date('2026-11-30T06:00:00Z')), { listLiveEnabled: true });
    assertNoSentinel('tenant-test HTML', t.html);
    assertNoSentinel('tenant-test report', t.reportJson);
    const log = new DiagnosticsLog();
    log.record({ operation: 'preview', connector: 'browser-bridge', durationMs: 12, outcome: 'ok', host: 'contoso.sharepoint.com', listId: LIST_ID, rowCount: previewRows.length, fieldCount: 6 });
    assertNoSentinel('diagnostics', formatDiagnostics(log.events));
  });

  it('runtime: host results with sentinels render only approved fields, are dropped after use, and nothing is logged', async () => {
    const logs: string[] = [];
    const vc = new VirtualConsole();
    vc.on('jsdomError', (e) => logs.push(String(e)));
    const html = renderPage(projectWith([table, kpi, cards, chart]), undefined, undefined, { listLive: true });
    let consoleCalls = 0;
    const dom = new JSDOM(html, {
      runScripts: 'dangerously',
      virtualConsole: vc,
      beforeParse(w) {
        (w as unknown as { __LD_RESULTS__: unknown }).__LD_RESULTS__ = hostResults();
        for (const k of ['log', 'info', 'warn', 'error', 'debug'] as const) (w.console as unknown as Record<string, () => void>)[k] = () => void consoleCalls++;
      },
    });
    await new Promise((r) => setTimeout(r, 30));
    expect(logs).toEqual([]);
    const text = dom.window.document.body.textContent ?? '';
    expect(text).toContain(S.row); // approved, displayed in memory
    expect(text).toContain(S.person);
    expect(dom.window.document.querySelector('[data-sphs-list-live="chart"] svg')?.textContent).toContain(S.person); // chart drawn in memory
    expect(text).not.toContain(S.unused); // unselected column never rendered
    expect(Object.keys((dom.window as unknown as { __LD_RESULTS__: Record<string, unknown> }).__LD_RESULTS__)).toEqual([]);
    expect(consoleCalls).toBe(0);
    // the DOM attributes (the HTML a viewer could save) still hold no row value
    for (const el of dom.window.document.querySelectorAll('[data-sphs-cfg]')) assertNoSentinel('runtime data attribute', el.getAttribute('data-sphs-cfg') ?? '');
  });

  it('no committed file contains a sentinel except this test source', () => {
    const files = execFileSync('git', ['ls-files'], { encoding: 'utf8' }).split('\n').filter((f) => f && f !== 'tests/zero-data-at-rest.test.ts' && !/\.(png|jpg|xlsx|ico)$/i.test(f));
    const hits = files.filter((f) => {
      try {
        const t = readFileSync(f, 'utf8');
        return SENTINELS.some((s) => t.includes(s));
      } catch {
        return false;
      }
    });
    expect(hits).toEqual([]);
  });
});

describe('Snapshot mode stays intentionally different', () => {
  it('rows are embedded only after confirmation, with the at-rest label', () => {
    const snapComp: DataTableComponent = { ...table, binding: { ...table.binding, mode: 'snapshot', filters: [] } };
    const confirmed: DataTableComponent = { ...snapComp, binding: { ...snapComp.binding, snapshot: buildSnapshot(snapComp, source, preview) } };
    const p = { ...projectWith([confirmed]), page: { ...projectWith([confirmed]).page, exportProfile: 'static-safe' as const } };
    const html = renderPage(p);
    expect(html).toContain(S.row);
    expect(JSON.stringify(projectAtRest(p))).toContain(S.row);
    const w = validateProject(p).find((i) => i.code === 'data-snapshot-embedded');
    expect(w?.message).toContain('Data is embedded in this HTML file and will not automatically update.');
  });
});
