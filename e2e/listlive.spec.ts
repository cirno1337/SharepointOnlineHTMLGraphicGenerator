import { expect, test, type Browser, type Page } from '@playwright/test';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { DataCardsComponent, DataChartComponent, DataComponent, DataKpiComponent, DataTableComponent } from '../src/core/data/binding';
import type { DataSource } from '../src/core/data/types';
import { renderPage } from '../src/core/export/render';
import { listSpItemUrl } from '../src/core/livedata/list/provider';
import { emptyProject, type Project } from '../src/core/project';
import { LIST_FX, LIST_SCHEMA, withContent } from '../tests/listLiveFixtures';

/**
 * EXPERIMENTAL SharePoint List LiveData. Synthetic data only (contoso host, fake GUIDs, invented values). Exported pages
 * are rendered from the core and opened as the SharePoint host would (results injected before the page runs). This
 * shows Studio's runtime behavior; it does not prove SharePoint behavior (see L2-RB-01).
 */
const FLAGGED = 'http://localhost:4174';
const DEFAULT = 'http://localhost:4173';
const WEB = 'https://contoso.sharepoint.com/sites/Synthetic';
const LIST_ID = '11111111-2222-4333-8444-555555555555';
const KEY = listSpItemUrl(WEB, LIST_ID);

const source: DataSource = {
  id: 'live1',
  displayName: 'Synthetic list',
  kind: 'sharepoint-list',
  connection: { connector: 'schema-import', profileAlias: 'schema', siteAlias: 'con***/sites/Synthetic', listTitle: 'Synthetic list' },
  schema: LIST_SCHEMA,
  fieldSettings: Object.fromEntries(LIST_SCHEMA.fields.map((f) => [f.internalName, { include: !f.system }])),
  acceptedSuggestionIds: [],
  rejectedSuggestionIds: [],
  live: { kind: 'sharepoint-list-livedata', webUrl: WEB, listId: LIST_ID, acknowledgedExperimental: true },
};
const b = (fields: string[], extra: Partial<DataTableComponent['binding']> = {}) => ({ dataSourceId: 'live1', fields, filters: [], sorts: [], mode: 'live' as const, ...extra });
const table: DataTableComponent = { id: 't1', type: 'dataTable', caption: 'Items', showHeader: true, density: 'comfortable', striped: false, maxRows: 25, emptyText: 'No rows to show.', binding: b(['Title', 'SyntheticCol12'], { sorts: [{ field: 'Title', direction: 'asc' }] }) };
const kpi: DataKpiComponent = { id: 'k1', type: 'dataKpi', label: 'Open items', calc: { fn: 'count' }, prefix: '', suffix: '', emptyText: 'No value', binding: b([], { filters: [{ field: 'SyntheticCol12', op: 'equals', value: 'Open' }] }) };
const cards: DataCardsComponent = { id: 'c1', type: 'dataCards', caption: 'Cards', titleField: 'Title', statusField: 'SyntheticCol12', columns: 3, density: 'comfortable', statusAccent: true, maxCards: 12, emptyText: 'No items to show.', binding: b(['Title', 'SyntheticCol12']) };

const chart: DataChartComponent = { id: 'g1', type: 'dataChart', caption: 'Items by status', chart: { kind: 'bar', groupBy: 'SyntheticCol12', agg: 'count' }, showTable: true, emptyText: 'No data to chart.', binding: b(['SyntheticCol12']) };

function project(components: DataComponent[]): Project {
  const p = emptyProject();
  return { ...p, page: { ...p.page, exportProfile: 'interactive-safe', dataSources: [source], components: [...p.page.components, ...components] } };
}

function writePage(components: DataComponent[] = [table, kpi, cards]): string {
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-list-')), 'list-live.html');
  writeFileSync(path, renderPage(project(components), undefined, undefined, { listLive: true }), 'utf8');
  return path;
}

async function openAsHost(page: Page, path: string, results: unknown | undefined): Promise<string[]> {
  const requests: string[] = [];
  page.on('request', (r) => requests.push(r.url()));
  await page.addInitScript(
    ([res]) => {
      const w = window as unknown as Record<string, unknown>;
      if (res !== undefined) w.__LD_RESULTS__ = res;
      w.__posts = [];
      window.addEventListener('message', (e) => (w.__posts as unknown[]).push(e.data));
      w.__storageTouched = false;
      for (const name of ['localStorage', 'sessionStorage', 'indexedDB']) {
        try {
          Object.defineProperty(window, name, {
            get() {
              w.__storageTouched = true;
              throw new Error('storage blocked');
            },
          });
        } catch {
          /* ignore */
        }
      }
    },
    [results],
  );
  await page.goto(pathToFileURL(path).href);
  return requests;
}

const ok = () => ({ [KEY]: { ...LIST_FX.result, spItemUrl: KEY } });

test('the default build keeps Live SharePoint List disabled', async ({ page }) => {
  await page.goto(`${DEFAULT}/?panel=all`);
  await page.getByTestId('open-project').setInputFiles({ name: 'p.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(project([table]))) });
  await page.getByRole('button', { name: /^Data table: Items/ }).first().click();
  const live = page.getByLabel('Export mode').locator('option[value="live"]');
  await expect(live).toBeDisabled();
  await expect(page.getByTestId('list-live-config')).toHaveCount(0);
});

test('flagged build: live mode, source configuration with every notice and the acknowledgement; no permission gate', async ({ page }) => {
  await page.goto(`${FLAGGED}/?panel=all`);
  await page.getByTestId('open-project').setInputFiles({ name: 'p.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(project([table]))) });
  await page.getByRole('button', { name: /^Data table: Items/ }).first().click();
  await expect(page.getByLabel('Export mode')).toHaveValue('live');
  const cfg = page.getByTestId('list-live-config');
  await expect(cfg).toBeVisible();
  for (const t of ["SharePoint's HTML Page host may deliver additional readable list fields to the page runtime. Studio uses only the fields selected for this component.", 'Use Live SharePoint List only when everyone who can view this page is permitted to read the source list.', 'Studio has observed List LiveData only on a small test list.', 'Permission isolation was observed once in one test tenant', 'Everyone who can view this page should also be permitted to read the source SharePoint list.', 'The acknowledgement is configuration, not proof of permission', 'tenant-sensitive']) await expect(cfg).toContainText(t);
  await expect(cfg.getByRole('status')).toContainText('con***.sharepoint.com');
  await expect(cfg.getByRole('status')).not.toContainText(LIST_ID);
  await expect(page.getByText('stays blocked until', { exact: false })).toHaveCount(0);
  // invalid identifiers cannot be saved
  await cfg.getByLabel('List LiveData list id').fill('not-a-guid');
  await expect(cfg.getByRole('button', { name: 'Save List LiveData source' })).toBeDisabled();
});

test('flagged build: Advanced/Offline regional settings from a pasted response; the live config points to the data source', async ({ page }) => {
  await page.goto(`${FLAGGED}/?panel=all`);
  await page.getByTestId('open-project').setInputFiles({ name: 'p.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(project([table]))) });
  await page.getByRole('button', { name: /^Data table: Items/ }).first().click();
  await expect(page.getByTestId('live-regional-note')).toContainText('No regional settings yet');
  await page.getByTestId('data-panel').getByRole('button', { name: 'Synthetic list', exact: true }).click();
  const rp = page.getByTestId('regional-profile');
  await expect(rp).toContainText('No regional settings');
  await rp.getByText('Advanced / offline: set from SharePoint responses').click();
  await rp.getByLabel('RegionalSettings response').fill(JSON.stringify({ DateFormat: 1, DateSeparator: '/', DecimalSeparator: '.', DigitGrouping: '3;0', LocaleId: 2057, NegativeSign: '-', ThousandSeparator: ',', Time24: true, TimeSeparator: ':' }));
  await rp.getByRole('button', { name: 'Use these regional settings' }).click();
  const status = rp.getByRole('status', { name: 'Regional profile' });
  for (const x of ['From pasted SharePoint responses (Advanced/Offline)', 'en-GB (LCID 2057)', '24-hour', '9,999.99', 'Not verified']) await expect(status).toContainText(x);
  await expect(page.getByTestId('live-interpretation-SyntheticCol13')).toContainText('Regional parsing enabled.');
  await expect(page.getByTestId('live-regional-note')).toContainText('Regional settings for reading LiveData values are set on the data source');
  await rp.getByLabel('RegionalSettings response').fill('garbage');
  await rp.getByRole('button', { name: 'Use these regional settings' }).click();
  await expect(rp.getByRole('alert')).toContainText('This is not a SharePoint RegionalSettings response');
  await rp.getByRole('button', { name: 'Remove regional profile' }).click();
  await expect(rp).toContainText('No regional settings');
});

test('exported runtime in Chromium: projected Table/KPI/Cards, no network, no storage, fixed refresh message', async ({ page }) => {
  const requests = await openAsHost(page, writePage(), ok());
  await expect(page.locator('[data-sphs-list-live="table"]')).toHaveAttribute('data-sphs-state', 'LIVE');
  await expect(page.locator('[data-sphs-list-live="table"] tbody tr')).toHaveCount(23);
  await expect(page.locator('[data-sphs-list-live="kpi"] .sphs-kpi__value')).not.toHaveText('');
  await expect(page.locator('[data-sphs-list-live="kpi"]')).toContainText('Calculated from the LiveData rows SharePoint currently delivered to you (23 rows).');
  await expect(page.locator('[data-sphs-list-live="cards"] li')).toHaveCount(12);
  const text = await page.locator('body').innerText();
  for (const leak of ['Alex Example', '00000000-0000-4000', 'contoso']) expect(text, leak).not.toContain(leak);
  await page.locator('.sphs-list-live__refresh').first().click();
  await expect(page.locator('.sphs-list-live__refresh').first()).toBeDisabled(); // cooldown: no rapid refresh
  // the message event is delivered asynchronously
  await expect.poll(() => page.evaluate(() => (window as unknown as { __posts: unknown[] }).__posts)).toEqual([{ type: 'ka-html-viewer-refresh' }]);
  expect(await page.evaluate(() => (window as unknown as { __storageTouched: boolean }).__storageTouched)).toBe(false);
  expect(requests.filter((u) => !u.startsWith('file:'))).toEqual([]);
});

async function axeViolations(browser: Browser, path: string, results: unknown): Promise<unknown[]> {
  const context = await browser.newContext({ bypassCSP: true });
  const page = await context.newPage();
  await openAsHost(page, path, results);
  await page.waitForSelector('[data-sphs-list-live]:not([data-sphs-state="LOADING"])');
  await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'best-practice'] } })).violations.map((x) => ({ id: x.id, nodes: x.nodes.slice(0, 2).map((n) => n.html.slice(0, 160)) }));
  });
  await context.close();
  return v;
}

test('axe: live, loading-replaced states, access denied, no prefetch, malformed, empty list and a live component whose snapshot was dropped', async ({ browser }) => {
  const snapTable: DataTableComponent = { ...table, binding: { ...table.binding, snapshot: { takenAt: '2026-11-01T10:00:00.000Z', confirmedAt: '2026-11-01T10:00:00.000Z', fields: ['Title', 'SyntheticCol12'], rows: [{ id: '1', values: { Title: 'Snapshot row', SyntheticCol12: 'Open' } }], partial: false, filtersKey: '[]' } } };
  const cases: [string, unknown, DataComponent[]?][] = [
    ['live', ok()],
    ['denied', { [KEY]: { error: 'x', errorCode: 'accessDenied' } }],
    ['no-prefetch', undefined],
    ['malformed', { [KEY]: withContent('{"headers":') }],
    ['empty', { [KEY]: withContent({ headers: LIST_FX.result.content ? (JSON.parse(LIST_FX.result.content) as { headers: string[] }).headers : [], rows: [] }) }],
    ['fallback', undefined, [snapTable, kpi]],
  ];
  for (const [name, res, comps] of cases) {
    expect(await axeViolations(browser, writePage(comps), res), name).toEqual([]);
  }
});

test('keyboard: the table region and the refresh control are reachable and labelled', async ({ page }) => {
  await openAsHost(page, writePage([table]), ok());
  await page.keyboard.press('Tab');
  await expect(page.locator(':focus')).toHaveAttribute('role', 'region');
  await page.keyboard.press('Tab');
  await expect(page.locator(':focus')).toHaveText('Refresh data');
});

test('interactive live table: keyboard search, sort and pages; axe clean', async ({ page, browser }) => {
  const it: DataTableComponent = { ...table, interactive: { search: true, sortable: true, pageSize: 10 } };
  const path = writePage([it]);
  const requests = await openAsHost(page, path, ok());
  const s = page.locator('[data-sphs-list-live="table"]');
  await expect(s.locator('tbody tr')).toHaveCount(10);
  await page.keyboard.press('Tab');
  await expect(page.locator(':focus')).toHaveAttribute('type', 'search');
  await page.keyboard.type('Synthetic item 2');
  await expect(s.locator('p.sphs-data-note[role="status"]')).toContainText('matching rows');
  await page.keyboard.press('Tab'); // clear search
  await expect(page.locator(':focus')).toHaveText('Clear search');
  await page.keyboard.press('Tab'); // rows per page
  await page.keyboard.press('Tab'); // region
  await page.keyboard.press('Tab'); // first sort button
  await expect(page.locator(':focus')).toHaveText('Title');
  await page.keyboard.press('Enter');
  await expect(s.locator('th[aria-sort]')).toHaveAttribute('aria-sort', 'descending');
  await page.locator('input[type="search"]').fill('');
  await s.getByRole('button', { name: 'Next page' }).click();
  await expect(s.locator('p.sphs-data-note[role="status"]')).toContainText('Page 2 of 3');
  expect(requests.filter((u) => !u.startsWith('file:'))).toEqual([]);
  expect(await axeViolations(browser, path, ok())).toEqual([]);
});

test('live chart page component: SVG and data table from delivered rows, no network; axe clean', async ({ page, browser }) => {
  const path = writePage([chart, { ...chart, id: 'g2', caption: 'Items by status (doughnut)', chart: { ...chart.chart, kind: 'doughnut' } }]);
  const requests = await openAsHost(page, path, ok());
  const s = page.locator('[data-sphs-list-live="chart"]').first();
  await expect(s).toHaveAttribute('data-sphs-state', 'LIVE');
  await expect(s.locator('svg[role="img"]')).toBeVisible();
  await expect(s.locator('table tbody tr').first()).toBeVisible();
  await expect(s).toContainText('Drawn from the LiveData rows SharePoint currently delivered to you');
  expect(requests.filter((u) => !u.startsWith('file:'))).toEqual([]);
  expect(await axeViolations(browser, path, ok())).toEqual([]);
});

test('axe: static chart foundation (bar, line, doughnut) with summary and data table', async ({ browser }) => {
  const { chartViewModel } = await import('../src/core/data/chart');
  const { renderChart } = await import('../src/core/export/renderChart');
  const recs = Array.from({ length: 23 }, (_, i) => ({ id: String(i), values: { SyntheticCol12: ['Open', 'Done', 'Waiting'][i % 3] ?? 'Open', SyntheticCol13: i } }));
  const charts = (['bar', 'line', 'doughnut'] as const).map((type) => renderChart(chartViewModel(recs, LIST_SCHEMA, { type, title: `Items by status (${type})`, groupBy: 'SyntheticCol12', agg: 'count' }), type)).join('\n');
  const context = await browser.newContext();
  const page = await context.newPage();
  await page.setContent(`<!doctype html><html lang="en"><head><title>Charts</title></head><body><main><h1>Charts</h1>${charts}</main></body></html>`);
  await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string }[] }> } };
    return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'best-practice'] } })).violations.map((x) => x.id);
  });
  expect(v).toEqual([]);
  await context.close();
});

test('grouped export blockers + Configure data mode jump + disabled batch Live mode in default build', async ({ page }) => {
  const previewProject: Project = {
    ...project([table, kpi, cards, chart].map((c) => ({ ...c, binding: { ...c.binding, mode: 'design-preview' } }))),
  };
  await page.goto(`${DEFAULT}/?panel=all`);
  await page.getByTestId('open-project').setInputFiles({
    name: 'p.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(previewProject)),
  });

  const readiness = page.getByTestId('export-readiness-panel');
  await expect(readiness).toContainText('4 components use Preview-only data from “Synthetic list”');
  await expect(readiness.getByText('Affected components (4)')).toBeVisible();
  await readiness.getByRole('button', { name: 'Configure data mode' }).click();
  await expect(page.getByTestId('source-modes')).toBeFocused();
  await expect(page.getByRole('button', { name: 'Apply Live mode to all compatible components using this source' })).toBeDisabled();
});

test('flagged build: source-level Apply Live mode switches compatible components, clears readiness blocker, saves with 0 rows, and is axe clean', async ({ page }) => {
  const previewProject: Project = {
    ...project([table, kpi, cards, chart].map((c) => ({ ...c, binding: { ...c.binding, mode: 'design-preview' } }))),
  };
  await page.goto(`${FLAGGED}/?panel=all`);
  await page.getByTestId('open-project').setInputFiles({
    name: 'p.json',
    mimeType: 'application/json',
    buffer: Buffer.from(JSON.stringify(previewProject)),
  });

  const readiness = page.getByTestId('export-readiness-panel');
  await expect(readiness).toContainText('4 components use Preview-only data from “Synthetic list”');
  await readiness.getByRole('button', { name: 'Configure data mode' }).click();

  await page.getByRole('button', { name: 'Apply Live mode to all compatible components using this source' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Switched 4 compatible component(s) to Live SharePoint List mode');
  await expect(readiness).not.toContainText('Preview-only data');
  await expect(readiness.getByTestId('readiness-export-btn')).toBeEnabled();

  // Save & reopen preserves Live mode and 0 rows (accept tenant-sensitive confirm dialog)
  page.once('dialog', (d) => void d.accept());
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    page.getByRole('button', { name: 'Save project' }).click(),
  ]);
  const dlPath = await download.path();
  expect(dlPath).toBeTruthy();
  const saved = readFileSync(dlPath!, 'utf8');
  expect(saved).not.toContain('"snapshot"');
  await page.getByTestId('open-project').setInputFiles(dlPath!);
  await expect(readiness).not.toContainText('Preview-only data');
  await expect(page.getByTestId('source-modes')).toContainText('Snapshot rows embedded at rest: 0');

  await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string }[] }> } };
    return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
  });
  expect(v).toEqual([]);
});

test('V08-T15: live dataKpi extras (icon, badge, target progress) render from delivered rows, no network, axe clean, no overflow at 320 px', async ({ page, browser }) => {
  const rich: DataKpiComponent = { ...kpi, icon: 'list-checks', badge: 'Live', target: { value: 20, label: 'goal' } };
  const path = writePage([rich, { ...kpi, id: 'k2', label: 'Open items (plain)' }]);
  await page.setViewportSize({ width: 320, height: 800 });
  const requests = await openAsHost(page, path, ok());
  const k = page.locator('[data-sphs-list-live="kpi"]').first();
  await expect(k).toHaveAttribute('data-sphs-state', 'LIVE');
  await expect(k.locator('.sphs-kpi__badge')).toHaveText('Live');
  await expect(k.locator('.sphs-kpi__icon svg')).toHaveCount(1);
  await expect(k.locator('.sphs-kpi__progress-text')).toHaveText(/^\d+(\.\d)?% of goal$/);
  await expect(k.locator('.sphs-kpi__bar')).toHaveAttribute('aria-hidden', 'true');
  expect(await k.locator('.sphs-kpi__fill').evaluate((e) => e.getBoundingClientRect().width)).toBeGreaterThan(0);
  await expect(page.locator('[data-sphs-list-live="kpi"]').nth(1).locator('.sphs-kpi__progress')).toHaveCount(0);
  expect(await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth)).toBe(false);
  expect(requests.filter((u) => !u.startsWith('file:'))).toEqual([]);
  expect(await page.evaluate(() => (window as unknown as { __storageTouched: boolean }).__storageTouched)).toBe(false);
  expect(await axeViolations(browser, path, ok())).toEqual([]);
});
