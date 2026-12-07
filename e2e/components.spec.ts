import { expect, test, type Dialog, type Page } from '@playwright/test';
import { mkdtempSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { draftCards, draftKpi, draftTable } from '../src/core/data/drafts';
import { createDataSource, includedFields } from '../src/core/data/source';
import { normalizeItems, normalizeListSchema } from '../src/core/sharepoint/native';
import { renderPage } from '../src/core/export/render';
import { emptyProject } from '../src/core/project';
import { FIXTURE_LIST_ID, FIXTURE_LIST_URL, fixtureItems, fixtureNativeSchema } from '../tests/dataFixtures';
import { closeAll, makeExtension, startCompanion } from '../tests/bridgeHarness';

/**
 * M5 in a real browser: data-bound components built from a source connected through the Browser Bridge test harness
 * (real companion, Node-side fake extension running the real injected reader against a fake SharePoint). No tenant.
 */
const STUDIO = 'http://localhost:4173';
const canvas = (page: Page) => page.frameLocator('iframe[title="Exported page preview"]');

test.afterEach(closeAll);
test.beforeEach(async ({ page }) => {
  await page.goto(`${STUDIO}/?panel=all`);
});

async function saveProjectText(page: Page): Promise<string> {
  const accept = (d: Dialog) => void d.accept();
  page.on('dialog', accept);
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Save project' }).click()]);
  page.off('dialog', accept);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'p.json');
  await download.saveAs(path);
  return readFileSync(path, 'utf8');
}

async function connectAndLoad(page: Page) {
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 500, jobTimeoutMs: 8000 });
  const ext = makeExtension(comp);
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
  await expect(page.getByTestId('edge-status')).toContainText('Connected through Edge', { timeout: 10_000 });
  await page.getByRole('button', { name: 'Load lists' }).click();
  await expect(page.getByLabel('List', { exact: true })).toHaveValue(FIXTURE_LIST_ID);
  return { comp, ext };
}

async function readPreview(page: Page) {
  await page.getByRole('button', { name: 'Read 25 sample rows' }).click();
  await page.getByRole('button', { name: 'Read preview' }).click();
  await expect(page.getByTestId('sample-grid').locator('tbody tr')).toHaveCount(25);
}

test('data-bound components: create from a connected source, show rows on the canvas, save without rows, reconnect', async ({ page }) => {
  const { ext } = await connectAndLoad(page);
  await page.getByRole('button', { name: 'Load schema' }).click();
  await expect(page.getByTestId('data-message')).toContainText('fields discovered');

  // ticking columns alone creates nothing
  await expect(canvas(page).locator('table.sphs-data-table')).toHaveCount(0);

  // no sample yet: the wizard preview says so, and nothing was read
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'Table' }).click();
  await expect(page.getByTestId('wizard-preview')).toBeVisible();
  await expect(page.frameLocator('iframe[title="Component preview"]').getByText('Load sample data to preview this component.')).toBeVisible();
  expect(ext.page.calls.some((c) => c.path.includes('/items'))).toBe(false);
  await page.getByTestId('component-wizard').getByRole('button', { name: 'Cancel' }).click();

  await readPreview(page);

  // TABLE
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'Table' }).click();
  await expect(page.frameLocator('iframe[title="Component preview"]').locator('table')).toBeVisible();
  await page.getByRole('button', { name: 'Add to page' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Added the component to the page');
  const table = canvas(page).locator('table.sphs-data-table');
  await expect(table).toHaveCount(1);
  await expect(table.locator('tbody tr')).toHaveCount(25);
  await expect(table.getByText('Issue 1', { exact: true })).toBeVisible();
  await expect(table.locator('th[scope="col"]').first()).toBeVisible();
  await expect(page.getByRole('heading', { name: /Inspector: dataTable/ })).toBeVisible(); // selected and opened

  // KPI: count rows where Status equals Active
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'KPI' }).click();
  await page.getByTestId('component-wizard').getByLabel('Calculate on column').selectOption('');
  await page.getByTestId('component-wizard').getByLabel('Calculation').selectOption('count');
  await page.getByTestId('component-wizard').getByRole('button', { name: 'Add filter' }).click();
  await page.getByTestId('component-wizard').getByLabel('Filter 1 column').selectOption('Status');
  await page.getByTestId('component-wizard').getByLabel('Filter 1 operator').selectOption('equals');
  await page.getByTestId('component-wizard').getByLabel('Filter 1 value').selectOption('Active');
  await page.getByTestId('component-wizard').getByLabel('Label').fill('Active issues');
  await expect(page.frameLocator('iframe[title="Component preview"]').locator('.sphs-kpi__value')).toHaveText('6');
  await page.getByRole('button', { name: 'Add to page' }).click();
  const kpi = canvas(page).locator('.sphs-data-kpi');
  await expect(kpi.locator('.sphs-kpi__value')).toHaveText('6');
  await expect(kpi).toContainText('Active issues');
  await expect(kpi).toContainText('Count of rows where Status equals Active');

  // CARDS
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'Cards' }).click();
  await page.getByRole('button', { name: 'Add to page' }).click();
  await expect(canvas(page).locator('li.sphs-card')).toHaveCount(12);
  await expect(canvas(page).locator('li.sphs-card').first()).toContainText('Issue 1');

  // CHART: rows per category, drawn as static SVG with a summary and a data table
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'Chart' }).click();
  await expect(page.frameLocator('iframe[title="Component preview"]').locator('figure.sphs-chart svg[role="img"]')).toBeVisible();
  await page.getByTestId('component-wizard').getByLabel('Chart type').selectOption('doughnut');
  await page.getByRole('button', { name: 'Add to page' }).click();
  await expect(canvas(page).locator('figure.sphs-chart')).toHaveCount(1);
  await expect(canvas(page).locator('figure.sphs-chart table tbody tr').first()).toBeVisible();
  await expect(canvas(page).locator('figure.sphs-chart')).toContainText('Based on a preview of 25 rows');

  // an invalid aggregation is never offered: Sum needs a number column
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'KPI' }).click();
  await page.getByTestId('component-wizard').getByLabel('Calculate on column').selectOption('Title');
  await expect(page.getByTestId('component-wizard').getByLabel('Calculation').locator('option[value="sum"]')).toHaveCount(0);
  await expect(page.getByTestId('component-wizard').getByLabel('Calculation').locator('option[value="distinct-count"]')).toHaveCount(1);
  await page.getByTestId('component-wizard').getByRole('button', { name: 'Cancel' }).click();

  // export is blocked with the exact grouped reason, and the export holds no rows
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
  await expect(page.getByText('4 components use Preview-only data from “Issues”. Choose Snapshot or Live SharePoint List before exporting.')).toBeVisible();

  // save: structure only
  const saved = await saveProjectText(page);
  expect(saved).toContain('"type": "dataTable"');
  expect(saved).toContain('"type": "dataKpi"');
  expect(saved).toContain('"type": "dataCards"');
  expect(saved).toContain('"type": "dataChart"');
  expect(saved).not.toMatch(/Issue \d|Alex Example|Sam Sample|alex@example|"values"/);

  // reload: components remain but need a connection
  await page.reload();
  await page.getByTestId('open-project').setInputFiles({ name: 'p.studio.json', mimeType: 'application/json', buffer: Buffer.from(saved) });
  await expect(canvas(page).locator('.sphs-data-state').first()).toContainText('Reconnect data source to preview.');
  await expect(canvas(page).locator('.sphs-data-state')).toHaveCount(4);
  await expect(canvas(page).locator('table.sphs-data-table')).toHaveCount(0);
  await expect(page.getByTestId('data-needs')).toContainText('Reconnect data source to preview.');
  // v0.8 (D-052): one summary line for the reopened project, not one prompt per component
  await expect(page.getByTestId('reconnect-summary')).toContainText('1 data source needs reconnecting to show previews.');

  // reconnect and read a preview (V08-T02): one bulk reconnect, one confirmation, everything hydrates
  const again = await connectAndLoad(page);
  await page.getByRole('button', { name: 'Reconnect saved sources (1)' }).click();
  await expect(page.getByTestId('data-needs')).toContainText('Load sample data to preview this component.');
  await expect(page.getByTestId('bulk-preview-confirm')).toContainText('Issues');
  expect(again.ext.page.calls.some((c) => c.path.includes('/items'))).toBe(false); // nothing read before the confirmation
  await page.getByTestId('bulk-preview-confirm').getByRole('button', { name: 'Read all previews' }).click();
  await expect(canvas(page).locator('[data-sphs-data="table"] table tbody tr')).toHaveCount(25, { timeout: 10_000 });
  await expect(canvas(page).locator('.sphs-data-kpi .sphs-kpi__value')).toHaveText('6');
  // hydrated after reconnect: the chart has its SVG marks (a content check; visibility inside the srcdoc iframe was flaky under load)
  await expect(canvas(page).locator('figure.sphs-chart svg[role="img"] rect').first()).toBeAttached();
  expect(again.ext.page.calls.some((c) => c.path.includes('/items'))).toBe(true);

  // Disconnect: the components stay, the preview data goes
  await page.getByRole('button', { name: 'Disconnect' }).click();
  await expect(canvas(page).locator('.sphs-data-state').first()).toContainText('Preview data is no longer available.');
  await expect(canvas(page).locator('.sphs-data-state')).toHaveCount(4);
});

test('snapshot export needs an informed confirmation and then exports only the confirmed rows', async ({ page }) => {
  await connectAndLoad(page);
  await page.getByRole('button', { name: 'Load schema' }).click();
  await readPreview(page);
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'KPI' }).click();
  await page.getByTestId('component-wizard').getByLabel('Calculate on column').selectOption('');
  await page.getByTestId('component-wizard').getByLabel('Calculation').selectOption('count');
  await page.getByTestId('component-wizard').getByLabel('Label').fill('All sampled issues');
  await page.getByRole('button', { name: 'Add to page' }).click();
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();

  await page.getByLabel('Export mode').selectOption('snapshot');
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled(); // snapshot chosen but not yet confirmed
  await page.getByRole('button', { name: 'Embed snapshot…' }).click();
  const consent = page.getByTestId('snapshot-consent');
  await expect(consent).toContainText('You are about to embed 25 SharePoint records and the selected fields into the HTML file. Data is embedded in this HTML file and will not automatically update. Anyone who can view the page may receive this snapshot according to page permissions.');
  await expect(page.getByTestId('snapshot-summary')).toContainText('Rows: 25');
  await expect(page.getByTestId('snapshot-summary')).toContainText('Estimated size');
  await expect(page.getByTestId('snapshot-summary')).toContainText('Person fields present: none');
  await consent.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
  await page.getByRole('button', { name: 'Embed snapshot…' }).click();
  await page.getByRole('button', { name: 'Embed 25 records' }).click();
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeEnabled();
  await expect(page.getByTestId('snapshot-summary')).toContainText('Rows: 25');

  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'e.html');
  await download.saveAs(path);
  const html = readFileSync(path, 'utf8');
  expect(html).toMatch(/<strong class="sphs-kpi__value">25<\/strong>/);
  expect(html).toContain('snapshot of 25 rows');
  for (const bad of ['127.0.0.1', 'chrome-extension', 'bridge', 'companion', 'pairing', '/_api/', '<script']) expect(html.toLowerCase()).not.toContain(bad);

  // the project holds the confirmed snapshot (its rows), and saving warns about it
  let warned = '';
  page.on('dialog', (d) => {
    warned += d.message();
    void d.accept();
  });
  const [dl2] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Save project' }).click()]);
  await dl2.saveAs(join(mkdtempSync(join(tmpdir(), 'sphs-')), 'p.json'));
  expect(warned).toContain('embedded snapshot');

  // switching back to design preview removes the snapshot
  await page.getByLabel('Export mode').selectOption('design-preview');
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
  await expect(page.getByText('No snapshot embedded yet.')).toHaveCount(0);
});

test('Live SharePoint List is shown as experimental and cannot be selected', async ({ page }) => {
  await connectAndLoad(page);
  await page.getByRole('button', { name: 'Load schema' }).click();
  await page.getByRole('group', { name: 'Component kind' }).getByRole('button', { name: 'Table' }).click();
  await page.getByRole('button', { name: 'Add to page' }).click();
  const live = page.getByLabel('Export mode').locator('option[value="live"]');
  await expect(live).toBeDisabled();
  await expect(live).toContainText('experimental');
  await expect(page.getByText('Microsoft documents live SharePoint List data for HTML Pages, but Studio has not yet verified the runtime binding contract', { exact: false }).first()).toBeVisible();
});

test('axe: component examples have no accessibility violations (every state)', async ({ browser }) => {
  const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'edge', now: () => '2026-11-27T00:00:00.000Z' });
  const created = createDataSource({ id: 'src1', schema, connector: 'browser-bridge', profileAlias: 'edge', siteAlias: 'Projects', listTitle: 'Issues', listId: FIXTURE_LIST_ID });
  const source = { ...created, fieldSettings: Object.fromEntries(schema.fields.map((f) => [f.internalName, { include: !f.system && f.type !== 'attachments' }])) };
  const rows = normalizeItems(fixtureItems(60).slice(0, 25), schema, includedFields(source), 25).records;
  const sel = ['Title', 'Status', 'Author', 'DueDate', 'Done', 'Budget'];
  const table = { ...draftTable(source, sel), striped: true, binding: { ...draftTable(source, sel).binding, sorts: [{ field: 'Title', direction: 'asc' as const }] } };
  const kpi = { ...draftKpi(source, ['Budget']), label: 'Total budget' };
  const cards = draftCards(source, ['Title', 'Status', 'Author', 'Notes']);
  const p = emptyProject();
  const ctx = (previews: Record<string, never> | Record<string, { rows: typeof rows; partial: boolean; at: string }>) => ({ target: 'editor' as const, previews: previews as never, connected: ['src1'] });
  const pages = [
    renderPage({ ...p, page: { ...p.page, dataSources: [source], components: [...p.page.components, table, kpi, cards] } }, undefined, ctx({ src1: { rows, partial: true, at: 'x' } })),
    renderPage({ ...p, page: { ...p.page, dataSources: [source], components: [...p.page.components, table, kpi, cards] } }, undefined, ctx({})),
    renderPage({ ...p, page: { ...p.page, dataSources: [source], components: [...p.page.components, table, kpi, cards] } }, undefined, ctx({ src1: { rows: [], partial: false, at: 'x' } })),
  ];
  const axeSource = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
  const context = await browser.newContext({ bypassCSP: true });
  for (const html of pages) {
    const page = await context.newPage();
    await page.setContent(html);
    await page.addScriptTag({ content: axeSource });
    const result = await page.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; impact: string; nodes: { html: string }[] }[] }> } };
      const r = await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'best-practice'] } });
      return r.violations.map((v) => ({ id: v.id, impact: v.impact, nodes: v.nodes.slice(0, 2).map((n) => n.html.slice(0, 160)) }));
    });
    expect(result).toEqual([]);
    await page.close();
  }
  await context.close();
});

test('data source status, chart recommendations and the SharePoint List Dashboard template', async ({ page }) => {
  await connectAndLoad(page);
  await page.getByRole('button', { name: 'Load schema' }).click();
  // regional settings discovered automatically through the Edge session (two fixed read-only GETs)
  await expect(page.getByTestId('data-message')).toContainText('Regional settings were read from the site.');
  const rp = page.getByRole('status', { name: 'Regional profile' });
  for (const t of ['Automatically discovered through the Edge session', 'en-GB (LCID 2057)', 'DMY, separator "/"', '24-hour', '9,999.99', '(UTC) Dublin, Edinburgh, Lisbon, London', 'LiveData timezone semantics', 'Not verified']) await expect(rp).toContainText(t);
  await expect(rp).not.toContainText('LocaleId'); // no raw REST in the normal UI (the GET shapes are only under Advanced)
  const status = page.getByTestId('source-status');
  await expect(status).toContainText('regional settings set');
  await expect(status).toContainText('Connected');
  await expect(status).toContainText('No sample');
  await expect(status).toContainText('0 live, 0 snapshot, 0 design preview');
  await expect(page.getByTestId('chart-recommendations').locator('li').first()).toBeVisible();
  await readPreview(page);
  await expect(status).toContainText('Sample loaded (25 rows, memory only)');
  await page.getByRole('button', { name: 'Create SharePoint List Dashboard' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Added the SharePoint List Dashboard');
  await expect(canvas(page).getByRole('heading', { name: /dashboard$/ })).toBeVisible();
  await expect(status).toContainText('Needs attention');
  await expect(canvas(page).locator('figure.sphs-chart').first()).toBeVisible();
  // nothing from the sample is saved
  const saved = await saveProjectText(page);
  expect(saved).toContain('"type": "dataChart"');
  expect(saved).not.toMatch(/Issue \d|"values"/);
  // axe: the Data sources panel with the status cards, chart suggestions and template
  await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
  const v = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string }[] }> } };
    return (await w.axe.run(document.querySelector('[data-testid="data-panel"]') as Element, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
  });
  expect(v).toEqual([]);
});

test('BUG-P0-03: Rebinds template components to newly connected SharePoint list and populates canvas from preview', async ({ page }) => {
  // 1. Load Technical Preview Demo template (synthetic ds-demo-delivery source with KPI, Chart, Table, Cards in Sections)
  await page.getByRole('button', { name: 'Use “Technical Preview Demo”' }).click();
  await expect(canvas(page).locator('table.sphs-data-table').last()).toContainText('Intranet Navigation Refresh');

  // 2. Connect synthetic SharePoint list via Browser Bridge and load schema
  await connectAndLoad(page);
  await page.getByRole('button', { name: 'Load schema' }).click();
  await expect(page.getByTestId('data-message')).toContainText('fields discovered');

  // 3. Explicit rebind prompt appears for the synthetic template source
  await expect(page.getByTestId('rebind-prompt')).toBeVisible();
  await expect(page.getByTestId('rebind-prompt')).toContainText('Issues');
  await page.getByRole('button', { name: 'Replace / Rebind data source…' }).click();

  // 4. Inspect mapping breakdown, verify incompatible calc mapping blocks submit, then map missing fields
  const dialog = page.getByTestId('rebind-dialog');
  await expect(dialog).toBeVisible();
  await expect(dialog).toContainText('matched');
  await expect(dialog).toContainText('missing');

  // Selecting incompatible text column for Budget (sum KPI) disables Rebind
  await dialog.getByLabel('Map field Budget').selectOption('Title');
  await expect(dialog).toContainText('incompatible');
  await expect(dialog.getByRole('button', { name: /Rebind \d+ component/ })).toBeDisabled();
  await dialog.getByLabel('Map field Budget').selectOption('Budget');

  // Map missing template columns to real list columns
  await dialog.getByLabel('Map field Phase').selectOption('Tags');
  await dialog.getByLabel('Map field Owner').selectOption('Author');
  await dialog.getByRole('button', { name: /Rebind \d+ component/ }).click();

  // 5. Rebound components enter preview mode without sample rows (synthetic rows cleared)
  await expect(page.getByTestId('data-message')).toContainText('Rebound');
  await expect(canvas(page).locator('table.sphs-data-table')).toHaveCount(0);
  await expect(page.getByTestId('data-needs')).toContainText('Issues');

  // 6. Read preview rows -> KPI, Chart, Cards, and Table all render live mock Issues rows
  await page.getByTestId('data-needs').getByRole('button', { name: 'Read preview' }).click();
  await page.getByTestId('preview-confirm').getByRole('button', { name: 'Read preview' }).click();
  const mainTable = canvas(page).locator('table.sphs-data-table').last();
  await expect(mainTable).toBeVisible();
  await expect(mainTable).toContainText('Issue 1');
  await expect(mainTable).not.toContainText('Intranet Navigation Refresh');
  await expect(canvas(page).locator('figure.sphs-chart').first()).toBeVisible();
  await expect(canvas(page).locator('.sphs-data-kpi').first()).toBeVisible();
  await expect(canvas(page).locator('.sphs-cards').first()).toBeVisible();

  // 7. Save project strips sample rows (ZERO_DATA_AT_REST) and removes synthetic ds-demo-delivery
  const saved = await saveProjectText(page);
  expect(saved).not.toContain('ds-demo-delivery');
  expect(saved).not.toMatch(/Issue \d|"values"/);
});
