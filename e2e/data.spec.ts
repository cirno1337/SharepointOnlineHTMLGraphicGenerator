import { expect, test, type Page } from '@playwright/test';
import { mkdtempSync, readFileSync } from 'node:fs';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createCompanionServer } from '../companion/server';
import { createPairing } from '../src/core/bridge/protocol';
import type { CliOperation, CliOperationRunner } from '../src/core/connectors/cli/operations';
import { createSchemaFile, serializeSchemaFile } from '../src/core/data/schemaFile';
import { createDataSource } from '../src/core/data/source';
import { createRequire } from 'node:module';
import type { DataComponent } from '../src/core/data/binding';
import { buildDashboard, planDashboard } from '../src/core/data/dashboardPlan';
import { buildSnapshot } from '../src/core/data/snapshot';
import type { StudioRecord, StudioValue } from '../src/core/data/types';
import type { PreviewSample } from '../src/core/data/viewModel';
import { renderPage } from '../src/core/export/render';
import { emptyProject, type Component, type Project } from '../src/core/project';
import { THEME_PRESETS } from '../src/core/theme/schema';
import { normalizeListSchema } from '../src/core/sharepoint/native';
import { FIXTURE_HOST, FIXTURE_LIST_ID, FIXTURE_LIST_URL, fixtureItems, fixtureNativeSchema } from '../tests/dataFixtures';

const STUDIO = 'http://localhost:4173';

function schemaFileBuffer(): Buffer {
  const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'file', now: () => '2026-11-27T00:00:00.000Z' });
  const ds = createDataSource({ id: 'x', schema, connector: 'schema-import', profileAlias: 'file', siteAlias: 'Projects', listTitle: 'Issues', listId: FIXTURE_LIST_ID });
  return Buffer.from(serializeSchemaFile(createSchemaFile(ds, { listId: FIXTURE_LIST_ID })));
}

async function importSchema(page: Page) {
  await page.getByTestId('import-schema').setInputFiles({ name: 'issues.sphs-schema.json', mimeType: 'application/json', buffer: schemaFileBuffer() });
  await expect(page.getByTestId('data-message')).toContainText('Imported the schema of "Issues"');
}

async function saveProjectText(page: Page): Promise<string> {
  page.once('dialog', (d) => void d.accept());
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Save project' }).click()]);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'p.json');
  await download.saveAs(path);
  return readFileSync(path, 'utf8');
}

async function exportHtml(page: Page): Promise<string> {
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'e.html');
  await download.saveAs(path);
  return readFileSync(path, 'utf8');
}

function fakeRunner(mode: 'ok' | 'denied' | 'signed-out' = 'ok'): CliOperationRunner & { calls: CliOperation[] } {
  const calls: CliOperation[] = [];
  const nat = fixtureNativeSchema();
  return {
    calls,
    execute(op) {
      calls.push(op);
      if (mode === 'signed-out' && op.type === 'status') return Promise.resolve({ exitCode: 0, stdout: 'false', stderr: '' });
      if (mode === 'denied' && (op.type === 'lists' || op.type === 'list-get')) return Promise.resolve({ exitCode: 1, stdout: '', stderr: 'Error: 403 Forbidden for alice@example.com' });
      const out: Record<string, string> = {
        version: '"v12.1.0"',
        status: JSON.stringify({ connectedAs: 'alice@example.com', authType: 'DeviceCode', appTenant: 'common' }),
        lists: JSON.stringify([{ Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } }]),
        'list-get': JSON.stringify({ Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } }),
        fields: JSON.stringify(nat.fields),
        'items-preview': JSON.stringify(fixtureItems(60).slice(0, op.type === 'items-preview' ? op.top : 1)),
      };
      return Promise.resolve({ exitCode: 0, stdout: out[op.type] ?? '{}', stderr: '' });
    },
  };
}

async function startCompanion(runner: CliOperationRunner) {
  const challenge = createPairing({ host: FIXTURE_HOST, origin: STUDIO, allowedOperations: ['schema', 'preview'] });
  const server = createCompanionServer({ challenge, runner, allowedOrigins: [STUDIO] });
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r));
  return { server, port: (server.address() as AddressInfo).port, code: `${challenge.pairingId}.${challenge.nonce}` };
}

test.beforeEach(async ({ page }) => {
  await page.goto(`${STUDIO}/?panel=all`);
});

test('a pasted list URL is parsed locally and bad URLs are explained', async ({ page }) => {
  const url = page.getByLabel('Site or list URL');
  await url.fill(FIXTURE_LIST_URL);
  await expect(page.getByTestId('parsed-target')).toContainText('https://contoso.sharepoint.com/sites/Projects');
  await expect(page.getByTestId('parsed-target')).toContainText('Issues');
  for (const [bad, text] of [
    ['javascript:alert(1)', 'Only https://'],
    ['https://contoso.sharepoint.com.evil.com/sites/x', 'not a SharePoint Online host'],
    ['https://user:pw@contoso.sharepoint.com/sites/x', 'user name or password'],
    ['/sites/x/Lists/y', 'needs a site URL'],
    ['not a url', 'spaces or control characters'],
  ] as const) {
    await url.fill(bad);
    await expect(page.getByRole('alert').filter({ hasText: text })).toBeVisible();
    await expect(page.getByTestId('parsed-target')).toHaveCount(0);
  }
});

test('schema import: grid, system fields hidden by default, override, suggestions, saved without samples', async ({ page }) => {
  await importSchema(page);
  const grid = page.getByTestId('schema-grid');
  await expect(grid).toContainText('Status');
  await expect(grid).not.toContainText('_UIVersionString');
  await expect(page.getByLabel('Include Title')).toBeChecked();
  await expect(page.getByLabel('Include Weird')).not.toBeChecked(); // unsupported type excluded by default
  await page.getByLabel('Show system fields (advanced)').check();
  await expect(grid).toContainText('_UIVersionString');
  await expect(page.getByLabel('Include Version')).not.toBeChecked();
  await page.getByLabel('Show system fields (advanced)').uncheck();

  await page.getByLabel('Display Priority as').selectOption('percentage');
  await expect(page.getByLabel('Display Priority as')).toHaveValue('percentage');

  const suggestions = page.getByTestId('suggestions');
  await expect(suggestions).toContainText('Status is a Choice field with 4 configured values');
  await expect(suggestions).toContainText('Only display names are kept');
  await suggestions.getByRole('button', { name: 'Accept' }).first().click();
  await expect(suggestions.getByRole('button', { name: 'Accepted' })).toHaveCount(1);

  const saved = await saveProjectText(page);
  expect(saved).toContain('"displayType": "percentage"');
  expect(saved).toMatch(/"acceptedSuggestionIds": \[\s*"[a-z-]+:/);
  expect(saved).not.toMatch(/Issue 1|Alex Example|alex@example\.com|bearer|access_token/i);
  expect(saved).not.toContain(FIXTURE_HOST);
});

test('a malicious or oversized schema file is rejected without adding a source', async ({ page }) => {
  const good = JSON.parse(schemaFileBuffer().toString('utf8'));
  good.listTitle = '<script>alert(1)</script>';
  await page.getByTestId('import-schema').setInputFiles({ name: 'bad.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(good)) });
  await expect(page.getByTestId('data-message')).toContainText('rejected');
  await page.getByTestId('import-schema').setInputFiles({ name: 'future.json', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify({ ...JSON.parse(schemaFileBuffer().toString('utf8')), formatVersion: 9 })) });
  await expect(page.getByTestId('data-message')).toContainText('version 9');
  await expect(page.getByText('No data sources yet.')).toBeVisible();
});

test('the data layer works offline and exports are unaffected by data sources', async ({ page, context }) => {
  const before = await exportHtml(page);
  await context.route(/^https?:\/\/(?!localhost)/, (route) => route.abort());
  await context.setOffline(true);
  await importSchema(page);
  await context.setOffline(false);
  const after = await exportHtml(page);
  expect(after).toBe(before); // byte-identical
  for (const leak of ['m365', 'localhost', '127.0.0.1', 'companion', 'pairing', 'sphs-schema', 'sharepoint.com']) expect(after.toLowerCase()).not.toContain(leak);
});

test('CLI companion: connect, masked identity, schema only, then a memory-only 25-row preview', async ({ page }) => {
  await page.getByLabel('Connection method').selectOption('cli');
  const runner = fakeRunner();
  const { server, port, code } = await startCompanion(runner);
  try {
    await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
    await page.getByLabel('Companion port').fill(String(port));
    await page.getByLabel(/Pairing code/).fill(code);
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('identity')).toContainText('a***@example.com');
    await expect(page.getByTestId('identity')).not.toContainText('alice@example.com');
    await expect(page.getByLabel('List', { exact: true })).toHaveValue(FIXTURE_LIST_ID);

    // schema only: no item operation is issued
    await page.getByRole('button', { name: 'Load schema' }).click();
    await expect(page.getByTestId('data-message')).toContainText('no rows were read');
    expect(runner.calls.some((c) => c.type === 'items-preview')).toBe(false);
    await expect(page.getByTestId('sample-grid')).toHaveCount(0);

    // preview 25 rows (memory only)
    await expect(page.getByTestId('preview-fields')).toContainText('Title');
    await expect(page.getByTestId('preview-fields')).not.toContainText('_UIVersionString');
    await page.getByRole('button', { name: 'Read 25 sample rows' }).click();
    await expect(page.getByTestId('preview-confirm')).toContainText('never exported');
    await page.getByRole('button', { name: 'Read preview' }).click();
    await expect(page.getByTestId('sample-grid')).toBeVisible();
    await expect(page.getByTestId('sample-grid').locator('tbody tr')).toHaveCount(25);
    const preview = runner.calls.find((c) => c.type === 'items-preview') as Extract<CliOperation, { type: 'items-preview' }>;
    expect(preview.top).toBe(26);
    expect(preview.fields).not.toContain('_UIVersionString');
    expect(preview.fields).not.toContain('Attachments');
    await expect(page.getByTestId('sample-grid')).toContainText('Alex Example'); // display name only
    await expect(page.getByTestId('sample-grid')).not.toContainText('alex@example.com');

    // saving the project never contains the rows
    const saved = await saveProjectText(page);
    expect(saved).not.toMatch(/Issue 2\b|Alex Example|alex@example/);
    expect(saved).toContain('"connector": "m365-cli"');
    expect(saved).not.toContain('alice@example.com');

    await page.getByRole('button', { name: 'Discard sample rows' }).click();
    await expect(page.getByTestId('sample-grid')).toHaveCount(0);

    // sanitized diagnostics: operations, masked host, counts; no identity, address, list id or values
    const diag = (await page.getByTestId('diagnostics-preview').innerText()).toLowerCase();
    for (const op of ['"connect"', '"list-lists"', '"get-schema"', '"preview"']) expect(diag).toContain(op);
    expect(diag).toContain('con***.sharepoint.com');
    for (const leak of ['alice', 'example.com', 'contoso', FIXTURE_LIST_ID, 'alex', 'issue 1', 'http', 'pairing', 'nonce']) expect(diag, leak).not.toContain(leak.toLowerCase());
  } finally {
    server.close();
  }
});

test('CLI companion: a changed signed-in identity needs an explicit confirmation', async ({ page }) => {
  await page.getByLabel('Connection method').selectOption('cli');
  const first = await startCompanion(fakeRunner());
  const second = await startCompanion({
    execute: (op) => Promise.resolve({ exitCode: 0, stderr: '', stdout: op.type === 'status' ? JSON.stringify({ connectedAs: 'zed@example.com' }) : op.type === 'lists' ? '[]' : '"v12"' }),
  });
  try {
    await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
    await page.getByLabel('Companion port').fill(String(first.port));
    await page.getByLabel(/Pairing code/).fill(first.code);
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('identity')).toContainText('a***@example.com');

    let prompt = '';
    page.once('dialog', (d) => {
      prompt = d.message();
      void d.dismiss();
    });
    await page.getByLabel('Companion port').fill(String(second.port));
    await page.getByLabel(/Pairing code/).fill(second.code);
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('identity changed');
    expect(prompt).toContain('z***@example.com');
    expect(prompt).not.toContain('zed@example.com');
  } finally {
    first.server.close();
    second.server.close();
  }
});

test('CLI companion: access denied and signed-out are explained and add nothing', async ({ page }) => {
  await page.getByLabel('Connection method').selectOption('cli');
  const denied = await startCompanion(fakeRunner('denied'));
  try {
    await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
    await page.getByLabel('Companion port').fill(String(denied.port));
    await page.getByLabel(/Pairing code/).fill(denied.code);
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('Access was denied');
    await expect(page.getByTestId('data-message')).not.toContainText('alice@example.com');
    await expect(page.getByTestId('data-message')).not.toContainText('not found');
  } finally {
    denied.server.close();
  }
  const out = await startCompanion(fakeRunner('signed-out'));
  try {
    await page.getByLabel('Companion port').fill(String(out.port));
    await page.getByLabel(/Pairing code/).fill(out.code);
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('not signed in');
    await expect(page.getByTestId('data-message')).toContainText('Studio never signs in for you');
    await expect(page.getByText('No data sources yet.')).toBeVisible();
  } finally {
    out.server.close();
  }
});

test('CLI companion: a wrong pairing code, a wrong port and a missing URL are refused', async ({ page }) => {
  await page.getByLabel('Connection method').selectOption('cli');
  const { server, port } = await startCompanion(fakeRunner());
  try {
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('Paste a SharePoint site or list URL first');
    await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
    await page.getByLabel('Companion port').fill(String(port));
    await page.getByLabel(/Pairing code/).fill('a'.repeat(16) + '.' + 'b'.repeat(32));
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('refused');
    await page.getByLabel(/Pairing code/).fill('garbage');
    await page.getByRole('button', { name: 'Connect using CLI for Microsoft 365' }).click();
    await expect(page.getByTestId('data-message')).toContainText('Enter the companion port and the pairing code');
  } finally {
    server.close();
  }
});

test('Excel snapshot controls remain next to the data sources', async ({ page }) => {
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeVisible();
  await expect(page.getByTestId('import-workbook')).toHaveCount(1);
});

// ---- v0.8 Phase 3 (D-054 / D-055): Dashboard Generation Wizard (V08-T13) ----
const AXE = readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8');
const AXE_TAGS = ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'];

test('dashboard wizard: keyboard, preview, one-step insert and undo, no axe violations', async ({ page }) => {
  await importSchema(page);
  await page.getByRole('button', { name: 'Create dashboard from data…' }).click();
  const wiz = page.getByTestId('dashboard-wizard');
  await expect(wiz.getByRole('heading', { name: 'Create dashboard from data' })).toBeVisible();
  await expect(page.getByTestId('dw-items')).toContainText('KPI: Rows');
  await expect(page.getByTestId('dw-items')).not.toContainText('Version'); // system fields never planned
  await expect.poll(() => page.getByTestId('dw-preview').getAttribute('srcdoc')).toContain('Issues dashboard');
  // keyboard: switch the layout with the arrow keys, turn an item off with Space
  await wiz.getByRole('radio', { name: /Stacked/ }).focus();
  await page.keyboard.press('ArrowDown');
  await expect(wiz.getByRole('radio', { name: /main and side/ })).toBeChecked();
  const insert = wiz.getByRole('button', { name: /^Insert dashboard \(\d+ items\)$/ });
  const before = Number((await insert.textContent())!.match(/\((\d+)/)![1]);
  await wiz.getByRole('checkbox', { name: /KPI: Rows/ }).focus();
  await page.keyboard.press('Space');
  await expect(insert).toHaveText(`Insert dashboard (${before - 1} items)`);
  await page.addScriptTag({ content: AXE });
  const v = await page.evaluate(async (tags) => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
    return (await w.axe.run(document.querySelector('[data-testid="dashboard-wizard"]') as Element, { runOnly: { type: 'tag', values: tags } })).violations.map((x) => `${x.id}: ${x.nodes[0]?.html.slice(0, 120)}`);
  }, AXE_TAGS);
  expect(v).toEqual([]);
  const canvas = page.locator('iframe[title="Exported page preview"]');
  await insert.click();
  await expect(wiz).toHaveCount(0);
  await expect.poll(() => canvas.getAttribute('srcdoc')).toContain('Issues dashboard');
  await page.getByRole('button', { name: 'Undo', exact: true }).click();
  await expect.poll(() => canvas.getAttribute('srcdoc')).not.toContain('Issues dashboard');
});

test('wizard-built dashboards with KPI extras: snapshot export under every theme has no axe violation and no overflow', async ({ browser }) => {
  test.setTimeout(240_000);
  const schema = normalizeListSchema(fixtureNativeSchema(), { connectionAlias: 'file', now: () => '2026-11-27T00:00:00.000Z' });
  const ds = createDataSource({ id: 'dw', schema, connector: 'schema-import', profileAlias: 'file', siteAlias: 'Projects', listTitle: 'Issues', listId: FIXTURE_LIST_ID });
  const sample = (t: string, i: number): StudioValue => (['number', 'currency'].includes(t) ? (i % 7) * 10 + 5 : t === 'boolean' ? i % 3 === 0 : t === 'choice' ? ['New', 'Active', 'Blocked', 'Done'][i % 4]! : t === 'date' ? `2026-0${(i % 9) + 1}-15` : t === 'datetime' ? `2026-0${(i % 9) + 1}-15T08:00:00Z` : t === 'text' ? `Synthetic item ${i} with a longer title to test wrapping` : null);
  const records: StudioRecord[] = Array.from({ length: 20 }, (_, i) => ({ id: String(i + 1), values: Object.fromEntries(schema.fields.map((f) => [f.internalName, sample(f.type, i)])) }));
  const preview: PreviewSample = { rows: records, partial: false, at: '2026-12-01T06:00:00.000Z' };
  let n = 0;
  const built = buildDashboard(planDashboard(ds), 'kpi-row-2-1', { hasH1: true, idGen: () => `e${++n}` });
  const confirm = (c: Component): Component => {
    if (c.type === 'section') return { ...c, children: c.children.map((x) => confirm(x) as typeof x) };
    if (!('binding' in c)) return c;
    const d = c.type === 'dataKpi' && c.calc.fn === 'count' && c.binding.filters.length === 0 ? { ...c, icon: 'list-checks', badge: 'Q4', target: { value: 25, label: 'plan' } } : c;
    return { ...d, binding: { ...d.binding, mode: 'snapshot', snapshot: buildSnapshot(d as DataComponent, ds, preview) } } as Component;
  };
  const base = emptyProject();
  for (const preset of THEME_PRESETS) {
    const p: Project = { ...base, page: { ...base.page, theme: { preset }, dataSources: [ds], components: [...base.page.components, ...built.map(confirm)] } };
    const html = renderPage(p, { exportedAt: '2026-12-07T09:00:00.000Z', studioBuild: '0.8.0+e2e' });
    expect(html).toContain('sphs-kpi__progress-text');
    for (const width of [320, 768, 1024, 1440]) {
      const ctx = await browser.newContext({ bypassCSP: true });
      const pg = await ctx.newPage();
      await pg.setViewportSize({ width, height: 900 });
      await pg.setContent(html);
      expect(await pg.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth), `overflow ${preset} @${width}`).toBe(false);
      await pg.addScriptTag({ content: AXE });
      const v = await pg.evaluate(async (tags) => {
        const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; nodes: { html: string }[] }[] }> } };
        return (await w.axe.run(document, { runOnly: { type: 'tag', values: tags } })).violations.map((x) => `${x.id}: ${x.nodes[0]?.html.slice(0, 120)}`);
      }, AXE_TAGS);
      expect(v, `axe ${preset} @${width}`).toEqual([]);
      await ctx.close();
    }
  }
});
