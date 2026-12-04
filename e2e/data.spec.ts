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
