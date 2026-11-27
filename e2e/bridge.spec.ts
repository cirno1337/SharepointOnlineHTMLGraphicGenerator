import { expect, test, type Page } from '@playwright/test';
import { mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { FIXTURE_LIST_ID, FIXTURE_LIST_URL } from '../tests/dataFixtures';
import { closeAll, makeExtension, startCompanion } from '../tests/bridgeHarness';

/**
 * Browser Bridge in a real browser: Studio talks to a REAL companion over HTTP; the extension is played by Node-side code
 * that runs the REAL injected reader in an isolated sandbox against a fake SharePoint. No tenant, no installed extension.
 */
const STUDIO = 'http://localhost:4173';

test.afterEach(closeAll);
test.beforeEach(async ({ page }) => {
  await page.goto(STUDIO);
});

async function exportHtml(page: Page): Promise<string> {
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'e.html');
  await download.saveAs(path);
  return readFileSync(path, 'utf8');
}
async function saveProjectText(page: Page): Promise<string> {
  page.once('dialog', (d) => void d.accept());
  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Save project' }).click()]);
  const path = join(mkdtempSync(join(tmpdir(), 'sphs-')), 'p.json');
  await download.saveAs(path);
  return readFileSync(path, 'utf8');
}

test('Edge session: pair, connect the extension, load lists and schema, confirm and read a 25 row preview, disconnect', async ({ page }) => {
  const before = await exportHtml(page);
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 500, jobTimeoutMs: 8000 });
  const ext = makeExtension(comp);
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('edge-status')).toContainText('Waiting for the extension');
  await expect(page.getByLabel('Edge pairing code')).toHaveValue(''); // the code is not kept on screen
  await expect(page.getByRole('button', { name: 'Load lists' })).toBeDisabled();

  // the user clicks the extension on the SharePoint tab and enters the code
  expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
  await expect(page.getByTestId('edge-status')).toContainText('Connected through Edge', { timeout: 10_000 });
  await expect(page.getByTestId('edge-status')).toContainText('con***.sharepoint.com');
  await expect(page.getByTestId('edge-status')).not.toContainText('contoso');
  expect(ext.page.calls).toHaveLength(0); // nothing was read from SharePoint yet

  await page.getByRole('button', { name: 'Load lists' }).click();
  await expect(page.getByLabel('List', { exact: true })).toHaveValue(FIXTURE_LIST_ID);
  await page.getByRole('button', { name: 'Load schema' }).click();
  await expect(page.getByTestId('data-message')).toContainText(/\d+ fields discovered, \d+ visible, \d+ hidden\/system/);
  expect(ext.page.calls.some((c) => c.path.includes('/items'))).toBe(false); // schema only

  // preview needs an explicit confirmation; Cancel reads nothing
  await page.getByRole('button', { name: 'Read 25 sample rows' }).click();
  await expect(page.getByTestId('preview-confirm')).toContainText('up to 25 records');
  await expect(page.getByTestId('preview-confirm')).toContainText('memory only');
  await page.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.getByTestId('preview-confirm')).toHaveCount(0);
  expect(ext.page.calls.some((c) => c.path.includes('/items'))).toBe(false);

  await page.getByRole('button', { name: 'Read 25 sample rows' }).click();
  await page.getByRole('button', { name: 'Read preview' }).click();
  await expect(page.getByTestId('sample-grid').locator('tbody tr')).toHaveCount(25);
  await expect(page.getByTestId('sample-grid')).toContainText('Alex Example');
  const itemCalls = ext.page.calls.filter((c) => c.path.includes('/items'));
  expect(itemCalls).toHaveLength(1);
  expect(itemCalls[0]!.path).toContain('$top=26');
  expect(itemCalls[0]!.path).not.toContain('Attachments');
  for (const c of ext.page.calls) expect(c.init).toMatchObject({ method: 'GET', credentials: 'same-origin' });

  const saved = await saveProjectText(page);
  expect(saved).toContain('"connector": "browser-bridge"');
  expect(saved).not.toMatch(/Alex Example|Issue 2\b|pat@example|127\.0\.0\.1|pairing|nonce|chrome-extension/i);
  const after = await exportHtml(page);
  expect(after).toBe(before); // data sources never change the export
  for (const bad of ['127.0.0.1', 'chrome-extension', 'bridge', 'companion', 'pairing', '/_api/']) expect(after.toLowerCase()).not.toContain(bad);

  const diag = (await page.getByTestId('diagnostics-preview').innerText()).toLowerCase();
  for (const leak of ['nonce', 'pairing', 'alex', 'issue 1', 'contoso', FIXTURE_LIST_ID, 'chrome-extension']) expect(diag, leak).not.toContain(leak);

  await page.getByRole('button', { name: 'Disconnect' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Disconnected');
  await expect.poll(() => comp.broker.endedReason).toBe('disconnected');
});

test('Edge session failure states are explained and nothing retries on its own', async ({ page }) => {
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 300, jobTimeoutMs: 3000 });
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Paste a SharePoint site or list URL first');

  await page.getByLabel('Site or list URL').fill('https://fabrikam.sharepoint.com/sites/Other/Lists/Issues');
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('data-message')).toContainText('different SharePoint site');

  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill('garbage');
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Enter the pairing code');

  // companion not reachable
  const dead = await startCompanion({ studioOrigin: STUDIO });
  const deadCode = dead.code;
  closeAll();
  await page.getByLabel('Edge pairing code').fill(deadCode);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('data-message')).toContainText('not reachable');

  // paired, but the extension never connects: Load lists stays disabled, no SharePoint request exists to make
  const ok = await startCompanion({ studioOrigin: STUDIO });
  await page.getByLabel('Edge pairing code').fill(ok.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  await expect(page.getByTestId('edge-status')).toContainText('Waiting for the extension');
  await expect(page.getByRole('button', { name: 'Load lists' })).toBeDisabled();

  // the session ends on the companion side: Studio shows it and stops polling
  ok.broker.disconnect();
  await expect(page.getByTestId('data-message')).toContainText('session ended', { timeout: 10_000 });
  await expect(page.getByTestId('edge-status')).toHaveCount(0);
});

test('Edge session: the extension refuses a tab on another site and Studio reports the sample being denied after the schema', async ({ page }) => {
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 300, jobTimeoutMs: 5000 });
  const wrong = makeExtension(comp, { tabUrl: 'https://fabrikam.sharepoint.com/sites/Other/SitePages/Home.aspx' });
  expect(await wrong.session.connect(comp.code, 1)).toEqual({ ok: false, message: 'This tab does not match the SharePoint site requested by Studio.' });
  expect(wrong.executed).toHaveLength(0);

  const ext = makeExtension(comp, { page: { calls: [], respond: (p) => (p.includes('/items') ? { status: 403 } : undefined) } });
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
  await expect(page.getByTestId('edge-status')).toContainText('Connected through Edge', { timeout: 10_000 });
  await page.getByRole('button', { name: 'Load lists' }).click();
  await page.getByRole('button', { name: 'Load schema' }).click();
  await expect(page.getByTestId('data-message')).toContainText('fields discovered');
  await page.getByRole('button', { name: 'Read 25 sample rows' }).click();
  await page.getByRole('button', { name: 'Read preview' }).click();
  await expect(page.getByTestId('data-message')).toContainText('sample rows were denied');
  await expect(page.getByTestId('schema-grid')).toBeVisible(); // the schema is kept
  await expect(page.getByTestId('sample-grid')).toHaveCount(0);
});
