import { expect, test, type Page } from '@playwright/test';
import { mkdtempSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { FIXTURE_LIST_ID, FIXTURE_LIST_URL } from '../tests/dataFixtures';
import { closeAll, EXT_ORIGIN, killableFetch, makeExtension, startCompanion } from '../tests/bridgeHarness';

/**
 * Browser Bridge in a real browser: Studio talks to a REAL companion over HTTP; the extension is played by Node-side code
 * that runs the REAL injected reader in an isolated sandbox against a fake SharePoint. No tenant, no installed extension.
 */
const STUDIO = 'http://localhost:4173';

test.afterEach(closeAll);
test.beforeEach(async ({ page }) => {
  await page.goto(`${STUDIO}/?panel=all`);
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

test('M4.1: a terminated extension worker shows PAUSED, a read fails fast, and a reconnect code resumes the same session', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: STUDIO });
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 5000, jobTimeoutMs: 30_000 });
  const k1 = killableFetch(EXT_ORIGIN);
  const w1 = makeExtension(comp, { fetchImpl: k1.fetchImpl });
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  expect((await w1.session.connect(comp.code, 1)).ok).toBe(true);
  const status = page.getByTestId('edge-status');
  await expect(status).toHaveAttribute('data-state', 'CONNECTED', { timeout: 10_000 });
  await expect(status).toContainText('idle timeout 30 minutes, 2 hours maximum'); // B2: negotiated values
  await page.getByRole('button', { name: 'Load lists' }).click();
  await expect(page.getByTestId('data-message')).toContainText('lists found');

  // Edge terminates the suspended worker: Studio stops saying Connected within one status poll
  await page.waitForTimeout(300);
  k1.kill();
  // v0.8 (D-052): the reconnect code is created by itself as soon as the pause is seen (PAUSED -> RECONNECTING)
  await expect(status).toHaveAttribute('data-state', 'RECONNECTING', { timeout: 5_000 });
  await expect(status).toContainText('Edge paused the SharePoint connection');
  const t0 = Date.now();
  await page.getByRole('button', { name: 'Load schema' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Edge paused the SharePoint connection. Click the extension on the SharePoint tab to reconnect.');
  await expect(page.getByTestId('data-message')).toContainText('"Load schema" runs again by itself after the reconnect.');
  expect(Date.now() - t0).toBeLessThan(3_000); // never a 30 s "request timed out"
  await expect(page.getByTestId('data-message')).not.toContainText('timed out');
  await expect(status).toContainText('"Load schema" runs again by itself after the reconnect.');
  const rc = await page.getByLabel('Reconnect code').inputValue();
  expect(rc.startsWith('r.')).toBe(true);
  expect(rc).not.toContain(comp.challenge.nonce);
  // the PAUSED/RECONNECTING controls are accessible (axe on the data sources panel)
  await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
  const violations = await page.evaluate(async () => {
    const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string }[] }> } };
    const el = document.querySelector('[data-testid=edge-reconnect]')?.closest('section') ?? document.body;
    return (await w.axe.run(el, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((v) => v.id);
  });
  expect(violations).toEqual([]);
  await page.getByRole('button', { name: 'Copy reconnect code' }).click();
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe(rc);

  const w2 = makeExtension(comp); // a fresh worker: empty memory
  expect(await w2.session.connect(rc, 1)).toEqual({ ok: true });
  await expect(status).toHaveAttribute('data-state', 'CONNECTED', { timeout: 10_000 });
  await expect(page.getByTestId('edge-reconnect')).toHaveCount(0);
  // V08-T03: the interrupted "Load schema" resumes by itself, exactly once (no second click, no duplicate source)
  await expect(page.getByTestId('data-message')).toContainText('fields discovered', { timeout: 10_000 });
  await page.waitForTimeout(3_500); // one more status poll: nothing runs a second time
  await expect(page.getByTestId('source-status').locator('li.source-status__item')).toHaveCount(1);
  expect(w1.page.calls).toHaveLength(1);
  expect(w2.page.calls.length).toBeGreaterThan(0);
  await page.getByRole('button', { name: 'Disconnect' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Disconnected');
});

test('M4.1 B2: Studio shows the companion session length (8 hours when chosen)', async ({ page }) => {
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 300, broker: { maxMs: 8 * 3_600_000 } });
  const ext = makeExtension(comp);
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
  await expect(page.getByTestId('edge-status')).toContainText('idle timeout 30 minutes, 8 hours maximum', { timeout: 10_000 });
  await ext.session.disconnect();
});

test('v0.7 SITE_PAGES: link fields suggest same-site pages and libraries; nothing is saved or exported', async ({ page }) => {
  const PAGES_ID = '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0';
  const comp = await startCompanion({ studioOrigin: STUDIO, pollHoldMs: 500, jobTimeoutMs: 8000 });
  const ext = makeExtension(comp, {
    page: {
      calls: [],
      respond: (p: string) => {
        if (/\/_api\/web\/lists\?/.test(p))
          return {
            status: 200,
            body: {
              value: [
                { Id: FIXTURE_LIST_ID, Title: 'Issues', ItemCount: 128, BaseTemplate: 100, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Lists/Issues' } },
                { Id: PAGES_ID, Title: 'Site Pages', ItemCount: 3, BaseTemplate: 119, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/SitePages' } },
                { Id: '11111111-2222-4333-8444-555555555555', Title: 'Documents', ItemCount: 9, BaseTemplate: 101, Hidden: false, RootFolder: { ServerRelativeUrl: '/sites/Projects/Shared Documents' } },
              ],
            },
          };
        if (p.includes('FSObjType'))
          return { status: 200, body: { value: [{ Title: 'Team news', FileRef: '/sites/Projects/SitePages/Team News.aspx', FSObjType: 0, Author: { EMail: 'pat@example.com' } }, { Title: 'Templates', FileRef: '/sites/Projects/SitePages/Templates', FSObjType: 1 }, { Title: 'Board report', FileRef: '/sites/Projects/SitePages/board-report.html', FSObjType: 0 }] } };
        return undefined;
      },
    },
  });
  await page.getByLabel('Site or list URL').fill(FIXTURE_LIST_URL);
  await page.getByLabel('Edge pairing code').fill(comp.code);
  await page.getByRole('button', { name: 'Pair with companion' }).click();
  expect((await ext.session.connect(comp.code, 1)).ok).toBe(true);
  await expect(page.getByTestId('edge-status')).toContainText('Connected through Edge', { timeout: 10_000 });
  await expect(page.getByRole('button', { name: 'Find page links on this site' })).toBeDisabled();
  await page.getByRole('button', { name: 'Load lists' }).click();
  await page.getByRole('button', { name: 'Find page links on this site' }).click();
  await expect(page.getByTestId('data-message')).toContainText('Found 2 pages and 1 libraries');
  expect(ext.page.calls.filter((c) => c.path.includes('FSObjType')).map((c) => c.path)).toEqual([`/sites/Projects/_api/web/lists(guid'${PAGES_ID}')/items?$select=Title,FileRef,FSObjType&$top=200`]);
  const options = page.getByTestId('site-links').locator('option');
  await expect(options).toHaveCount(3); // the Site Pages library root is never suggested
  expect(await options.evaluateAll((os) => os.map((o) => (o as HTMLOptionElement).value))).toEqual(['/sites/Projects/SitePages/board-report.html', '/sites/Projects/SitePages/Team%20News.aspx', '/sites/Projects/Shared%20Documents/Forms/AllItems.aspx']);
  expect(await page.getByTestId('site-links').innerHTML()).not.toContain('pat@example.com');

  // a link field offers them (native datalist) and accepts the chosen path like a typed one
  await page.getByRole('button', { name: 'Add Link', exact: true }).first().click();
  const href = page.locator('input[list="sphs-site-links"]').first();
  await expect(href).toBeVisible();
  await href.fill('/sites/Projects/SitePages/Team%20News.aspx');
  await expect.poll(() => page.locator('iframe[title="Exported page preview"]').getAttribute('srcdoc')).toContain('href="/sites/Projects/SitePages/Team%20News.aspx"');
  const saved = await saveProjectText(page);
  expect(saved).not.toContain('Shared%20Documents'); // suggestions are memory only
  expect(saved).not.toContain('Site Pages');
  await page.getByRole('button', { name: 'Disconnect' }).click();
  await expect(options).toHaveCount(0);
});
