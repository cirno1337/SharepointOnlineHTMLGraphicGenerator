import { expect, test } from '@playwright/test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';

const FIXTURE = 'fixtures/project-status.xlsx';

test('import workbook, bind Summary!B7 to KPI, preview and export', async ({ page }) => {
  await page.goto('/?panel=all');
  await expect(page.getByRole('heading', { name: 'SharePoint HTML Studio' })).toBeVisible();
  await expect(page.getByText('No workbook loaded.')).toBeVisible();

  await page.getByRole('button', { name: 'Add KPI' }).click();
  await page.getByTestId('import-workbook').setInputFiles(FIXTURE);
  await expect(page.getByText('project-status.xlsx', { exact: false }).first()).toBeVisible();

  await page.getByRole('button', { name: /^KPI: Metric/ }).click();
  await page.getByRole('button', { name: 'B7: 17' }).click();
  await page.getByLabel('Label', { exact: true }).fill('Open issues');
  await page.getByRole('button', { name: 'Bind to cell' }).click();
  await expect(page.getByTestId('binding-info')).toContainText('Summary!B7');

  const frame = page.frameLocator('iframe[title="Exported page preview"]');
  await expect(frame.locator('.sphs-kpi__value')).toHaveText('17');

  const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
  const path = await download.path();
  const html = readFileSync(path, 'utf8');
  expect(html).toContain('<strong class="sphs-kpi__value">17</strong>');
  expect(html).not.toMatch(/<script|fetch\(|localStorage|grapes|vite/i);
});

test('refresh preview shows before/after and can be cancelled', async ({ page }) => {
  await page.goto('/?panel=all');
  await page.getByRole('button', { name: 'Add KPI' }).click();
  await page.getByTestId('import-workbook').setInputFiles(FIXTURE);
  await page.getByRole('button', { name: /^KPI: Metric/ }).click();
  await page.getByRole('button', { name: 'B7: 17' }).click();
  await page.getByRole('button', { name: 'Bind to cell' }).click();
  await page.getByTestId('refresh-workbook').setInputFiles(FIXTURE);
  await expect(page.getByTestId('refresh-preview')).toContainText('(unchanged)');
  await page.getByRole('button', { name: 'Cancel' }).click();
  await expect(page.getByTestId('refresh-preview')).toHaveCount(0);
});

test('invalid workbook shows an error', async ({ page }) => {
  await page.goto('/?panel=all');
  await page.getByTestId('import-workbook').setInputFiles({ name: 'bad.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('nope') });
  await expect(page.getByRole('alert')).toContainText('could not be read');
});

test('validation blocks export of an empty page', async ({ page }) => {
  await page.goto('/?panel=all');
  await page.getByRole('button', { name: /^Delete:/ }).click();
  await expect(page.getByRole('button', { name: 'Export HTML' })).toBeDisabled();
  await expect(page.getByText('The page has no components.')).toBeVisible();
});

test.describe('tenant test export', () => {
  test('baseline template -> export -> hash matches the downloaded bytes; file is self-contained in a real browser', async ({ page, context }) => {
    page.once('dialog', (d) => void d.accept());
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: /Load .SharePoint Compatibility Baseline. template/ }).click();
    await expect(page.getByRole('heading', { level: 1, name: 'SharePoint HTML Studio' })).toBeVisible();
    await expect(page.locator('.banner.ok')).toContainText('Loaded template');

    // The preview shows the placeholder, never a fake timestamp.
    const frame = page.frameLocator('iframe[title="Exported page preview"]');
    await expect(frame.locator('h1')).toHaveText('SharePoint Compatibility Baseline');
    await expect(frame.getByText('(set at export time)').first()).toBeVisible();
    await expect(frame.locator('.sphs-kpi__value').nth(1)).toHaveText('17');

    await page.getByRole('button', { name: 'Tenant Test Export' }).click();
    const sha = (await page.getByTestId('tenant-sha').innerText()).trim();
    expect(sha).toMatch(/^[0-9a-f]{64}$/);
    const shownBytes = Number((await page.getByTestId('tenant-bytes').innerText()).replace(/[^\d]/g, ''));
    await expect(page.getByTestId('tenant-percent')).toContainText('%');
    await expect(page.getByTestId('tenant-facts')).toContainText('0 / 0'); // scripts / resource references

    const [htmlDl] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Download HTML' }).click()]);
    const [reportDl] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: /Download validation report/ }).click()]);
    const htmlBuf = readFileSync((await htmlDl.path()) as string);
    const report = JSON.parse(readFileSync((await reportDl.path()) as string, 'utf8'));

    expect(createHash('sha256').update(htmlBuf).digest('hex')).toBe(sha);
    expect(htmlBuf.length).toBe(shownBytes);
    expect(report.html.sha256).toBe(sha);
    expect(report.html.utf8Bytes).toBe(htmlBuf.length);
    expect(report.validation.errorCount).toBe(0);
    expect(report.checks).toMatchObject({ scriptCount: 0, resourceReferenceCount: 0 });
    expect(htmlBuf.subarray(0, 3).toString('hex')).not.toBe('efbbbf'); // no BOM

    // Open the downloaded file in a fresh page: zero requests, zero CSP violations, styles still applied under the CSP.
    const p2 = await context.newPage();
    const requests: string[] = [];
    const consoleMessages: string[] = [];
    p2.on('request', (r) => requests.push(r.url()));
    p2.on('console', (m) => consoleMessages.push(m.text()));
    await p2.setContent(htmlBuf.toString('utf8'));
    await expect(p2.locator('h1')).toHaveText('SharePoint Compatibility Baseline');
    expect(await p2.locator('h1').evaluate((e) => getComputedStyle(e).borderBottomWidth)).toBe('4px');
    expect(await p2.locator('time').getAttribute('datetime')).toMatch(/^\d{4}-\d{2}-\d{2}T/);
    expect(await p2.locator('script').count()).toBe(0);
    expect(await p2.locator('td', { hasText: '<img src=x onerror=alert(1)>' }).count()).toBe(1);
    expect(await p2.locator('img').count()).toBe(0);
    expect(requests.filter((u) => !u.startsWith('about:') && !u.startsWith('data:'))).toEqual([]);
    expect(consoleMessages.filter((t) => /Content Security Policy|Refused/i.test(t))).toEqual([]);
  });

  test('is disabled with validation errors and flags stale results after an edit', async ({ page }) => {
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Tenant Test Export' }).click();
    await expect(page.getByTestId('tenant-sha')).toBeVisible();
    await page.getByRole('button', { name: 'Add Text' }).click();
    await expect(page.getByText('The project changed after this export')).toBeVisible();
    await expect(page.getByRole('button', { name: 'Download HTML' })).toBeDisabled();
    await page.getByRole('button', { name: /^Delete:/ }).first().click();
    await page.getByRole('button', { name: /^Delete:/ }).first().click();
    await expect(page.getByRole('button', { name: 'Tenant Test Export' })).toBeDisabled();
  });

  test('link inspector rejects unsafe targets', async ({ page }) => {
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Add Link', exact: true }).click();
    await page.getByRole('button', { name: /^Link:/ }).click();
    await page.getByLabel(/^Target/).fill('javascript:alert(1)');
    await expect(page.getByRole('alert').filter({ hasText: 'Not a valid target' })).toBeVisible();
    const frame = page.frameLocator('iframe[title="Exported page preview"]');
    await expect(frame.locator('a')).toHaveCount(0);
    await page.getByLabel(/^Target/).fill('https://example.com/x');
    await expect(frame.locator('a')).toHaveAttribute('href', 'https://example.com/x');
  });

  test('Export Readiness panel shows data-at-rest summary, size, links, and is axe-clean', async ({ page }) => {
    await page.goto('/?panel=all');
    const panel = page.getByTestId('export-readiness-panel');
    await expect(panel).toBeVisible();
    await expect(panel).toContainText('Static Safe');
    await expect(panel).toContainText('Rows embedded in HTML: 0');
    await expect(panel).toContainText('SharePoint LiveData and Browser Bridge preview rows are not embedded');
    await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
    const v = await page.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string }[] }> } };
      return (await w.axe.run(document.querySelector('[data-testid="export-readiness-panel"]') as Element, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
    });
    expect(v).toEqual([]);
  });

  test('responsive layout section & timeline: usable at 320px with no page-level horizontal overflow and axe clean', async ({ page, browser }) => {
    await page.setViewportSize({ width: 320, height: 700 });
    await page.goto('/?panel=all');
    // Editor itself has no horizontal overflow at 320px
    const editorOverflow = await page.evaluate(() => {
      const sw = document.documentElement.scrollWidth;
      const cw = document.documentElement.clientWidth;
      if (sw <= cw) return null;
      const wide = [...document.querySelectorAll('*')]
        .filter((e) => e.getBoundingClientRect().right > cw)
        .slice(0, 5)
        .map((e) => `${e.tagName}.${e.className}:${Math.round(e.getBoundingClientRect().right)}`);
      return { sw, cw, wide };
    });
    expect(editorOverflow).toBeNull();

    await page.getByRole('button', { name: 'Add Section' }).click();
    await page.getByRole('button', { name: /^Section \(/ }).click();
    await page.getByLabel('Layout').selectOption('columns-3');
    await page.getByRole('button', { name: 'Add KPI' }).click();
    await page.getByRole('button', { name: 'Add Timeline' }).click();
    await page.getByRole('button', { name: '320 px' }).click();

    const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
    const html = readFileSync((await download.path()) as string, 'utf8');
    expect(html).toContain('sphs-section--columns-3');
    expect(html).toContain('sphs-timeline__list');

    const axeCtx = await browser.newContext({ bypassCSP: true });
    const p2 = await axeCtx.newPage();
    await p2.setViewportSize({ width: 320, height: 700 });
    await p2.setContent(html);
    const pageOverflow = await p2.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth);
    expect(pageOverflow).toBe(false);
    await p2.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
    const v = await p2.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string }[] }> } };
      return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'best-practice'] } })).violations.map((x) => x.id);
    });
    expect(v).toEqual([]);
    await axeCtx.close();
  });

  test('Start Experience & Technical Preview Demo: loads template, exports valid HTML, is axe-clean and responsive at 320px', async ({ page, browser }) => {
    await page.setViewportSize({ width: 320, height: 700 });
    await page.goto('/?panel=all');
    const start = page.getByTestId('start-experience');
    await expect(start).toBeVisible();
    await expect(start).toContainText('v0.6 Visual Studio preview');
    await expect(start).toContainText('Experimental');

    // Editor with Start Experience visible has zero horizontal overflow at 320px
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth);
    expect(overflow).toBe(false);

    // Load Technical Preview Demo template
    await page.getByRole('button', { name: 'Use “Technical Preview Demo”' }).click();
    const frame = page.frameLocator('iframe[title="Exported page preview"]');
    await expect(frame.locator('h1')).toHaveText('Contoso Digital Workplace — Q4 Delivery Hub');
    await expect(frame.locator('figure.sphs-chart')).toHaveCount(2);
    await expect(frame.locator('ol.sphs-timeline__list')).toHaveCount(1);

    // Export HTML from demo and verify axe + 320px
    const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Export HTML' }).click()]);
    const html = readFileSync((await download.path()) as string, 'utf8');
    const axeCtx = await browser.newContext({ bypassCSP: true });
    const p2 = await axeCtx.newPage();
    await p2.setViewportSize({ width: 320, height: 700 });
    await p2.setContent(html);
    expect(await p2.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth)).toBe(false);
    await p2.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
    const v = await p2.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string }[] }> } };
      return (await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'best-practice'] } })).violations.map((x) => x.id);
    });
    expect(v).toEqual([]);
    await axeCtx.close();

    // Start Experience panel itself is axe-clean
    await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
    const startV = await page.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Element, o: object) => Promise<{ violations: { id: string }[] }> } };
      return (await w.axe.run(document.querySelector('[data-testid="start-experience"]') as Element, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } })).violations.map((x) => x.id);
    });
    expect(startV).toEqual([]);
  });

  test('Project lifecycle: duplicate, undo/redo, save, reopen, and export', async ({ page }) => {
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Add Callout' }).click();
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(1);
    await page.getByRole('button', { name: /^Duplicate: info:/ }).click();
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(2);

    await page.getByRole('button', { name: 'Undo' }).click();
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(1);
    await page.getByRole('button', { name: 'Redo' }).click();
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(2);

    const [saveDl] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Save project' }).click()]);
    const saved = readFileSync((await saveDl.path()) as string, 'utf8');
    await page.getByRole('button', { name: 'New blank project' }).click();
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(0);

    await page.getByTestId('open-project').setInputFiles({ name: 'saved.studio.json', mimeType: 'application/json', buffer: Buffer.from(saved) });
    await expect(page.getByRole('button', { name: /^info: Important note/ })).toHaveCount(2);
    await expect(page.getByRole('button', { name: 'Undo' })).toBeDisabled();
    await expect(page.getByRole('button', { name: 'Export HTML' })).toBeEnabled();
  });

  test('Full-Studio accessibility audit (axe WCAG 2.1 AA + keyboard navigation)', async ({ page }) => {
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Use “Technical Preview Demo”' }).click();
    await page.getByRole('button', { name: /^Hero: Contoso Digital Workplace/ }).click();

    await page.addScriptTag({ content: readFileSync(createRequire(import.meta.url).resolve('axe-core/axe.min.js'), 'utf8') });
    const violations = await page.evaluate(async () => {
      const w = window as unknown as { axe: { run: (c: Document, o: object) => Promise<{ violations: { id: string; impact: string; nodes: { html: string }[] }[] }> } };
      const r = await w.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } });
      return r.violations.map((v) => ({ id: v.id, impact: v.impact, nodes: v.nodes.slice(0, 2).map((n) => n.html.slice(0, 120)) }));
    });
    expect(violations).toEqual([]);

    // Keyboard Tab reaches topbar inputs/buttons cleanly
    await page.locator('h1').focus().catch(() => undefined);
    await page.keyboard.press('Tab');
    await expect(page.locator(':focus')).toBeVisible();
  });

  test('UX-P0-01: Inspector sits immediately below Outline in left column, opens on selection/creation, and updates canvas', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 });
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Hide start guide' }).click();

    const outlineBox = await page.getByTestId('outline-panel').boundingBox();
    const inspectorBox = await page.getByTestId('inspector-panel').boundingBox();
    const dataBox = await page.getByTestId('data-panel').boundingBox();
    expect(outlineBox).not.toBeNull();
    expect(inspectorBox).not.toBeNull();
    expect(dataBox).not.toBeNull();
    if (!outlineBox || !inspectorBox || !dataBox) return;
    // Left column order: Outline -> Inspector -> Data Sources
    expect(Math.abs(inspectorBox.x - outlineBox.x)).toBeLessThan(10);
    expect(inspectorBox.y).toBeGreaterThan(outlineBox.y);
    expect(dataBox.y).toBeGreaterThan(inspectorBox.y);

    // Newly created component updates Inspector automatically
    await page.getByRole('button', { name: 'Add Callout' }).click();
    await expect(page.getByRole('heading', { name: /Inspector: callout/ })).toBeVisible();
    await page.getByTestId('inspector-panel').getByRole('textbox', { name: 'Text', exact: true }).fill('Updated callout body');
    const frame = page.frameLocator('iframe[title="Exported page preview"]');
    await expect(frame.locator('.sphs-callout')).toContainText('Updated callout body');

    // Selecting another item in Outline updates the same Inspector
    await page.getByRole('button', { name: /^H1: Project status/ }).click();
    await expect(page.getByRole('heading', { name: /Inspector: heading/ })).toBeVisible();
    await page.getByTestId('inspector-panel').getByRole('textbox', { name: 'Text', exact: true }).fill('New Page Heading');
    await expect(frame.locator('h1')).toHaveText('New Page Heading');

    // 320px responsive check with Inspector open in left column
    await page.setViewportSize({ width: 320, height: 640 });
    await expect(page.getByTestId('inspector-panel')).toBeVisible();
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
    expect(overflow).toBeLessThanOrEqual(0);
  });

  test('UX-P0-02: Section container authoring lifecycle, canvas empty cue excluded from export, save/reopen, and 320px stacking', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 });
    await page.goto('/?panel=all');
    await page.getByRole('button', { name: 'Hide start guide' }).click();

    // Create a Section -> editor preview shows Empty section affordance
    await page.getByRole('button', { name: 'Add Section' }).click();
    await expect(page.getByRole('heading', { name: /Inspector: section/ })).toBeVisible();
    const frame = page.frameLocator('iframe[title="Exported page preview"]');
    await expect(frame.locator('.sphs-section-empty')).toContainText('Empty section');
    await expect(frame.locator('.sphs-section-empty')).toContainText('Add component');

    // Configure 2 columns and verify export omits the editor-only Empty section affordance
    await page.getByTestId('inspector-panel').getByLabel('Layout').selectOption('columns-2');
    const [emptySecDownload] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('button', { name: 'Export HTML' }).click(),
    ]);
    const emptySecPath = await emptySecDownload.path();
    expect(emptySecPath).toBeTruthy();
    if (emptySecPath) {
      const html = readFileSync(emptySecPath, 'utf8');
      expect(html).not.toContain('Empty section');
      expect(html).not.toContain('sphs-section-empty');
    }

    // Add child KPI via Section Inspector "Add component to section"
    await page.getByTestId('inspector-panel').getByLabel('Component type to add').selectOption('kpi');
    await page.getByRole('button', { name: 'Add component to section' }).click();
    await expect(page.getByRole('heading', { name: /Inspector: kpi/ })).toBeVisible();
    await expect(page.getByTestId('section-container-bar')).toContainText('Inside section');
    await expect(frame.locator('.sphs-section-empty')).toHaveCount(0);

    // Add second child (Callout) inside section via Outline and verify child hierarchy
    await page.getByRole('button', { name: 'Add Callout' }).click();
    const nestedList = page.getByRole('list', { name: /Children of Section/ });
    await expect(nestedList.getByRole('button', { name: /^KPI:/ })).toBeVisible();
    await expect(nestedList.getByRole('button', { name: /^info:/ })).toBeVisible();

    // Move Callout up inside section, move out to page root, then move back into section
    await page.getByRole('button', { name: /^Move up: info:/ }).click();
    await page.getByRole('button', { name: /^Move out of section: info:/ }).click();
    await expect(nestedList.getByRole('button', { name: /^info:/ })).toHaveCount(0);
    await page.getByRole('button', { name: /^Move into section: info:/ }).click();
    await expect(nestedList.getByRole('button', { name: /^info:/ })).toBeVisible();

    // Duplicate section deep-copies children
    await page.getByRole('button', { name: /^Duplicate: Section \(columns-2\)/ }).click();
    await expect(page.getByRole('button', { name: /^Section \(columns-2\)/ })).toHaveCount(2);

    // Save project -> reload -> reopen preserves section hierarchy
    const [saveDl] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('button', { name: 'Save project' }).click(),
    ]);
    const savedPath = await saveDl.path();
    expect(savedPath).toBeTruthy();
    await page.reload();
    await page.getByRole('button', { name: 'Hide start guide' }).click();
    await page.locator('input[type="file"]').first().setInputFiles(savedPath!);
    await expect(page.getByRole('button', { name: /^Section \(columns-2\)/ })).toHaveCount(2);

    // Delete populated section via deliberate confirmation dialog, then undo/redo
    await page.getByRole('button', { name: /^Delete: Section \(columns-2\)/ }).first().click();
    await expect(page.getByRole('alertdialog')).toBeVisible();
    await page.getByRole('button', { name: 'Delete section and children' }).click();
    await expect(page.getByRole('button', { name: /^Section \(columns-2\)/ })).toHaveCount(1);
    await page.getByRole('button', { name: 'Undo' }).click();
    await expect(page.getByRole('button', { name: /^Section \(columns-2\)/ })).toHaveCount(2);
    await page.getByRole('button', { name: 'Redo' }).click();
    await expect(page.getByRole('button', { name: /^Section \(columns-2\)/ })).toHaveCount(1);

    // 320px responsive check with multi-column populated Section
    await page.setViewportSize({ width: 320, height: 640 });
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
    expect(overflow).toBeLessThanOrEqual(0);
  });
});
