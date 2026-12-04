import { expect, test } from '@playwright/test';

/**
 * Build with ONLY VITE_EXPERIMENTAL_LIST_LIVE=true (T05-06 finding): the Live Excel panel is absent, so the export
 * profile must be choosable elsewhere, otherwise Live list components can never leave "needs Interactive Safe".
 */
test('List LiveData-only build: the export profile can be switched to Interactive Safe and back', async ({ page }) => {
  await page.goto('/?panel=all');
  await expect(page.getByText('SharePoint Live Excel, experimental')).toHaveCount(0); // the Live Excel panel is not in this build
  const control = page.getByTestId('export-profile-control');
  await expect(control).toBeVisible();
  const staticSafe = control.getByRole('radio', { name: /Static Safe/ });
  const interactive = control.getByRole('radio', { name: /Interactive Safe/ });
  await expect(staticSafe).toBeChecked(); // default stays Static Safe
  await interactive.check();
  await expect(page.getByText('Interactive Safe').first()).toBeVisible();
  await expect(page.getByRole('region', { name: /Ready to export/ }).or(page.locator('section', { hasText: 'Ready to export?' })).first()).toContainText('Interactive Safe');
  await staticSafe.check();
  await expect(staticSafe).toBeChecked();
});

test('default build: no export profile control (Static Safe only)', async ({ page }) => {
  await page.goto('http://localhost:4173/?panel=all');
  await expect(page.getByTestId('export-profile-control')).toHaveCount(0);
});
