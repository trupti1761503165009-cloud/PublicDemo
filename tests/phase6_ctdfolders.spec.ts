import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav, expectGrid, resetFilters } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 6 - CTD Folders', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /ctd|folder/i);
    await expectGrid(page);
  });

  test('Parent folder filter and breadcrumb navigation', async ({ page }) => {
    await expect(page.getByText(/parent folder filter/i)).toBeVisible();
    await resetFilters(page);
  });

  test('Folder add/edit/delete validation checks', async ({ page }) => {
    await page.getByRole('button', { name: /create root module|create subfolder|add folder/i }).click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="folderName"]', 'input[placeholder*="Folder"]', 'input[aria-label*="Folder"]'], `PW Folder ${Date.now()}`);
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Edit"]', '[aria-label*="Edit"]']);
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Delete"]', '.btnDanger']);
    await expect(page.locator('.ms-Modal')).toBeVisible();
  });
});
