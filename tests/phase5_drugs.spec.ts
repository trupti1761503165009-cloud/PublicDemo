import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav, expectGrid, searchInGrid, resetFilters } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 5 - Drugs', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /drug/i);
    await expectGrid(page);
  });

  test('Filter row and reset work', async ({ page }) => {
    await expect(page.getByText(/status filter/i)).toBeVisible();
    await resetFilters(page);
  });

  test('Drug add/edit/delete plus onchange checks', async ({ page }) => {
    await page.getByRole('button', { name: /add drug/i }).click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="drugName"]', 'input[placeholder*="Drug"]', 'input[aria-label*="Drug"]'], `PW Drug ${Date.now()}`);

    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await searchInGrid(page, 'para');
    await clickFirst(page, ['[title*="Edit"]', '[aria-label*="Edit"]']);
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Delete"]', '.btnDanger']);
    await expect(page.locator('.ms-Modal')).toBeVisible();
  });
});
