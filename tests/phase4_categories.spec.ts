import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav, expectGrid, searchInGrid } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 4 - Categories', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /categor/i);
    await expectGrid(page);
  });

  test('Hierarchy grid visible and searchable', async ({ page }) => {
    await searchInGrid(page, 'module');
  });

  test('Category add/edit/delete with validation checkpoints', async ({ page }) => {
    await page.getByRole('button', { name: /add category/i }).click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="categoryName"]', 'input[placeholder*="Category"]', 'input[aria-label*="Category"]'], `PW Category ${Date.now()}`);
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Edit"]', '[aria-label*="Edit"]']);
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Delete"]', '.btnDanger']);
    await expect(page.locator('.ms-Modal')).toBeVisible();
  });
});
