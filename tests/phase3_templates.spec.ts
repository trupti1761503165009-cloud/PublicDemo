import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav, expectGrid, searchInGrid, resetFilters } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 3 - Templates', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /template/i);
    await expectGrid(page);
  });

  test('Search and reset filters work', async ({ page }) => {
    await searchInGrid(page, 'sample');
    await resetFilters(page);
  });

  test('Template add form has validation and onchange behavior', async ({ page }) => {
    await page.getByRole('button', { name: /upload template|add template/i }).click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="templateName"]', 'input[placeholder*="Template"]', 'input[aria-label*="Template"]'], `PW Template ${Date.now()}`);
    const status = page.locator('select[name="status"], [aria-label*="Status"] select').first();
    if (await status.count()) {
      const options = status.locator('option');
      const count = await options.count();
      if (count > 1) {
        const nextVal = await options.nth(1).getAttribute('value');
        if (nextVal) {
          await status.selectOption(nextVal);
          await expect(status).toHaveValue(nextVal);
        }
      }
    }
  });

  test('Template edit and delete entry points are visible', async ({ page }) => {
    await clickFirst(page, ['[title*="Edit"]', '[aria-label*="Edit"]']);
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Delete"]', '.btnDanger']);
    await expect(page.locator('.ms-Modal')).toBeVisible();
  });
});
