import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav, expectGrid, resetFilters } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 7 - Documents', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /document/i);
    await expectGrid(page);
  });

  test('Filter row and tabs are visible', async ({ page }) => {
    await expect(page.getByText(/structure/i)).toBeVisible();
    await expect(page.getByText(/my requests|pending approvals/i)).toBeVisible();
    await resetFilters(page);
  });

  test('Document add/edit/delete validation checkpoints', async ({ page }) => {
    await page.getByRole('button', { name: /add document|create document/i }).first().click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")', 'button:has-text("Create")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="documentName"]', 'input[placeholder*="Document"]', 'input[aria-label*="Document"]'], `PW Document ${Date.now()}`);
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Edit"]', '[aria-label*="Edit"]']);
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);

    await clickFirst(page, ['[title*="Delete"]', '.btnDanger']);
    await expect(page.locator('.ms-Modal')).toBeVisible();
  });
});
