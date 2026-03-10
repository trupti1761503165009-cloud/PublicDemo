import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { expectGrid } from './utils/navigation';

test.describe('Phase 2 - Dashboard', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
  });

  test('Card counts are visible', async ({ page }) => {
    await expect(page.getByText(/total documents/i)).toBeVisible();
    await expect(page.getByText(/templates/i)).toBeVisible();
    await expect(page.getByText(/categories/i)).toBeVisible();
  });

  test('Recent documents table visible', async ({ page }) => {
    await expectGrid(page);
  });

  test('Preview action opens panel/modal', async ({ page }) => {
    const previewBtn = page.locator('[title*="View"], [aria-label*="View"]').first();
    await previewBtn.click();
    await expect(page.locator('.ms-Panel, .ms-Modal')).toBeVisible();
  });
});
