import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav } from './utils/navigation';

test.describe('Phase 9 - Reports', () => {
  test.beforeEach(async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /report/i);
  });

  test('Charts and filters render', async ({ page }) => {
    await expect(page.getByText(/reports|status distribution|trend/i)).toBeVisible();
  });

  test('Export actions visible', async ({ page }) => {
    await expect(page.getByText(/export|excel|pdf|email/i)).toBeVisible();
  });
});
