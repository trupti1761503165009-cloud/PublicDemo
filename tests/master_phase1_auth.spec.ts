import { test, expect } from '@playwright/test';
import { loginAs, logout } from './utils/roles';

test.describe('Phase 1 - Authentication', () => {
  test('Admin login, dashboard redirect, and logout', async ({ page }) => {
    await loginAs(page, 'admin');
    await expect(page.getByText(/dashboard/i)).toBeVisible();
    await logout(page);
  });

  test('HR login and session validation', async ({ page }) => {
    await loginAs(page, 'hr');
    await expect(page.getByText(/dashboard|templates|categories/i)).toBeVisible();
  });

  test('Member login and restricted landing', async ({ page }) => {
    await loginAs(page, 'member');
    await expect(page.getByText(/my documents|dashboard/i)).toBeVisible();
  });
});
