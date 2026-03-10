import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav } from './utils/navigation';
import { clickFirst, fillFirstAvailable, assertValidationMessage } from './utils/crud';

test.describe('Phase 10 - Permissions', () => {
  test('Admin access includes user management and CRUD validation', async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /users?\s*&\s*permissions?|permissions?/i);
    await expect(page.getByText(/users?\s*&\s*permissions?/i)).toBeVisible();

    await page.getByRole('button', { name: /add user/i }).click();
    await clickFirst(page, ['button:has-text("Save")', 'button:has-text("Submit")']);
    await assertValidationMessage(page);

    await fillFirstAvailable(page, ['input[name="email"]', 'input[placeholder*="Email"]', 'input[aria-label*="Email"]'], `pw-user-${Date.now()}@example.com`);
    await clickFirst(page, ['button:has-text("Cancel")', 'button[aria-label="Close"]']);
  });

  test('HR restricted from admin-only actions', async ({ page }) => {
    await loginAs(page, 'hr');
    await expect(page.getByText(/users?\s*&\s*permissions?/i)).not.toBeVisible();
  });

  test('Member restricted to own scope', async ({ page }) => {
    await loginAs(page, 'member');
    await expect(page.getByText(/my documents|dashboard/i)).toBeVisible();
  });
});
