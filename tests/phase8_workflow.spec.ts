import { test, expect } from '@playwright/test';
import { loginAs } from './utils/roles';
import { openNav } from './utils/navigation';

test.describe('Phase 8 - Workflow', () => {
  test('Member submits document for review', async ({ page }) => {
    await loginAs(page, 'member');
    await openNav(page, /document/i);
    await expect(page.getByText(/submit|pending approval/i)).toBeVisible();
  });

  test('Approver can approve/reject actions visibility', async ({ page }) => {
    await loginAs(page, 'admin');
    await openNav(page, /document/i);
    await expect(page.getByText(/approve|reject|final/i)).toBeVisible();
  });
});
