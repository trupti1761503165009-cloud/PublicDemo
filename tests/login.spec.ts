import { test, expect } from '@playwright/test';

test('Login to SharePoint', async ({ page }) => {
    await page.goto('https://yourtenant.sharepoint.com');

    await page.fill('input[type="email"]', 'your-email@domain.com');
    await page.click('input[type="submit"]');

    await page.fill('input[type="password"]', 'your-password');
    await page.click('input[type="submit"]');

    await page.waitForLoadState('networkidle');

    await expect(page).toHaveURL(/sharepoint/);
});