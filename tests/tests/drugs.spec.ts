import { test, expect } from '@playwright/test';

test('Open Drugs Database Page', async ({ page }) => {

    await page.goto('SitePages/Page.aspx');

    await page.waitForLoadState('load');

    // Click Drugs Database in sidebar
    await page.locator('.nav-item', { hasText: 'Drugs Database' }).click();

    // Check Header
    await expect(page.locator('text=Drugs Database').first()).toBeVisible();

    // Check Add Drug Button
    const addButton = page.locator('text=Add Drug').first();
    await expect(addButton).toBeVisible();

});
