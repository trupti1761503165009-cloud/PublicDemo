import { test, expect } from '@playwright/test';

test('Open Documents Page', async ({ page }) => {

    await page.goto('SitePages/Page.aspx');

    await page.waitForLoadState('load');

    // Click Documents in sidebar
    await page.locator('.nav-item', { hasText: 'Documents' }).click();

    // Check Header
    await expect(page.locator('text=Documents').first()).toBeVisible();

    // Check Add Document Button
    const addButton = page.locator('text=Create Document').first();
    await expect(addButton).toBeVisible();

    // Click Add Document
    await addButton.click();

    // Check Form/Modal
    await expect(page.locator('text=Document Type').first()).toBeVisible();

});
