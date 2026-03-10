import { Page, expect } from '@playwright/test';

export async function openNav(page: Page, label: RegExp): Promise<void> {
  await page.getByRole('button', { name: label }).click();
}

export async function expectGrid(page: Page): Promise<void> {
  await expect(page.locator('.ms-DetailsList')).toBeVisible();
}

export async function searchInGrid(page: Page, value: string): Promise<void> {
  await page.getByPlaceholder(/search/i).fill(value);
}

export async function resetFilters(page: Page): Promise<void> {
  await page.getByRole('button', { name: /reset filters/i }).click();
}
