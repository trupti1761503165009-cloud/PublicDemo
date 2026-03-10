import { Page, expect, Locator } from '@playwright/test';

export async function clickFirst(page: Page, selectors: string[]): Promise<void> {
  for (const selector of selectors) {
    const loc = page.locator(selector).first();
    if (await loc.count()) {
      await loc.click();
      return;
    }
  }
  throw new Error(`Unable to click any selector: ${selectors.join(', ')}`);
}

export async function expectVisibleAny(page: Page, selectors: string[]): Promise<Locator> {
  for (const selector of selectors) {
    const loc = page.locator(selector).first();
    if (await loc.count()) {
      await expect(loc).toBeVisible();
      return loc;
    }
  }
  throw new Error(`None of selectors found: ${selectors.join(', ')}`);
}

export async function fillFirstAvailable(page: Page, selectors: string[], value: string): Promise<void> {
  for (const selector of selectors) {
    const loc = page.locator(selector).first();
    if (await loc.count()) {
      await loc.fill(value);
      return;
    }
  }
  throw new Error(`No fillable selector found: ${selectors.join(', ')}`);
}

export async function assertValidationMessage(page: Page): Promise<void> {
  await expectVisibleAny(page, ['.field-error', '.ms-TextField-errorMessage', 'text=/required|please enter|invalid/i']);
}
