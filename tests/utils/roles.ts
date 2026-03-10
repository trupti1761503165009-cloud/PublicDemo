import { Page, expect } from '@playwright/test';

export type DmsRole = 'admin' | 'hr' | 'member';

const creds: Record<DmsRole, { username: string; password: string }> = {
  admin: {
    username: process.env.DMS_ADMIN_USER || 'admin@example.com',
    password: process.env.DMS_ADMIN_PASS || 'Password@123'
  },
  hr: {
    username: process.env.DMS_HR_USER || 'hr@example.com',
    password: process.env.DMS_HR_PASS || 'Password@123'
  },
  member: {
    username: process.env.DMS_MEMBER_USER || 'member@example.com',
    password: process.env.DMS_MEMBER_PASS || 'Password@123'
  }
};

export async function loginAs(page: Page, role: DmsRole): Promise<void> {
  const baseURL = process.env.DMS_BASE_URL || 'http://localhost:4321';
  await page.goto(baseURL);

  await page.getByLabel(/email|username/i).fill(creds[role].username);
  await page.getByLabel(/password/i).fill(creds[role].password);
  await page.getByRole('button', { name: /login|sign in/i }).click();

  await expect(page.getByText(/dashboard|drug management system/i)).toBeVisible();
}

export async function logout(page: Page): Promise<void> {
  await page.getByRole('button', { name: /logout|sign out/i }).click();
}
