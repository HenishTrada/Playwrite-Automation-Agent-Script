// @ts-check
import { test, expect } from '@playwright/test';

test('open simform in Chrome and save screenshot', async ({ page }) => {
  await page.goto('https://www.simform.com', { waitUntil: 'networkidle' });

  const title = await page.title();
  console.log('Page title:', title);

  await page.screenshot({ path: 'tests/simform-screenshot.png', fullPage: true });

  // Basic assertion to ensure navigation succeeded
  expect(title).toContain('Simform');
});
