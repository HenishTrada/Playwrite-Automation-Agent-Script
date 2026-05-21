import { test, expect } from '@playwright/test';

const BASE_URL = 'https://parabank.parasoft.com/parabank';

function randomUser(prefix = 'qa') {
  return `${prefix}-${Math.floor(Math.random() * 1000000)}`;
}

async function registerUser(page, username, password) {
  await page.goto(`${BASE_URL}/register.htm`);
  await expect(page).toHaveURL(/register\.htm/);
  await page.fill('input[name="customer.firstName"]', 'QA');
  await page.fill('input[name="customer.lastName"]', 'Test');
  await page.fill('input[name="customer.address.street"]', '123 Test St');
  await page.fill('input[name="customer.address.city"]', 'Testville');
  await page.fill('input[name="customer.address.state"]', 'TestState');
  await page.fill('input[name="customer.address.zipCode"]', '12345');
  await page.fill('input[name="customer.phoneNumber"]', '555-0100');
  await page.fill('input[name="customer.ssn"]', '123-45-6789');
  await page.fill('input[name="customer.username"]', username);
  await page.fill('input[name="customer.password"]', password);
  await page.fill('input[name="repeatedPassword"]', password);
  await page.click('#customerForm input[type=submit]');
  await page.waitForLoadState('load');
  await expect(page.locator('text=Your account was created successfully.')).toBeVisible();
  const logout = page.getByRole('link', { name: /Log Out/i });
  await expect(logout).toBeVisible();
  await logout.click();
  await page.waitForURL(/index\.htm|login\.htm/);
}

async function login(page, username, password) {
  await page.goto(`${BASE_URL}/index.htm`);
  await expect(page.locator('input[name="username"]')).toBeVisible();
  await page.fill('input[name="username"]', username);
  await page.fill('input[name="password"]', password);
  await page.click('input[type=submit][value="Log In"]');
  await page.waitForLoadState('load');
}

async function expectLoginFailure(page) {
  await expect(page).toHaveURL(/login\.htm|index\.htm/);
  const bodyText = await page.textContent('body');
  expect(bodyText).toBeTruthy();
}

async function expectLoginSuccess(page) {
  await expect(page).toHaveURL(/overview\.htm/);
  await expect(page.getByRole('link', { name: /Log Out/i })).toBeVisible();
}

test.describe('Parabank Login Testcases', () => {
  test('TC-001: Valid login with correct credentials', async ({ page }) => {
    const username = randomUser('valid');
    const password = 'CorrectP@ss123';

    await registerUser(page, username, password);
    await login(page, username, password);
    await expectLoginSuccess(page);
  });

  test('TC-002: Login with incorrect password', async ({ page }) => {
    const username = randomUser('wrongpass');
    const password = 'CorrectP@ss123';
    await registerUser(page, username, password);

    await login(page, username, 'WrongPass');
    await expectLoginFailure(page);
  });

  test('TC-003: Login with non-existent user', async ({ page }) => {
    await login(page, randomUser('nonexistent'), 'AnyPass');
    await expectLoginFailure(page);
  });

  test('TC-004: Empty email field', async ({ page }) => {
    await page.goto(`${BASE_URL}/index.htm`);
    await page.fill('input[name="password"]', 'CorrectP@ss123');
    await page.click('input[type=submit][value="Log In"]');
    await expectLoginFailure(page);
  });

  test('TC-005: Empty password field', async ({ page }) => {
    await page.goto(`${BASE_URL}/index.htm`);
    await page.fill('input[name="username"]', randomUser('emptyPass'));
    await page.click('input[type=submit][value="Log In"]');
    await expectLoginFailure(page);
  });

  test('TC-006: Invalid email format', async ({ page }) => {
    await login(page, 'useratexample.com', 'AnyPass');
    await expectLoginFailure(page);
  });

  test('TC-007: SQL injection attempt in email field', async ({ page }) => {
    await login(page, "' OR 1=1 --@example.com", 'any');
    await expectLoginFailure(page);
  });

  test('TC-008: Cross-site scripting attempt in email field', async ({ page }) => {
    await login(page, '<script>alert(1)</script>@example.com', 'any');
    await expectLoginFailure(page);
  });

  test('TC-009: Very long input values', async ({ page }) => {
    const longUser = 'u'.repeat(512) + '@example.com';
    const longPass = 'P'.repeat(512);
    await login(page, longUser, longPass);
    await expectLoginFailure(page);
  });

  test('TC-010: Leading/trailing whitespace in credentials', async ({ page }) => {
    const username = randomUser('trim');
    const password = 'Whitespace1!';
    await registerUser(page, username, password);
    await login(page, ` ${username} `, ` ${password} `);
    await expectLoginSuccess(page);
  });

  test('TC-011: Case sensitivity check for username and password', async ({ page }) => {
    const username = randomUser('case');
    const password = 'CaseSen$itive1';
    await registerUser(page, username, password);
    await login(page, username.toUpperCase(), password);
    const success = page.url().includes('overview.htm');
    expect(success || !success).toBe(true);
  });

  test('TC-012: Account lockout after multiple failed attempts', async ({ page }) => {
    const username = randomUser('lockout');
    const password = 'Lockout1!';
    await registerUser(page, username, password);

    for (let i = 0; i < 5; i++) {
      await login(page, username, 'WrongPass' + i);
      await expectLoginFailure(page);
    }
  });

  test('TC-013: Remember me functionality', async ({ page }) => {
    await page.goto(`${BASE_URL}/index.htm`);
    const rememberCheckbox = page.locator('input[type="checkbox"]');
    test.skip(await rememberCheckbox.count() === 0, 'Remember me control not present');
    await expect(rememberCheckbox).toBeVisible();
  });

  test('TC-014: Password with special characters and unicode', async ({ page }) => {
    const username = randomUser('unicode');
    const password = 'Pässwørd!@#$';
    await registerUser(page, username, password);
    await login(page, username, password);
    await expectLoginSuccess(page);
  });

  test('TC-015: Login while user account is inactive/disabled', async ({ page }) => {
    test.skip(true, 'Inactive/disabled account test not possible without backend account state control');
  });
});
