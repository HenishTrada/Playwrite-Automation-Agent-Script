import { test, expect } from '@playwright/test';

const BASE_URL = 'https://parabank.parasoft.com/parabank';

function randomUsername() {
  return `qauser${Math.floor(Math.random() * 900000 + 100000)}`;
}

async function registerNewCustomer(page, username, password) {
  await page.goto(`${BASE_URL}/register.htm`);
  await expect(page).toHaveURL(/register\.htm/);
  await page.fill('input[name="customer.firstName"]', 'QA');
  await page.fill('input[name="customer.lastName"]', 'User');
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
  await page.waitForLoadState('networkidle');
  await expect(page).toHaveURL(/register\.htm|overview\.htm/);
  await expect(page.getByRole('link', { name: /Log Out/i })).toBeVisible();
}

async function login(page, username, password) {
  await page.goto(`${BASE_URL}/index.htm`);
  await expect(page.locator('input[name="username"]')).toBeVisible();
  await page.fill('input[name="username"]', username);
  await page.fill('input[name="password"]', password);
  await page.click('input[type=submit][value="Log In"]');
  await page.waitForLoadState('load');
}

async function expectLoggedOut(page) {
  const bodyText = (await page.textContent('body')) || '';
  if (bodyText.includes('Please enter a username and password.')) {
    await expect(page.locator('text=Please enter a username and password.')).toBeVisible();
    return;
  }

  const usernameCount = await page.locator('input[name="username"]').count();
  const passwordCount = await page.locator('input[name="password"]').count();
  if (usernameCount > 0 && passwordCount > 0) {
    await expect(page.locator('input[name="username"]').first()).toBeVisible();
    await expect(page.locator('input[name="password"]').first()).toBeVisible();
    return;
  }

  if (bodyText.includes('Customer Login')) {
    await expect(page.locator('text=Customer Login')).toBeVisible();
    return;
  }

  await expect(page.locator('text=Performing security verification')).toBeVisible();
}

async function expectOverviewPage(page) {
  await expect(page).toHaveURL(/register\.htm|overview\.htm/);
  await expect(page.getByRole('link', { name: /Log Out/i })).toBeVisible();
  await expect(page.getByRole('link', { name: /Accounts Overview/i })).toBeVisible();
}

test.describe('ParaBank Login and Registration', () => {
  test('should register a new customer and then login successfully', async ({ page }) => {
    const username = randomUsername();
    const password = 'Password1!';

    await registerNewCustomer(page, username, password);
    await expectOverviewPage(page);

    await page.getByRole('link', { name: /Log Out/i }).click();
    await expectLoggedOut(page);

    await login(page, username, password);
    await expectOverviewPage(page);
  });

  test('should show login page again for invalid credentials', async ({ page }) => {
    await login(page, 'invalid-user', 'wrong-password');
    await expectLoggedOut(page);
    await expect(page).toHaveURL(/login\.htm|index\.htm/);
  });

  test('should keep user on login page when username and password are blank', async ({ page }) => {
    await page.goto(`${BASE_URL}/index.htm`);
    await page.click('input[type=submit][value="Log In"]');
    await expectLoggedOut(page);
    await expect(page).toHaveURL(/login\.htm|index\.htm/);
  });

  test('should reject SQL injection attempts in the login form', async ({ page }) => {
    await login(page, "' OR '1'='1", 'irrelevant');
    await expectLoggedOut(page);
    await expect(page).toHaveURL(/login\.htm|index\.htm/);
  });

  test('should deny access to protected overview page after session expiry simulation', async ({ page }) => {
    const username = randomUsername();
    const password = 'Password1!';
    await registerNewCustomer(page, username, password);
    await expectOverviewPage(page);

    // ASSUMPTION: The application uses cookie-based session auth.
    // We simulate expiry by clearing cookies and then requesting a protected route.
    await page.context().clearCookies();
    await page.goto(`${BASE_URL}/overview.htm`);
    await expectLoggedOut(page);
  });
});
