import { test, expect, Page } from '@playwright/test';
import { loadCredentials, appendRunResult } from './excelhelper';
import { CONFIG, buildCompanyTestData } from './datagenerator';
import { savePassScreenshot, saveFailScreenshot, fillField, clickField } from './screenshothelper';

/**
 * End-to-end test: creates a new Company record in KBZMS with unique,
 * realistic test data, then verifies it appears in the Company Master
 * listing and records the generated Company Code back to Excel.
 */
test('Create new company registration and capture generated Company Code', async ({ page }) => {
  test.setTimeout(CONFIG.TEST_TIMEOUT_MS);

  try {
  const credentials = await loadCredentials(CONFIG.EXCEL_PATH, CONFIG.SHEET_NAME);
    const testData = buildCompanyTestData();

    await test.step('Log in', async () => {
      await login(page, credentials.url, credentials.userName, credentials.password);
    });

    await test.step('Navigate to Company Master → New Registration', async () => {
      await navigateToNewCompanyForm(page);
    });

    await test.step('Fill company details and save contact info', async () => {
      await fillCompanyDetails(page, testData);
    });

    await test.step('Fill address details and save', async () => {
      await fillAddressDetails(page, credentials.township, testData.street);
    });

    await test.step('Screenshot before final save', async () => {
      await savePassScreenshot(page, 'before_final_save');
    });

    await test.step('Final save of the registration form', async () => {
      await clickVisibleSaveButton(page);
    });

    console.log('Generated test data:', testData);

    const companyCode = await test.step('Search Company Master and capture Company Code', async () => {
      return searchAndGetCompanyCode(page, testData.companyName);
    });

    await test.step('Persist result to Excel', async () => {
      if (!companyCode) {
        await saveFailScreenshot(page, 'company_code_not_found');
        throw new Error('Company Code was not found after search — cannot write result to Excel.');
      }
  await appendRunResult(CONFIG.EXCEL_PATH, CONFIG.SHEET_NAME, testData.companyName, companyCode);
    });

    await savePassScreenshot(page, 'test_completed_success');
  } catch (err) {
    // Safety net: catches any failure not already covered by a granular
    // fillField/clickField screenshot below.
    await saveFailScreenshot(page, 'test_failed');
    throw err;
  }
});

// ─────────────────────────────────────────────────────────────
// Step implementations
// ─────────────────────────────────────────────────────────────

async function login(page: Page, url: string, userName: string, password: string) {
  await page.goto(url);
  await fillField(page, page.getByRole('textbox', { name: 'Username' }), userName, 'Username');
  await fillField(page, page.getByRole('textbox', { name: 'Password' }), password, 'Password');
  await clickField(page, page.getByRole('button', { name: 'Sign In' }), 'Sign In button');
}

async function navigateToNewCompanyForm(page: Page) {
  await fillField(page, page.getByRole('combobox', { name: 'Search' }), 'custom', 'Search combobox');
  await clickField(
    page,
    page.getByText('Registration > Customer/Company', { exact: true }),
    'Registration > Customer/Company menu item'
  );
  await clickField(page, page.getByText('Company Master'), 'Company Master menu item');

  await clickField(
    page,
    page.getByRole('button', { name: 'Click for New Registration ' }),
    'Click for New Registration button'
  );
  await clickField(page, page.getByRole('menuitem', { name: 'Company' }), 'Company menu item');
}

async function fillCompanyDetails(
  page: Page,
  data: { companyBranch: string; companyName: string; dicaNo: string; mobileNo: string }
) {
  await fillField(
    page,
    page.getByRole('textbox', { name: 'Company Branch' }),
    data.companyBranch,
    'Company Branch'
  );
  await fillField(
    page,
    page.getByRole('textbox', { name: 'Company Name' }),
    data.companyName,
    'Company Name'
  );
  await fillField(page, page.getByRole('textbox', { name: 'DICA No.' }), data.dicaNo, 'DICA No.');

  await clickField(page, page.getByRole('combobox', { name: 'Company Type' }), 'Company Type combobox');
  await clickField(page, page.getByText('PRIVATE COMPANIES (02)'), 'PRIVATE COMPANIES (02) option');

  await clickField(page, page.getByRole('combobox', { name: 'Contact Code' }), 'Contact Code combobox');
  await clickField(page, page.getByText('(Phone No)', { exact: true }), '(Phone No) option');

  await fillField(
    page,
    page.getByRole('textbox', { name: 'Contact Value' }),
    data.mobileNo,
    'Contact Value'
  );

  await clickField(
    page,
    page.getByLabel('Contact Details').getByRole('button', { name: 'Save' }),
    'Contact Details Save button'
  );
}

async function fillAddressDetails(page: Page, township: string, street: string) {
  await fillField(page, page.getByRole('textbox', { name: 'Street' }), street, 'Street');

  await clickField(page, page.getByRole('combobox', { name: 'Country' }), 'Country combobox');
  await clickField(page, page.getByRole('option', { name: 'MYANMAR' }), 'MYANMAR option');

  const townshipInput = page.locator("mat-form-field:has-text('Township') input");
  await clickField(page, townshipInput, 'Township input');
  await fillField(page, townshipInput, township, 'Township');

  // Wait for the autocomplete panel to populate, then select the first suggestion.
  try {
    await page.waitForTimeout(5000);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(5000);
  } catch (err) {
    await saveFailScreenshot(page, 'township_autocomplete_selection', townshipInput);
    throw new Error(`Failed to select township autocomplete suggestion: ${(err as Error).message}`);
  }

  await clickField(
    page,
    page.getByLabel('Address').getByRole('button', { name: 'Save' }),
    'Address Save button'
  );
  await page.waitForTimeout(5000);
}

/**
 * The form re-uses the "Save" label across multiple sections.
 * This clicks whichever "Save" button is currently visible/interactable
 * rather than relying on a container scope that may not always exist.
 */
async function clickVisibleSaveButton(page: Page) {
  const saveButtons = page.getByRole('button', { name: 'Save' });
  const count = await saveButtons.count();

  for (let i = 0; i < count; i++) {
    const button = saveButtons.nth(i);
    if (await button.isVisible()) {
      await clickField(page, button, 'Final Save button');
      return;
    }
  }

  await saveFailScreenshot(page, 'no_visible_save_button');
  throw new Error('No visible Save button found.');
}

async function searchAndGetCompanyCode(page: Page, companyName: string): Promise<string | undefined> {
  await clickField(page, page.getByRole('tab', { name: 'Company Master' }), 'Company Master tab');

  await fillField(page, page.getByRole('textbox', { name: 'Search' }), companyName, 'Search textbox');
  await clickField(page, page.locator('button[mattooltip="Search"]'), 'Search button');

  const companyCodeCell = page
    .locator('td.mat-column-companyCode span.fixed-width')
    .first();

  try {
    await expect(companyCodeCell).toBeVisible({ timeout: 15000 });
  } catch (err) {
    await saveFailScreenshot(page, 'company_code_cell_not_visible', companyCodeCell);
    throw new Error(`Company Code cell was not visible after search: ${(err as Error).message}`);
  }

  return (await companyCodeCell.textContent())?.trim();
}