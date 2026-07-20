import { test, expect, Page } from '@playwright/test';
import * as XLSX from 'xlsx';
import { saveFailScreenshot, savePassScreenshot, fillField, clickField } from './screenshothelper';
import { appendCustomerRunResult } from './excelhelper';

// ═════════════════════════════════════════════════════════════
// Configuration
// ═════════════════════════════════════════════════════════════
const EXCEL_PATH = '\\\\10.100.1.27\\kurnia\\QE\\Kishore S\\Playwright_KBZ\\Login URL.xlsx';
const SHEET_NAME = 'Login Creden';

interface Credentials {
  url: string;
  customerUrl: string;
  userName: string;
  password: string;
  township: string;
}

interface CustomerTestData {
  fullName: string;
  identificationNo: string;
  dobDay: string;
  dobMonth: string;
  dobYear: string;
  mobileNo: string;
  streetValue: string;
}

// ═════════════════════════════════════════════════════════════
// Excel data loading / generation
// ═════════════════════════════════════════════════════════════

/**
 * Reads login credentials, the Customer Registration URL, and Township
 * value from the shared "Login Creden" sheet.
 */
function loadCredentials(excelPath: string, sheetName: string): Credentials {
  const workbook = XLSX.readFile(excelPath);
  const sheet = workbook.Sheets[sheetName];

  if (!sheet) {
    throw new Error(`Sheet "${sheetName}" not found in ${excelPath}`);
  }

  const getCell = (cellRef: string): string => {
    const cell = sheet[cellRef];
    return cell ? String(cell.v).trim() : '';
  };

  return {
    url: getCell('E3'),
    customerUrl: getCell('E16'),
    userName: getCell('E4'),
    password: getCell('E5'),
    township: getCell('E22'),
  };
}

/**
 * Builds a fresh set of unique, randomized customer data for each test run:
 * - Full Name: random first name + 4-digit unique suffix
 * - Identification No.: "Y" + current year + 4 random digits (e.g. Y20269001)
 * - Date of Birth: random date, 18–60 years before today
 * - Mobile No.: 8 digits, always starting with 0
 * - Street: "Street" + random 3-digit number
 */
function buildCustomerTestData(): CustomerTestData {
  const FIRST_NAMES = ['Kishore', 'Elakkiyan', 'Gayathri', 'Deepa', 'Deepan', 'Bharathwaj'];
  const MIN_AGE = 18;
  const MAX_AGE = 60;

  const suffix = Date.now().toString().slice(-4);
  const fullName = `${FIRST_NAMES[Math.floor(Math.random() * FIRST_NAMES.length)]}${suffix}`;

  // Format: Y<current year><4 random digits> e.g. Y20269001
  const currentYear = new Date().getFullYear();
  const randomDigits = String(Math.floor(Math.random() * 10000)).padStart(4, '0');
  const identificationNo = `Y${currentYear}${randomDigits}`;

  const randomAgeYears = Math.floor(Math.random() * (MAX_AGE - MIN_AGE + 1)) + MIN_AGE;
  const dobDate = new Date();
  dobDate.setFullYear(dobDate.getFullYear() - randomAgeYears);
  dobDate.setMonth(Math.floor(Math.random() * 12));
  dobDate.setDate(Math.floor(Math.random() * 28) + 1); // safe for all months

  const dobDay = String(dobDate.getDate()).padStart(2, '0');
  const dobMonth = dobDate.toLocaleString('en-US', { month: 'short' }); // e.g. "Oct"
  const dobYear = String(dobDate.getFullYear());

  const mobileNo = '0' + String(Math.floor(Math.random() * 9_000_000) + 1_000_000); // 8 digits, starts with 0
  const streetValue = `Street ${Math.floor(Math.random() * 900) + 100}`; // 3-digit number

  return { fullName, identificationNo, dobDay, dobMonth, dobYear, mobileNo, streetValue };
}

// ═════════════════════════════════════════════════════════════
// Reusable UI helpers
// ═════════════════════════════════════════════════════════════

/**
 * Logs into KBZMS using the given credentials.
 */
async function login(page: Page, url: string, userName: string, password: string): Promise<void> {
  await page.goto(url);
  await fillField(page, page.getByRole('textbox', { name: /username/i }), userName, 'Username');
  await fillField(page, page.getByRole('textbox', { name: /password/i }), password, 'Password');
  await clickField(page, page.getByRole('button', { name: /sign in/i }), 'Sign In');
  await expect(page.getByRole('heading', { name: /good day|dashboard/i }).first()).toBeVisible({ timeout: 20_000 });
}

/**
 * Generic mat-autocomplete dropdown handler (Title, Identification Code, Country, etc.).
 * Types the search text, waits for the option panel, and clicks the best match
 * (exact match preferred, falling back to a partial/contains match).
 */
async function selectAutocompleteDropdown(page: Page, comboLabel: string, searchText: string): Promise<void> {
  const combo = page.getByRole('combobox', { name: comboLabel });
  await clickField(page, combo, `${comboLabel} dropdown`);

  try {
    await combo.fill(searchText);
    await page.waitForTimeout(1000);
  } catch {
    // Not an editable combobox — the list is likely already open.
  }

  await page
    .locator('mat-option, [role="option"]')
    .first()
    .waitFor({ state: 'visible', timeout: 5000 })
    .catch(() => { });

  const options = page.locator('mat-option, [role="option"]');
  const count = await options.count();

  const optionTexts: string[] = [];
  for (let i = 0; i < count; i++) {
    optionTexts.push((await options.nth(i).textContent())?.trim() ?? '');
  }
  console.log(`[${comboLabel}] visible options:`, JSON.stringify(optionTexts));

  const exactIndex = optionTexts.findIndex((text) => text.toLowerCase() === searchText.toLowerCase());
  const partialIndex = optionTexts.findIndex((text) => text.toLowerCase().includes(searchText.toLowerCase()));
  const matchIndex = exactIndex !== -1 ? exactIndex : partialIndex;

  if (matchIndex === -1) {
    await saveFailScreenshot(page, `${comboLabel}_option_not_found`, combo);
    throw new Error(`No option found for "${comboLabel}" matching "${searchText}". Visible options: ${JSON.stringify(optionTexts)}`);
  }

  const option = options.nth(matchIndex);
  await option.scrollIntoViewIfNeeded();
  await option.click({ force: true, timeout: 5000 });
}

/**
 * Selects "U" from the Title autocomplete field.
 */
async function selectTitle(page: Page): Promise<void> {
  const titleCombo = page.getByRole('combobox', { name: 'Title' });
  await clickField(page, titleCombo, 'Title dropdown');
  await page.waitForTimeout(500);

  let options = page.locator('mat-option, [role="option"]');
  let count = await options.count();

  if (count === 0) {
    await titleCombo.click();
    await page.waitForTimeout(1000);
    options = page.locator('mat-option, [role="option"]');
    count = await options.count();
  }

  const optionTexts: string[] = [];
  for (let i = 0; i < count; i++) {
    optionTexts.push((await options.nth(i).textContent())?.trim() ?? '');
  }
  console.log('[Title] visible options:', JSON.stringify(optionTexts));

  const targetOption = page.locator('mat-option, [role="option"]', { hasText: /^U$/ }).first();

  try {
    await targetOption.waitFor({ state: 'visible', timeout: 3000 });
    await targetOption.click({ force: true, timeout: 5000 });
  } catch (err) {
    await saveFailScreenshot(page, 'Title_option_not_found', titleCombo);
    throw new Error(`Failed to click Title option "U": ${(err as Error).message}. Visible options: ${JSON.stringify(optionTexts)}`);
  }

  await page.waitForTimeout(500);
}

/**
 * Selects "Passport" from the Identification Code autocomplete field.
 * Uses keyboard navigation (ArrowDown + Enter) instead of a mouse click,
 * since the option list can re-render mid-click and detach the element.
 */
async function selectIdentificationCode(page: Page): Promise<void> {
  const combo = page.getByRole("combobox", {
    name: /Identification Code/i
  });

  await combo.click();
  await combo.fill("");

  // Type like a real user
  await combo.pressSequentially("Passport", { delay: 80 });

  // Wait until Angular closes the autocomplete
  await expect(combo).toHaveAttribute("aria-expanded", "false", {
    timeout: 10000
  });

  // Verify Passport is selected
  await expect(combo).toHaveValue(/Passport/i);
}

/**
 * Fills the Identification No. field reliably.
 *
 * Root cause of the flakiness: right after "Passport" is selected in the
 * Identification Code dropdown, Angular has a valueChanges subscription
 * that resets/clears the Identification No. field a moment later (the
 * expected format differs per ID code). If we start typing immediately,
 * that async reset fires mid-typing and wipes out the first few
 * characters (observed: "Y20265060" -> "265060", losing the leading
 * "Y20"). It's a race with Angular's own logic, not a Playwright typing
 * speed problem.
 *
 * Fix: (1) give the form a moment to settle after the code selection
 * before touching this field, and (2) type, blur, and verify the value —
 * retrying the whole fill a few times if Angular still clobbers it.
 */
async function fillIdentificationNumber(page: Page, value: string): Promise<void> {
  const identificationNo = page.locator('input[data-cy="idenNo"]');
  await expect(identificationNo).toBeVisible({ timeout: 10000 });

  // Let Angular finish whatever it's doing after the Identification Code
  // selection (including any auto-clear of this field) before we type.
  await page.waitForTimeout(1000);

  const maxAttempts = 3;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    await clickField(page, identificationNo, `Identification No. input (attempt ${attempt})`);

    // Clear any existing value first
    await identificationNo.press('Control+A');
    await identificationNo.press('Delete');
    await page.waitForTimeout(200);

    // Type like a real user instead of .fill(), so Angular's (input) /
    // (ngModelChange) bindings actually fire per character
    await identificationNo.pressSequentially(value, { delay: 100 });

    // Blur to force Angular to commit the value / run validation
    await identificationNo.blur();

    try {
      // Don't move on until the value has actually stuck in the DOM
      await expect(identificationNo).toHaveValue(value, { timeout: 3000 });
      console.log(`Identification No. confirmed on attempt ${attempt}:`, await identificationNo.inputValue());
      break;
    } catch {
      const actual = await identificationNo.inputValue();
      console.log(`Attempt ${attempt} failed — expected "${value}" but field has "${actual}". Retrying...`);

      if (attempt === maxAttempts) {
        await saveFailScreenshot(page, 'identification_no_value_mismatch', identificationNo);
        throw new Error(
          `Identification No. field kept losing characters after ${maxAttempts} attempts. Expected "${value}" but got "${actual}"`
        );
      }
    }
  }

  // Give Angular's async validator (e.g. duplicate ID check) time to
  // settle instead of racing straight into the Gender dropdown
  await page.waitForTimeout(800);

  const idenError = page.locator('mat-error').filter({ hasText: /identification/i });
  if (await idenError.count()) {
    const errorText = (await idenError.first().textContent())?.trim();
    await saveFailScreenshot(page, 'identification_no_validation_error', identificationNo);
    throw new Error(`Identification No. validation error: ${errorText}`);
  }
}

/**
 * Selects "Male" from the plain mat-select Gender dropdown.
 */
async function selectGender(page: Page): Promise<void> {
  // Open Gender dropdown
  const gender = page.locator("mat-form-field")
    .filter({ hasText: "Gender" })
    .locator("mat-select");

  await gender.click();

  // Wait for dropdown options
  await page.waitForSelector("mat-option", {
    state: "visible",
    timeout: 10000
  });

  const options = page.locator("mat-option");
  const count = await options.count();

  console.log("Gender option count:", count);

  for (let i = 0; i < count; i++) {
    console.log("Option:", await options.nth(i).innerText());
  }

  // Click Male
  await options
    .filter({ hasText: "Male" })
    .first()
    .click({ force: true });

  await page.waitForTimeout(500);
}

/**
 * Opens the Date of Birth calendar and navigates to the given day/month/year.
 */
async function selectDateOfBirth(page: Page, day: string, month: string, year: string): Promise<void> {
  const calendarToggle = page.getByRole('button', { name: 'Open calendar' });
  await clickField(page, calendarToggle, 'Date Of Birth calendar toggle');
  await page.locator('mat-calendar').waitFor({ state: 'visible', timeout: 5000 });

  const periodButton = page.locator('.mat-calendar-period-button');
  await clickField(page, periodButton, 'Calendar period button (open year range view)');
  await page.locator('.mat-calendar-body-cell').first().waitFor({ state: 'visible', timeout: 5000 });

  // Navigate back through year ranges until the target year is visible
  const prevRangeButton = page.locator('.mat-calendar-previous-button');
  let yearFound = false;

  for (let attempt = 0; attempt < 30; attempt++) {
    const cells = page.locator('.mat-calendar-body-cell');
    const count = await cells.count();
    const texts: string[] = [];
    for (let i = 0; i < count; i++) {
      texts.push((await cells.nth(i).textContent())?.trim() ?? '');
    }
    if (texts.includes(year)) {
      yearFound = true;
      break;
    }
    await clickField(page, prevRangeButton, 'Previous year range');
    await page.waitForTimeout(300);
  }

  if (!yearFound) {
    await saveFailScreenshot(page, `year_${year}_not_found_in_range`);
    throw new Error(`Could not find year ${year} after navigating back through year ranges`);
  }

  // Click year
  if (!(await clickCalendarCell(page, year))) {
    await saveFailScreenshot(page, `year_${year}_click_failed`);
    throw new Error(`Found year ${year} in range but failed to click it`);
  }

  // Click month
  await page.locator('.mat-calendar-body-cell').first().waitFor({ state: 'visible', timeout: 5000 });
  if (!(await clickCalendarCell(page, month, true))) {
    await saveFailScreenshot(page, `month_${month}_click_failed`);
    throw new Error(`Could not find/click month "${month}"`);
  }

  // Click day (leading zero stripped to match rendered cell text)
  const dayNum = String(parseInt(day, 10));
  await page.locator('.mat-calendar-body-cell').first().waitFor({ state: 'visible', timeout: 5000 });
  if (!(await clickCalendarCell(page, dayNum, false, true))) {
    await saveFailScreenshot(page, `day_${day}_click_failed`);
    throw new Error(`Could not find/click day "${day}"`);
  }
}

/**
 * Clicks a calendar cell (year, month, or day) matching the given text.
 * @param caseInsensitive - set true for month names (e.g. "Oct")
 * @param excludeDisabled - set true for day cells, to skip adjacent-month days
 */
async function clickCalendarCell(
  page: Page,
  text: string,
  caseInsensitive = false,
  excludeDisabled = false
): Promise<boolean> {
  const selector = excludeDisabled
    ? '.mat-calendar-body-cell:not(.mat-calendar-body-disabled)'
    : '.mat-calendar-body-cell';
  const cells = page.locator(selector);
  const count = await cells.count();

  for (let i = 0; i < count; i++) {
    const cellText = (await cells.nth(i).textContent())?.trim() ?? '';
    const isMatch = caseInsensitive ? cellText.toLowerCase() === text.toLowerCase() : cellText === text;
    if (isMatch) {
      await cells.nth(i).scrollIntoViewIfNeeded();
      await cells.nth(i).click({ force: true });
      return true;
    }
  }
  return false;
}

// ═════════════════════════════════════════════════════════════
// Test
// ═════════════════════════════════════════════════════════════
test('Customer registration — full flow with Excel-driven data', async ({ page }) => {
  test.setTimeout(180_000);

  const credentials = loadCredentials(EXCEL_PATH, SHEET_NAME);
  const testData = buildCustomerTestData();
  console.log('Generated test data:', testData);
  console.log('Loaded credentials:', { ...credentials, password: '****' });

  // ── Login & navigate to Customer Registration ──
  try {
    await login(page, credentials.url, credentials.userName, credentials.password);
    await page.goto(credentials.customerUrl);
    await expect(page.getByText('Basic Details').first()).toBeVisible({ timeout: 20_000 });

    // ── Basic Details ──
    await selectTitle(page);

    const fullNameInput = page.locator('input[data-cy="name"]');
    await expect(fullNameInput).toBeVisible();
    await fullNameInput.click();
    await fullNameInput.fill(testData.fullName);
    await expect(fullNameInput).toHaveValue(testData.fullName);
  } catch (error) {
    await saveFailScreenshot(page, 'title_and_fullname_failed');
    throw error;
  }

  // ── Identification Code + No. ──
  await selectIdentificationCode(page);
  console.log("Identification Code:", await page.getByRole("combobox", {
    name: /Identification Code/i
  }).inputValue());

  await fillIdentificationNumber(page, testData.identificationNo);

  await selectGender(page);
  await selectDateOfBirth(page, testData.dobDay, testData.dobMonth, testData.dobYear);

  // ── Contact Details ──
  const contactValueInput = page.locator('input#contactNo');
  await expect(contactValueInput).toBeVisible();
  await contactValueInput.click();
  await contactValueInput.fill(testData.mobileNo);
  await expect(contactValueInput).toHaveValue(testData.mobileNo);

  const contactSaveButton = page.getByLabel('Contact Details').getByRole('button', { name: 'Save' });
  await clickField(page, contactSaveButton, 'Contact Details Save button');

  // ── Address Details ──
  const streetInput = page.locator('input[formcontrolname="street"]');
  await expect(streetInput).toBeVisible();
  await streetInput.click();
  await streetInput.fill(testData.streetValue);
  await expect(streetInput).toHaveValue(testData.streetValue);

  await selectAutocompleteDropdown(page, 'Country', 'Myanmar');

  const townshipInput = page.getByRole('combobox', { name: 'Township' });
  await clickField(page, townshipInput, 'Township input');
  await townshipInput.fill(credentials.township);

  try {
    await page.waitForTimeout(5000);
    await page.keyboard.press('Enter');
    await page.waitForTimeout(5000);
  } catch (err) {
    await saveFailScreenshot(page, 'township_autocomplete_selection', townshipInput);
    throw new Error(`Failed to select township autocomplete suggestion: ${(err as Error).message}`);
  }

  const addressSaveButton = page.getByLabel('Address Details').getByRole('button', { name: 'Save' });
  await clickField(page, addressSaveButton, 'Address Details Save button');
  await page.waitForTimeout(5000);
  await savePassScreenshot(page, 'customer_saved_successfully');

  // ── Final Save ──
  const finalSaveButton = page.getByRole('button', { name: 'Save' }).last();
  await clickField(page, finalSaveButton, 'Final Save button');
  await page.waitForTimeout(5000);

  console.log('Final generated customer data used:', testData);

  // ── Verify via Registration List search ──
  await page.goto('https://kbzms-iuat.kgisl.com/#/general/registration/registration-new-list');
  await expect(page.getByText('Registration List').first()).toBeVisible({ timeout: 15_000 });

  const customerMasterTab = page.getByText('Customer Master', { exact: true });
  if (await customerMasterTab.count()) {
    await customerMasterTab.click();
    await page.waitForTimeout(1000);
  }

  const searchInput = page.getByRole('textbox', { name: 'Search' });
  await expect(searchInput).toBeVisible({ timeout: 10_000 });
  await searchInput.click();
  await searchInput.fill('');
  await searchInput.fill(testData.fullName);
  await expect(searchInput).toHaveValue(testData.fullName);
  console.log('Search box value confirmed:', await searchInput.inputValue());

  const searchButton = page.locator('button[mattooltip="Search"]');
  await clickField(page, searchButton, 'Search button');
  await page.waitForTimeout(3000);

  const resultRow = page.locator('table tbody tr').first();
  await expect(resultRow).toBeVisible({ timeout: 10_000 });

  const referenceNo = (await resultRow.locator('td').nth(0).textContent())?.trim() ?? '';
  const customerName = (await resultRow.locator('td').nth(1).textContent())?.trim() ?? '';
  const identificationNumber = (await resultRow.locator('td').nth(2).textContent())?.trim() ?? '';

  console.log(`Reference No. ${referenceNo} | Customer Name ${customerName} | Identification Number ${identificationNumber}`);

  if (!customerName.toLowerCase().includes(testData.fullName.toLowerCase())) {
    throw new Error(
      `Search result mismatch — expected customer name to contain "${testData.fullName}" but got "${customerName}"`
    );
  }

  await savePassScreenshot(page, 'customer_search_verified');

  // ── Persist result to Excel ──
 await appendCustomerRunResult(EXCEL_PATH, SHEET_NAME, referenceNo, customerName, identificationNumber);
});