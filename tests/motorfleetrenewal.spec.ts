import { test, expect } from '@playwright/test';
import { processQualityCheck } from './qualitycheckhelper';
import {
readIndividualRenewalLoginCredentials as readLoginCredentials,
  getNextRenewalRow,
  writeRenewalResult,
} from './excelhelper';
import { saveRenewalScreenshot } from './screenshothelper';

test('Renewal Process', async ({ page }) => {
  test.setTimeout(120000);

  // Read login creds + next unprocessed Policy No from Excel
  const { url, username, password } = readLoginCredentials();
  const { rowNumber, policyNo } = getNextRenewalRow();

  console.log(`Processing row ${rowNumber} - Policy No: ${policyNo}`);

  try {
    await page.goto(url);

    // Login
    await page.getByRole('textbox', { name: 'Username' }).fill(username);
    await page.getByRole('textbox', { name: 'Password' }).fill(password);
    await page.getByRole('button', { name: 'Sign In' }).click();

    // Wait for spinner to disappear after login
    const spinner = page.locator('#spinner');
    await spinner.waitFor({ state: 'hidden', timeout: 60000 }).catch(() => { });

    // Open menu
    await page.locator('#sidebarCollapse').click();

    // Transaction
    await page.locator('a').filter({ hasText: 'Transaction' }).first().click();

    // Renewal
    await page.getByRole('link', { name: /Renewal/i }).click();

    // Wait for renewal page to finish loading
    await spinner.waitFor({ state: 'hidden', timeout: 60000 }).catch(() => { });
    await page.waitForLoadState('networkidle');

    // Wait until the radio button is visible
    const radioButton = page.locator('#mat-radio-3');
    await expect(radioButton).toBeVisible({ timeout: 30000 });

    // Click the radio button
    await radioButton.click();

    // Policy Number
    const filterBtn = page.getByRole('button', { name: 'Filter' });

    await filterBtn.waitFor({ state: 'visible' });
    await filterBtn.click();

    // Wait until the filter popup is visible
    await expect(page.locator("input[placeholder='Policy Number']")).toBeVisible();

    // Click Policy Number field
    await page.locator("input[placeholder='Policy Number']").click();

    // Enter Policy Number (from Excel)
    await page.locator("input[placeholder='Policy Number']").fill(policyNo);

    // Click Apply Filter
    await page.locator('button.search-button').click();

    // Wait for the filtered policy row
    const policyRow = page.locator('tr', {
      has: page.getByText(policyNo),
    });

    await expect(policyRow).toBeVisible();

    // Click Process button in that row only
    await policyRow.getByRole('button', { name: 'Process' }).click();

    // Verify navigation
    await expect(page).toHaveURL(/process-renewal/);

    console.log('Renewal screen is navigated successfully.');

    // Wait for popup
    await expect(page.getByRole('dialog')).toBeVisible();

    // Click OK button
    await page.getByRole('button', { name: /^OK$/i }).click();

    // Wait for popup to disappear
    await expect(page.getByRole('dialog')).toBeHidden();

    console.log('Information popup closed successfully.');

    const validateButton = page.getByRole('button', { name: 'Validate' });

    await expect(validateButton).toBeVisible();
    await expect(validateButton).toBeEnabled();

    await validateButton.click();

    // Wait for spinner to disappear
    await page
      .locator('#spinner')
      .waitFor({ state: 'hidden', timeout: 60000 })
      .catch(() => { });

    const nextButton = page.getByRole('button', { name: /^Next$/ });

    await nextButton.scrollIntoViewIfNeeded();
    await expect(nextButton).toBeEnabled();

    await nextButton.click();
    console.log('Next clicked.');

    // Click Process Renewal dropdown
    const processRenewalBtn = page.getByRole('button', { name: /Process Renewal/i });

    await processRenewalBtn.scrollIntoViewIfNeeded();
    await expect(processRenewalBtn).toBeVisible();
    await expect(processRenewalBtn).toBeEnabled();

    await processRenewalBtn.click();

    // Wait for menu to appear
    await expect(page.getByRole('menu')).toBeVisible();

    // Click Approve
    await page.getByRole('menuitem', { name: /^Approve$/ }).click();

    console.log('Approve option selected successfully.');

    // Wait for confirmation dialog
    const confirmDialog = page.locator('mat-dialog-container', {
      hasText: 'Are you sure want to process renewal',
    });

    await expect(confirmDialog).toBeVisible();

    await confirmDialog.getByRole('button', { name: /^Ok$/i }).click();

    console.log('Renewal quotation is generated successfully.');

    // Wait for Process Renewal popup
    await page.waitForSelector('mat-dialog-container', { state: 'visible' });

    const okButton = page.locator(
      'mat-dialog-container:last-of-type button.mat-flat-button'
    );
    // ---- Take PASS screenshot + update Excel right here ----

    await expect(okButton).toBeVisible();
    await expect(okButton).toBeEnabled();
    await saveRenewalScreenshot(page, policyNo, 'Pass');
    await okButton.click();

    console.log('Renewal quotation is generated successfully.');


    writeRenewalResult(rowNumber, policyNo, 'Pass');

    console.log('Renewal quotation is generated successfully.');

    // Continue Quality Check + Issue Receipt
    await processQualityCheck(page, policyNo);

    console.log(`Renewal Policy ${policyNo} is issued successfully.`);

    // Continue with next steps...
  } catch (error) {
    // ---- Take FAIL screenshot + update Excel, then rethrow ----
    await saveRenewalScreenshot(page, policyNo, 'Fail');
    writeRenewalResult(rowNumber, policyNo, 'Fail');
    throw error;
  }
});