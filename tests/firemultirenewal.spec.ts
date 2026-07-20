import { test, expect, Page, Locator } from '@playwright/test';
import { processQualityCheck } from './qualitycheckhelper';
import {
 readIndividualRenewalLoginCredentials as readLoginCredentials,
  getNextFireMultiRenewalRow,
  writeFireMultiRenewalResult,
} from './excelhelper';
import { saveRenewalScreenshot } from './screenshothelper';

/**
 * Scrolls to and clicks a button reliably. scrollIntoViewIfNeeded() alone
 * doesn't always reach buttons on this page (custom scroll container /
 * sticky footer), so this falls back to manual mouse-wheel scrolling
 * until the element is actually visible before clicking.
 */
async function scrollToAndClick(page: Page, locator: Locator, description: string): Promise<void> {
  await locator.waitFor({ state: 'attached', timeout: 15000 });

  await locator.scrollIntoViewIfNeeded().catch(() => { });
  await page.waitForTimeout(300);

  let visible = await locator.isVisible().catch(() => false);

  for (let i = 0; i < 15 && !visible; i++) {
    await page.mouse.wheel(0, 400);
    await page.waitForTimeout(200);
    await locator.scrollIntoViewIfNeeded().catch(() => { });
    visible = await locator.isVisible().catch(() => false);
  }

  await expect(locator).toBeVisible({ timeout: 10000 });
  await expect(locator).toBeEnabled({ timeout: 10000 });
  await locator.click();
  console.log(`${description} clicked.`);
}

test('Fire Multi Risk Renewal Process', async ({ page }) => {
  test.setTimeout(120000);

  // Read login creds + next unprocessed Policy No from the
  // "Fire Multi Risk - Renewal" section (column V) of the Excel sheet
  const { url, username, password } = readLoginCredentials();
  const { rowNumber, policyNo } = getNextFireMultiRenewalRow();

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
    // NOTE: same radio button ID as the motor individual renewal flow.
    // If Fire Multi Risk requires a different filter option on this
    // screen, update this locator accordingly.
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

    // Enter Policy Number (from Excel column V)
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

    // Verify navigation. Matches "processrenewal", "process-renewal",
    // "renewal-process", or "motor-renewal" — the exact slug has varied
    // across renewal flows/environments.
    await expect(page).toHaveURL(/renewal.*process|process.*renewal|motor-renewal/i, { timeout: 15000 });

    console.log('Renewal screen is navigated successfully.');

    // Information popup (optional). Unlike some other renewal flows,
    // Fire Multi Risk can land directly on the location/table screen
    // with no dialog at all — so check for it instead of requiring it.
    const infoDialog = page.getByRole('dialog');
    const infoDialogVisible = await infoDialog.isVisible({ timeout: 5000 }).catch(() => false);

    if (infoDialogVisible) {
      await page.getByRole('button', { name: /^OK$/i }).click();
      await expect(infoDialog).toBeHidden();
      console.log('Information popup closed successfully.');
    } else {
      console.log('No information popup appeared — proceeding directly.');
    }

    // Validate step skipped, same as motor individual renewal — just
    // wait for any spinner to clear, then go straight to Next.
    await page
      .locator('#spinner')
      .waitFor({ state: 'hidden', timeout: 60000 })
      .catch(() => { });

    const nextButton = page.getByRole('button', { name: /^Next$/ });
    await scrollToAndClick(page, nextButton, 'Next');

    // Click Process Renewal dropdown
    const processRenewalBtn = page.getByRole('button', { name: /Process Renewal/i });
    await scrollToAndClick(page, processRenewalBtn, 'Process Renewal dropdown');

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

    await writeFireMultiRenewalResult(rowNumber, policyNo, 'Pass');

    console.log('Renewal quotation is generated successfully.');

    // Continue Quality Check + Issue Receipt
    await processQualityCheck(page, policyNo);

    console.log(`Renewal Policy ${policyNo} is issued successfully.`);

    // Continue with next steps...
  } catch (error) {
    // ---- Take FAIL screenshot + update Excel, then rethrow ----
    await saveRenewalScreenshot(page, policyNo, 'Fail');
    await writeFireMultiRenewalResult(rowNumber, policyNo, 'Fail');
    throw error;
  }
});