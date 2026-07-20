import { test, expect, Page, Locator } from '@playwright/test';
import { processQualityCheck } from './qchelpernonfinend';
import { readCancellationLoginAndPolicyData as readLoginAndPolicyData, writeCancellationResult } from './excelhelper';
import { savePassScreenshot, saveFailScreenshot } from './screenshothelper';

// ---------------- Reusable helpers ----------------

async function waitForSpinnerGone(page: Page) {
    const spinner = page.locator('ng-http-loader .loader, ng-http-loader .spinner, .custom-loader-overlay .loader');
    try {
        await spinner.first().waitFor({ state: 'hidden', timeout: 15000 });
    } catch {
        // no spinner appeared — that's fine
    }
}

/**
 * Waits until the dialog's text content has fully settled (no longer changing between
 * polls) AND doesn't contain a "loading dots" artifact next to Endorsement Count.
 * The "Endorsement Successful" dialog renders its container first and fills in the
 * Endorsement Count value a moment later, so waiting for visibility alone isn't enough.
 */
async function waitForDialogContentSettled(dialog: Locator, page: Page, timeoutMs = 6000) {
    const deadline = Date.now() + timeoutMs;
    let lastText = '';
    while (Date.now() < deadline) {
        const text = (await dialog.textContent())?.replace(/\s+/g, ' ').trim() ?? '';
        const hasLoadingArtifact = /Endorsement Count\s*:?\s*[^\d]{0,3}(\.\s*\.|•|●)/.test(text);
        if (text.length > 0 && text === lastText && !hasLoadingArtifact) {
            return;
        }
        lastText = text;
        await page.waitForTimeout(300);
    }
}

// ---------------- Test ----------------

let currentPolicyNo = '';
let currentRow = 0;

test.afterEach(async ({ page }, testInfo) => {
    const status: 'Pass' | 'Fail' = testInfo.status === 'passed' ? 'Pass' : 'Fail';
    const label = currentPolicyNo
        ? `PolicyCancellation_${currentPolicyNo}`
        : `PolicyCancellation_${testInfo.title}`;

    // ---- Screenshot ----
    // On Pass, the two meaningful screenshots (Endorsement Successful dialog and the
    // Quality Check "Process Policy" result dialog) are already captured inline at the
    // right moments. A screenshot here would just be a blank/reset screen, so skip it.
    if (status === 'Fail') {
        await saveFailScreenshot(page, label);
    }

    // ---- Excel result (written back to the SAME row the policy came from) ----
    if (currentPolicyNo && currentRow) {
        writeCancellationResult(currentRow, currentPolicyNo, status);
    }
});

test('Policy Cancellation Endorsement', async ({ page }) => {
    test.setTimeout(120_000); // room for cancellation + Quality Check in one run

    const { loginUrl, username, password, policyNo, row } = readLoginAndPolicyData();
    currentPolicyNo = policyNo; // so afterEach can log the result/screenshot even if the test later fails
    currentRow = row;

    console.log(`Processing policy ${policyNo} from row ${row}`);

    // ---- Login ----
    await page.goto(loginUrl);
    await page.getByRole('textbox', { name: 'Username' }).click();
    await page.getByRole('textbox', { name: 'Username' }).fill(username);
    await page.getByRole('textbox', { name: 'Password' }).click();
    await page.getByRole('textbox', { name: 'Password' }).fill(password);
    await page.getByRole('button', { name: 'Sign In' }).click();

    // ---- Navigate to Endorsement via the global Menu Search ----
    const menuSearch = page.getByPlaceholder('Menu Search');
    await menuSearch.click();
    await menuSearch.fill('Endorsement');

    const endorsementOption = page.getByRole('option', { name: 'Transaction > Endorsement', exact: true });
    await endorsementOption.waitFor({ state: 'visible', timeout: 10000 });
    await endorsementOption.click();

    // ---- Search policy ----
    const policyNoBox = page.getByRole('textbox', { name: 'Policy No.' });
    await policyNoBox.click();
    await policyNoBox.fill(policyNo);
    await page.locator('form').getByRole('button').click();
    await waitForSpinnerGone(page);

    const category = page.getByRole('combobox', { name: 'Endorsement Category' });
    await category.waitFor({ state: 'visible', timeout: 15000 });

    // ---------------- Endorsement Category ----------------
    await page.getByRole("combobox", { name: "Endorsement Category" }).click();
    await page.locator("//mat-option[@role='option' and contains(., 'Policy Cancellation')]").click();

    // ---------------- Endorsement Type ----------------
    await page.getByRole("combobox", { name: "Endorsement Type" }).click();
    await page.locator("//mat-option[@role='option' and contains(., 'Policy Cancellation')]").click();

    const nextBtn = page.getByRole("button", { name: "Next" });
    await expect(nextBtn).toBeEnabled({ timeout: 15000 });
    await nextBtn.click();

    // ---- Cancellation By ----
    await page.locator(
        "//mat-label[normalize-space()='Cancellation By']/ancestor::mat-form-field//mat-select"
    ).click();
    await page.locator("//mat-option//span[normalize-space()='INS - Insurer']").click();
    console.log("Cancellation By selected successfully.");

    // ---- Cancellation Basis ----
    await page.locator('//mat-label[normalize-space()="Cancellation Basis"]/ancestor::mat-form-field//mat-select').click();
    await page.locator('//mat-option[normalize-space()="Inception Cancel"]').waitFor({ state: "visible", timeout: 10000 });
    await page.locator('//mat-option[normalize-space()="Inception Cancel"]').click();

    // Cancellation Eff. Date auto-populates (read-only) right after Basis is chosen.
    const cancellationEffDate = page.getByLabel('Cancellation Eff. Date');
    await expect(cancellationEffDate).not.toHaveValue('', { timeout: 15000 });

    // ---- Next ----
    await page.getByRole('button', { name: 'Next' }).click();
    await waitForSpinnerGone(page);
    await page.waitForTimeout(5000);

    console.log('Policy Cancellation flow completed successfully.');

    // ---- Process Endorsement ----
    await page.getByRole("button", { name: "Process Endorsement" }).click();
    await page.waitForSelector("button[role='menuitem']");
    await page.getByRole("menuitem", { name: "Approve" }).click();

    // ---- Confirmation dialog: "Are you sure you need to approve?" ----
    const confirmDialog = page.locator('mat-dialog-container').filter({ hasText: 'Are you sure you need to approve' });
    await confirmDialog.waitFor({ state: 'visible', timeout: 15000 });

    const confirmOkBtn = confirmDialog.getByRole('button', { name: 'Ok', exact: true });
    await confirmOkBtn.waitFor({ state: 'visible', timeout: 10000 });
    await expect(confirmOkBtn).toBeEnabled({ timeout: 5000 });
    await confirmOkBtn.click();

    await confirmDialog.waitFor({ state: 'hidden', timeout: 10000 });
    await waitForSpinnerGone(page);

    console.log("Approval confirmed successfully.");

    // ---- "Endorsement Successful" popup ----
    const successDialog = page.locator('mat-dialog-container').filter({ hasText: /Endorsement Successful|Successful/i });
    await successDialog.waitFor({ state: 'visible', timeout: 10000 });

    // Wait for the dialog's fields (Endorsement Count etc.) to actually finish loading —
    // the dialog container appears before the count value renders, so waiting for
    // visibility alone captures it mid-load (loading dots instead of the real number).
    await waitForDialogContentSettled(successDialog, page);

    // ---- THE screenshot: captured now, with the dialog fully loaded, before its OK is clicked ----
    await savePassScreenshot(page, `PolicyCancellation_${policyNo}`);

    await successDialog.getByRole('button', { name: 'OK', exact: true }).click();

    console.log("Endorsement Successful popup closed.");

    // ---------------- Hand off to Quality Check ----------------
    await processQualityCheck(page, policyNo);
});