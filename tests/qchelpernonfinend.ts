import { Page, expect } from "@playwright/test";
import { savePassScreenshot } from "./screenshothelper";

async function waitForSpinnerGone(page: Page) {
    const spinner = page.locator('ng-http-loader .loader, ng-http-loader .spinner, .custom-loader-overlay .loader');
    try {
        await spinner.first().waitFor({ state: 'hidden', timeout: 15000 });
    } catch {
        // no spinner appeared — that's fine
    }
}

/** Waits for any generic dot/ellipsis-style loading indicator to disappear (covers non-ng-http-loader spinners). */
async function waitForAnyLoaderGone(page: Page) {
    const loaders = page.locator(
        '.loading, .loader, [class*="loading"], [class*="spinner"], mat-progress-spinner, mat-progress-bar'
    );
    try {
        const count = await loaders.count();
        if (count > 0) {
            await loaders.first().waitFor({ state: 'hidden', timeout: 20000 });
        }
    } catch {
        // no matching loader found or it never appeared — fine
    }
    // Also give the network a moment to settle after the loader disappears
    try {
        await page.waitForLoadState('networkidle', { timeout: 10000 });
    } catch {
        // ignore if networkidle isn't reached in time
    }
}

/**
 * Clicks "Get Details" and checks whether the policy row actually appeared.
 * Returns true if at least one result row is present, false if "No Data Found".
 */
async function searchAndCheckResults(page: Page, policyNo: string): Promise<boolean> {
    await page.getByRole('button', { name: 'Get Details' }).click();
    await waitForSpinnerGone(page);
    await waitForAnyLoaderGone(page);

    const noDataFound = page.getByText('No Data Found', { exact: true });
    const resultCheckbox = page.locator("(//mat-checkbox)[1]");

    // Race the two possible outcomes instead of guessing a fixed timeout
    try {
        await Promise.race([
            noDataFound.waitFor({ state: 'visible', timeout: 8000 }),
            resultCheckbox.waitFor({ state: 'visible', timeout: 8000 }),
        ]);
    } catch {
        // neither appeared within the window — treat as "not found yet" and let the caller retry
        return false;
    }

    return (await resultCheckbox.count()) > 0 && (await noDataFound.count()) === 0;
}

export async function processQualityCheck(page: Page, policyNo: string) {
    console.log(`Starting Quality Check for Policy : ${policyNo}`);

    // ---- Navigate to Quality Check screen ----
    await page.getByRole('combobox', { name: 'Search', exact: true }).click();
    await page.getByRole('combobox', { name: 'Search', exact: true }).fill('quality');
    await page.getByRole('combobox', { name: 'Search', exact: true }).press('Enter');
    await waitForSpinnerGone(page);
    await waitForAnyLoaderGone(page);

    // ---- Set search criteria to Policy No. ----
    await page.locator('app-dynamic-dropdown').locator('mat-select').click();
    await page.locator("//span[@class='mat-option-text'][normalize-space()='Policy No.']").click();
    await page.getByRole('textbox', { name: 'Search Text' }).click();
    await page.getByRole('textbox', { name: 'Search Text' }).fill(policyNo);

    // ---- Search with retry: the newly-approved endorsement can take a few seconds
    //      to propagate into the Quality Check queue, so don't fail on the first empty result. ----
    const MAX_ATTEMPTS = 5;
    const RETRY_DELAY_MS = 4000;
    let found = false;

    for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
        console.log(`Quality Check search attempt ${attempt}/${MAX_ATTEMPTS} for ${policyNo}`);
        found = await searchAndCheckResults(page, policyNo);
        if (found) break;

        if (attempt < MAX_ATTEMPTS) {
            console.log(`Policy ${policyNo} not yet visible in Quality Check, retrying in ${RETRY_DELAY_MS}ms...`);
            await page.waitForTimeout(RETRY_DELAY_MS);
            // Re-fill the search text in case the reset/reload cleared it
            await page.getByRole('textbox', { name: 'Search Text' }).click();
            await page.getByRole('textbox', { name: 'Search Text' }).fill(policyNo);
        }
    }

    if (!found) {
        await page.screenshot({ path: `debug-qc-no-data-found-${policyNo}.png`, fullPage: true });
        throw new Error(
            `Quality Check: Policy ${policyNo} was not found after ${MAX_ATTEMPTS} search attempts.`
        );
    }

    // ---- Select the record and Approve ----
    await page.locator("(//mat-checkbox)[1]").click();
    await page.getByRole('button', { name: 'Approve' }).click();

    // ---- "Are you sure want to Approve?" confirmation popup ----
    const areYouSureDialog = page.locator('mat-dialog-container').filter({ hasText: 'Are you sure want to Approve' });
    await areYouSureDialog.waitFor({ state: 'visible', timeout: 15000 });

    const areYouSureOkBtn = areYouSureDialog.getByRole('button', { name: 'Ok', exact: true });
    await areYouSureOkBtn.waitFor({ state: 'visible', timeout: 10000 });
    await expect(areYouSureOkBtn).toBeEnabled({ timeout: 5000 });
    await areYouSureOkBtn.click();

    await areYouSureDialog.waitFor({ state: 'hidden', timeout: 10000 });
    await waitForSpinnerGone(page);

    console.log("Quality Check approval confirmed.");

    // ---- "Approve Quality Check" details popup (Process Policy / Close) ----
    const qualityCheckDialog = page.locator('mat-dialog-container').filter({ hasText: 'Approve Quality Check' });
    await qualityCheckDialog.waitFor({ state: 'visible', timeout: 15000 });

    const processPolicyBtn = qualityCheckDialog.getByRole('button', { name: 'Process Policy', exact: true });
    await processPolicyBtn.waitFor({ state: 'visible', timeout: 10000 });
    await expect(processPolicyBtn).toBeEnabled({ timeout: 5000 });
    await processPolicyBtn.click();

    await qualityCheckDialog.waitFor({ state: 'hidden', timeout: 10000 });

    // ---- Let processing fully settle before the result popup shows up ----
    await waitForSpinnerGone(page);
    await waitForAnyLoaderGone(page);

    // ---- "Process Policy" result popup (Status: Inforce/Policy Issued, single Ok button) ----
    const processPolicyResultDialog = page.locator('mat-dialog-container').filter({ hasText: 'Process Policy' });
    await processPolicyResultDialog.waitFor({ state: 'visible', timeout: 20000 });

    // Small settle buffer so any fade/animation completes before the screenshot is taken
    await page.waitForTimeout(500);

    // ---- THE screenshot: captured right now, while this result dialog is still on screen ----
    // (this is the only screenshot for this stage — must happen before we click its Ok button)
    await savePassScreenshot(page, `QualityCheckFinal_${policyNo}`);

    const finalOkBtn = processPolicyResultDialog.getByRole('button', { name: 'Ok', exact: true });
    await finalOkBtn.waitFor({ state: 'visible', timeout: 10000 });
    await expect(finalOkBtn).toBeEnabled({ timeout: 5000 });
    await finalOkBtn.click();

    await processPolicyResultDialog.waitFor({ state: 'hidden', timeout: 10000 });
    await waitForSpinnerGone(page);
    await waitForAnyLoaderGone(page);

    console.log("Quality Check approved — Process Policy completed and confirmed.");
}