import { test, expect, Page, Locator } from '@playwright/test';
import * as fs from 'fs';
import * as path from 'path';
import { processQualityCheck } from './qchelpernonfinend';
import { readLoginAndPolicyData, writeAlterationResult } from './excelhelper';
import { savePassScreenshot, saveFailScreenshot } from './screenshothelper';

// ---------------- Types & date helpers ----------------

interface SimpleDate {
    day: number;
    month: number; // 1-12
    year: number;
}

/** Parses a "DD-MM-YYYY" string (as shown on the Policy Inception Date field) into parts. */
function parseDdMmYyyy(dateStr: string): SimpleDate {
    const [day, month, year] = dateStr.trim().split('-').map(Number);
    return { day, month, year };
}

/** Reads the currently visible month/year from the open Material calendar via a day cell's aria-label. */
async function getVisibleMonthYear(page: Page): Promise<{ month: number; year: number } | null> {
    const monthNamesFull = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ];
    const sampleCell = page.locator('.mat-calendar-body-cell[aria-label]').first();
    if ((await sampleCell.count()) === 0) return null;

    const label = await sampleCell.getAttribute('aria-label'); // e.g. "July 1, 2026"
    if (!label) return null;

    const match = label.match(/^([A-Za-z]+)\s+\d+,\s+(\d{4})$/);
    if (!match) return null;

    const monthIdx = monthNamesFull.indexOf(match[1]);
    if (monthIdx === -1) return null;

    return { month: monthIdx + 1, year: Number(match[2]) };
}

/**
 * Opens an Angular Material datepicker via its toggle button, navigates to the
 * correct month/year if needed, and clicks the target day (matched via aria-label,
 * which is reliable regardless of the header's display format).
 */
async function selectDateInPicker(page: Page, toggleButton: Locator, target: SimpleDate) {
    await toggleButton.click();

    const monthNamesFull = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ];
    const targetAriaLabel = `${monthNamesFull[target.month - 1]} ${target.day}, ${target.year}`;
    const dayButton = page.locator(`button.mat-calendar-body-cell[aria-label="${targetAriaLabel}"]`);

    await page.waitForSelector('.mat-calendar-body-cell[aria-label]', { timeout: 5000 });

    for (let attempts = 0; attempts < 24; attempts++) {
        const visible = await getVisibleMonthYear(page);
        if (!visible) break;

        const currentValue = visible.year * 12 + (visible.month - 1);
        const targetValue = target.year * 12 + (target.month - 1);
        if (currentValue === targetValue) break;

        if (targetValue > currentValue) {
            await page.locator('.mat-calendar-next-button').click();
        } else {
            await page.locator('.mat-calendar-previous-button').click();
        }
        await page.waitForTimeout(200);
    }

    await dayButton.first().waitFor({ state: 'visible', timeout: 5000 });
    await dayButton.first().click();
}

// ---------------- Reusable helpers ----------------

async function waitForSpinnerGone(page: Page) {
    const spinner = page.locator('ng-http-loader .loader, ng-http-loader .spinner, .custom-loader-overlay .loader');
    try {
        await spinner.first().waitFor({ state: 'hidden', timeout: 15000 });
    } catch {
        // no spinner appeared — that's fine
    }
}

/** Generates a random 5-digit Chassis No, e.g. "CH48213". */
function generateRandomChassisNo(): string {
    const randomDigits = Math.floor(10000 + Math.random() * 90000); // 5-digit number, 10000–99999
    return `CH${randomDigits}`;
}

/** Generates a random Engine No in the format ENGI<unique 4-digit number>, e.g. "ENGI8658". */
function generateRandomEngineNo(): string {
    const randomDigits = Math.floor(1000 + Math.random() * 9000); // 4-digit number, 1000–9999
    return `ENGI${randomDigits}`;
}

// ---------------- Failure screenshot helper ----------------

const FAILED_SCREENSHOT_DIR = '\\\\10.100.1.27\\kurnia\\QE\\Kishore S\\Playwright_KBZ\\Failed Screenshot';

function ensureFailedScreenshotDirExists() {
    try {
        if (!fs.existsSync(FAILED_SCREENSHOT_DIR)) {
            fs.mkdirSync(FAILED_SCREENSHOT_DIR, { recursive: true });
        }
    } catch (err) {
        console.log(`Could not create/access Failed Screenshot directory: ${(err as Error).message}`);
    }
}

function sanitizeForFilename(value: string): string {
    return value.replace(/[\\/:*?"<>|]/g, '_').trim();
}

/**
 * Highlights the failing element (red outline) where possible, then captures a
 * full-page screenshot and saves it to the shared "Failed Screenshot" folder.
 * Never throws — a screenshot failure should not mask the original test failure.
 */
async function captureFailureScreenshot(page: Page, stepLabel: string, locator?: Locator) {
    try {
        ensureFailedScreenshotDirExists();

        if (locator) {
            try {
                await locator.evaluate((el) => {
                    (el as HTMLElement).style.outline = '4px solid red';
                    (el as HTMLElement).style.boxShadow = '0 0 12px 4px red';
                    (el as HTMLElement).scrollIntoView({ block: 'center', inline: 'center' });
                });
            } catch {
                // element may already be detached/gone — fall back to a plain full-page screenshot
            }
        }

        const timestamp = new Date().toISOString().replace(/[:.]/g, '-');
        const policySuffix = currentPolicyNo ? `_${currentPolicyNo}` : '';
        const fileName = `FAILED_${sanitizeForFilename(stepLabel)}${policySuffix}_${timestamp}.png`;
        const filePath = path.join(FAILED_SCREENSHOT_DIR, fileName);

        await page.screenshot({ path: filePath, fullPage: true });
        console.log(`Failure screenshot saved: ${filePath}`);
    } catch (err) {
        console.log(`Failed to capture/save failure screenshot for "${stepLabel}": ${(err as Error).message}`);
    }
}

/**
 * Runs a step; on failure, highlights the given locator (if any), saves a
 * screenshot to the Failed Screenshot share, then rethrows so the test still fails.
 */
async function runStep<T>(page: Page, stepLabel: string, action: () => Promise<T>, locator?: Locator): Promise<T> {
    try {
        return await action();
    } catch (err) {
        console.log(`Step failed: ${stepLabel} — ${(err as Error).message}`);
        await captureFailureScreenshot(page, stepLabel, locator);
        throw err;
    }
}

// ---------------- Test ----------------

let currentPolicyNo = '';
let currentRow = 0;

test.afterEach(async ({ page }, testInfo) => {
    const status: 'Pass' | 'Fail' = testInfo.status === 'passed' ? 'Pass' : 'Fail';
    const label = currentPolicyNo
        ? `QualityCheckFinal_${currentPolicyNo}`
        : `QualityCheckFinal_${testInfo.title}`;

    if (status === 'Pass') {
        await savePassScreenshot(page, label);
    } else {
        await saveFailScreenshot(page, label);
        // Belt-and-braces: also drop a copy (no highlight, since the failing
        // locator isn't available here) into the shared Failed Screenshot folder.
        await captureFailureScreenshot(page, `afterEach_${testInfo.title}`);
    }

    if (currentPolicyNo && currentRow) {
        await writeAlterationResult(currentRow, currentPolicyNo, status);
    }
});

test("Alteration Endorsement - Chassis/Engine No", async ({ page }) => {
    test.setTimeout(120_000); // room for the endorsement flow + Quality Check

    const { loginUrl, username, password, policyNo, row, fieldType } = await readLoginAndPolicyData();
    currentPolicyNo = policyNo;
    currentRow = row;

    console.log(`Processing policy ${policyNo} from row ${row} — field type: ${fieldType}`);

    // ---- Login ----
    await page.goto(loginUrl);
    await runStep(page, 'Login_Username', () => page.getByRole("textbox", { name: "Username" }).click());
    await page.getByRole("textbox", { name: "Username" }).fill(username);
    await page.getByRole("textbox", { name: "Password" }).click();
    await page.getByRole("textbox", { name: "Password" }).fill(password);
    await runStep(
        page,
        'Login_SignIn',
        () => page.getByRole("button", { name: "Sign In" }).click(),
        page.getByRole("button", { name: "Sign In" })
    );

    // ---- Navigate to Endorsement ----
    await page.getByRole("combobox", { name: "Search", exact: true }).click();
    await page.getByRole("combobox", { name: "Search", exact: true }).fill("End");
    await runStep(
        page,
        'Navigate_TransactionEndorsement',
        () => page.getByText("Transaction > Endorsement", { exact: true }).click(),
        page.getByText("Transaction > Endorsement", { exact: true })
    );

    // ---- Search policy ----
    await page.getByRole("textbox", { name: "Policy No." }).click();
    await page.getByRole("textbox", { name: "Policy No." }).fill(policyNo);
    await runStep(
        page,
        'SearchPolicy_SubmitButton',
        () => page.locator("form").getByRole("button").click(),
        page.locator("form").getByRole("button")
    );
    await waitForSpinnerGone(page);

    // ---- Capture Policy Inception Date (needed later for Endt. Effective Date) ----
    const policyInceptionDateLocator = page.locator(
        "//span[@class='custom-label' and normalize-space()='Policy Inception Date']/following-sibling::span[@class='padding-left']"
    );
    await runStep(
        page,
        'PolicyInceptionDate_NotVisible',
        () => policyInceptionDateLocator.waitFor({ state: 'visible', timeout: 10000 }),
        policyInceptionDateLocator
    );
    const policyInceptionDateText = (await policyInceptionDateLocator.textContent())?.trim();

    if (!policyInceptionDateText) {
        await captureFailureScreenshot(page, 'PolicyInceptionDate_Empty');
        throw new Error('Could not read Policy Inception Date from the policy details screen.');
    }
    console.log(`Policy Inception Date captured: ${policyInceptionDateText}`);

    const policyInceptionDate = parseDdMmYyyy(policyInceptionDateText);

    // ---------------- Endorsement Category ----------------
    await page.getByRole("combobox", { name: "Endorsement Category" }).click();
    await runStep(
        page,
        'EndorsementCategory_PolicyRiskDetails',
        () => page.locator("//mat-option[.//span[contains(normalize-space(.), 'Policy Risk Details')]]").click(),
        page.locator("//mat-option[.//span[contains(normalize-space(.), 'Policy Risk Details')]]")
    );

    // ---------------- Endorsement Type (driven by AE3: Chassis No / Engine No) ----------------
    await page.getByRole("combobox", { name: "Endorsement Type" }).click();

    if (fieldType === 'Chassis No') {
        const chassisOption = page.locator("//mat-option[@role='option' and contains(., 'Chassis No.')]");
        await runStep(page, 'EndorsementType_ChassisNoOption', () => chassisOption.click(), chassisOption);
    } else {
        const engineOption = page.locator("//mat-option[@role='option' and contains(., 'Engine No.')]");
        await runStep(page, 'EndorsementType_EngineNoOption', () => engineOption.click(), engineOption);
    }

    await runStep(
        page,
        'EndorsementTypeStep_NextButton',
        () => page.getByRole("button", { name: "Next" }).click(),
        page.getByRole("button", { name: "Next" })
    );

    // ---- Endt. Effective Date (set dynamically to match Policy Inception Date) ----
    const endtEffectiveDateField = page.locator('mat-form-field').filter({ hasText: 'Endt. Effective Date' });
    const endtEffectiveDateToggle = endtEffectiveDateField.getByRole('button', { name: 'Open calendar' });

    await runStep(
        page,
        'EndtEffectiveDate_ToggleNotVisible',
        () => endtEffectiveDateToggle.waitFor({ state: 'visible', timeout: 10000 }),
        endtEffectiveDateToggle
    );
    await runStep(
        page,
        'EndtEffectiveDate_SelectDateInPicker',
        () => selectDateInPicker(page, endtEffectiveDateToggle, policyInceptionDate),
        endtEffectiveDateToggle
    );
    console.log(`Endt. Effective Date set to ${policyInceptionDateText}`);

    // ---- Endorsement Reason ----
    await page.getByRole("textbox", { name: "Endorsement Reason" }).click();
    await page.getByRole("textbox", { name: "Endorsement Reason" }).fill("Testing");

    // ---- Chassis No. / Engine No. (fill + verify, retry once if it didn't stick) ----
    // Field label, generator, and log tag all switch based on AE3's value.
    const targetFieldLabel = fieldType === 'Chassis No' ? 'Chassis No.' : 'Engine No.';
    const generatedValue = fieldType === 'Chassis No' ? generateRandomChassisNo() : generateRandomEngineNo();
    console.log(`Generated ${targetFieldLabel}: ${generatedValue}`);

    const targetInput = page.getByRole("textbox", { name: targetFieldLabel });
    await runStep(page, `${targetFieldLabel}_Fill`, async () => {
        await targetInput.click();
        await targetInput.fill(generatedValue);
    }, targetInput);

    let actualFieldValue = await targetInput.inputValue();
    if (actualFieldValue !== generatedValue) {
        console.log(`${targetFieldLabel} mismatch after fill (got "${actualFieldValue}"), retrying...`);
        await runStep(page, `${targetFieldLabel}_RetryFill`, async () => {
            await targetInput.fill('');
            await targetInput.pressSequentially(generatedValue, { delay: 50 });
        }, targetInput);
        actualFieldValue = await targetInput.inputValue();

        if (actualFieldValue !== generatedValue) {
            await captureFailureScreenshot(page, `${targetFieldLabel}_StillMismatchedAfterRetry`, targetInput);
        }
    }
    console.log(`${targetFieldLabel} field now contains: ${actualFieldValue}`);

    // ---- Wait for Next button to be enabled before clicking ----
    const nextButton = page.getByRole("button", { name: "Next" });
    await expect(nextButton).toBeEnabled({ timeout: 5000 });
    await runStep(page, `${targetFieldLabel}Step_NextButton`, () => nextButton.click(), nextButton);
    await waitForSpinnerGone(page);

    // ---- Process Endorsement ----
    const processEndorsementButton = page.getByRole("button", { name: " Process Endorsement " });
    await runStep(
        page,
        'ProcessEndorsement_Button',
        () => processEndorsementButton.click(),
        processEndorsementButton
    );

    const approveMenuItem = page.locator("//button[@role='menuitem' and normalize-space()='Approve']");
    await runStep(page, 'ProcessEndorsement_ApproveMenuItem', () => approveMenuItem.click(), approveMenuItem);

    // ---- "Are you sure?" confirmation dialog ----
    const processEndorsementOkButton = page.getByRole("button", { name: " Ok " });
    await runStep(
        page,
        'ProcessEndorsement_OkButton',
        () => processEndorsementOkButton.click(),
        processEndorsementOkButton
    );
    await waitForSpinnerGone(page);

    // ---- "Endorsement Successful" popup ----
    const successDialog = page.locator('mat-dialog-container').filter({ hasText: 'Endorsement Successful' }).last();
    await runStep(
        page,
        'EndorsementSuccessfulDialog_NotVisible',
        () => successDialog.waitFor({ state: 'visible', timeout: 15000 }),
        successDialog
    );

    const dialogText = (await successDialog.textContent())?.replace(/\s+/g, ' ').trim();
    console.log(`Endorsement Successful dialog contents: ${dialogText}`);

    // ---- THE screenshot: captured right now, while the dialog is still on screen ----
    // (this is the only screenshot for this stage — must happen before we click its Ok button)
    await savePassScreenshot(page, `MotorIndividualAlterationEnd_${policyNo}`);

    // Match "OK" or "Ok" case-insensitively, scoped to this specific dialog
    const okButton = successDialog.getByRole('button', { name: /^ok$/i });
    await runStep(
        page,
        'EndorsementSuccessfulDialog_OkButtonNotVisible',
        () => okButton.waitFor({ state: 'visible', timeout: 10000 }),
        okButton
    );
    await expect(okButton).toBeEnabled({ timeout: 5000 });

    // Give any closing animation from prior dialogs time to finish so nothing overlaps this button
    await page.waitForTimeout(500);

    try {
        await okButton.click({ timeout: 5000 });
    } catch (err) {
        console.log('Normal click failed, retrying with force click...');
        try {
            await okButton.click({ force: true });
        } catch (forceErr) {
            await captureFailureScreenshot(page, 'EndorsementSuccessfulDialog_OkButtonClickFailed', okButton);
            throw forceErr;
        }
    }

    await runStep(
        page,
        'EndorsementSuccessfulDialog_DidNotClose',
        () => successDialog.waitFor({ state: 'hidden', timeout: 10000 }),
        successDialog
    );
    await waitForSpinnerGone(page);

    console.log("Alteration Endorsement flow completed successfully.");

    // ---------------- Hand off to Quality Check ----------------
    await processQualityCheck(page, policyNo);
});