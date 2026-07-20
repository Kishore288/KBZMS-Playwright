import { Page, expect } from "@playwright/test";

export async function processQualityCheck(
    page: Page,
    policyNo: string
) {

    console.log(`Starting Quality Check for Policy : ${policyNo}`);

    // Paste your complete Quality Check + Issue Receipt code here
    await page.getByRole('combobox', { name: 'Search', exact: true }).click();
    await page.getByRole('combobox', { name: 'Search', exact: true }).fill('quality');
    await page.getByRole('combobox', { name: 'Search', exact: true }).press('Enter');
    await page.locator('app-dynamic-dropdown').locator('mat-select').click();
    await page.locator("//span[@class='mat-option-text'][normalize-space()='Policy No.']").click();
    await page.getByRole('textbox', { name: 'Search Text' }).click();
    await page.getByRole('textbox', { name: 'Search Text' }).fill(policyNo);
    await page.getByRole('button', { name: 'Get Details' }).click();
    await page.locator("(//mat-checkbox)[1]").click();
    await page.getByRole('button', { name: 'Approve' }).click();
    await page.getByRole('button', { name: 'Ok' }).click();
    await page.getByRole('button', { name: 'Close' }).click();
    await page.getByRole('textbox', { name: 'Search Text' }).dblclick();
    await page.getByRole('textbox', { name: 'Search Text' }).press('ControlOrMeta+c');
    //Search issue receipt
    await page.getByRole('textbox', { name: 'Search Text' }).press('ControlOrMeta+c');
    await page.getByRole('combobox', { name: 'Search', exact: true }).click();
    await page.getByRole('combobox', { name: 'Search', exact: true }).fill('issue');
    await page.getByRole('combobox', { name: 'Search', exact: true }).press('Enter');
    await page.getByRole('button', { name: 'Filter' }).click();
    await page.getByRole('textbox', { name: 'Policy Number' }).click();
    await page.getByRole('textbox', { name: 'Policy Number' }).click();
    await page.getByRole('textbox', { name: 'Policy Number' }).fill(policyNo);
    await page.getByRole('button', { name: 'Apply Filter' }).click();
    await page.waitForTimeout(1000);
    const locator = page.locator("//td[contains(@class,'cdk-column-amount')]");
    const amounts = await locator.allTextContents();
    const receiptAmount = amounts.find(a => a.trim() !== '');

    if (!receiptAmount) {
        throw new Error("Receipt amount not found.");
    }
    console.log('Receipt Amount:', receiptAmount);
    const policyLink = page.getByRole('link', { name: policyNo });

    await expect(policyLink).toBeVisible({ timeout: 30000 });
    await policyLink.click();
    await page.getByRole('button', { name: ' Add Instrument Details' }).click();
    await page.getByRole('combobox', { name: 'Instrument' }).click();
    await page.locator('span').filter({ hasText: 'Cash' }).first().click();
    await page.getByRole('textbox', { name: 'Instrument Amount' }).click();
    const amount = receiptAmount.replaceAll(',', '');
    const amountField = page.getByRole('textbox', {
        name: 'Instrument Amount'
    });

    await amountField.fill(amount);
    await page.getByRole('button', { name: 'Save' }).click();
    await page.waitForTimeout(1000);
    await page.locator("//mat-tab-body[contains(@class,'mat-tab-body-active')]//button[.//span[contains(.,'Check All')]]").click();
    await page.getByRole('button', { name: 'Issue' }).click();
    await page.getByRole('button', { name: 'Process Policy' }).click();
    await page.getByRole('button', { name: 'Ok' }).click();
    await page.getByRole('button', { name: 'Ok' }).click();
}

