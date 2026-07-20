import XlsxPopulate = require('xlsx-populate');
import * as XLSX from 'xlsx';
import * as fs from 'fs';
import * as path from 'path';

/* ============================================================================
 * SHARED WORKBOOK CONFIG
 * ==========================================================================*/

export const EXCEL_DIR = '\\\\10.100.1.27\\kurnia\\QE\\Kishore S\\Playwright_KBZ';
export const EXCEL_FILENAME = 'Login URL.xlsx';
export const EXCEL_PATH = path.join(EXCEL_DIR, EXCEL_FILENAME);
export const SHEET_NAME = 'Login Creden';

const LOGIN_URL_CELL = 'E3';
const USERNAME_CELL = 'E4';
const PASSWORD_CELL = 'E5';

export interface LoginCredentials {
    loginUrl: string;
    username: string;
    password: string;
}

function assertExcelExists(excelPath: string, excelDir: string) {
    if (!fs.existsSync(excelPath)) {
        let dirListing = '(could not list directory either — check share access/permissions)';
        try {
            if (fs.existsSync(excelDir)) {
                dirListing = fs.readdirSync(excelDir).join(', ');
            }
        } catch {
            // leave default message
        }
        throw new Error(
            `Excel file not found at: ${excelPath}\n` +
            `Files actually present in ${excelDir}:\n${dirListing}\n` +
            `Check the filename matches exactly (including extension/case).`
        );
    }
}

/**
 * Retries a write operation on EBUSY (file locked, e.g. open in Excel or
 * mid-OneDrive-sync) with exponential-ish backoff. Async (non-blocking),
 * unlike a busy-wait loop.
 */
async function writeWithRetry(
    operation: () => Promise<void>,
    maxAttempts = 5,
    baseDelayMs = 3000
): Promise<void> {
    let lastError: unknown;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
        try {
            await operation();
            return;
        } catch (err) {
            lastError = err;
            const isEbusy = (err as NodeJS.ErrnoException)?.code === 'EBUSY';
            console.log(
                `Excel write attempt ${attempt}/${maxAttempts} failed` +
                `${isEbusy ? ' (file locked/EBUSY)' : ''}. Retrying in ${baseDelayMs}ms...`
            );
            if (attempt < maxAttempts) {
                await new Promise((resolve) => setTimeout(resolve, baseDelayMs));
            }
        }
    }

    throw new Error(
        `Failed to write to Excel after ${maxAttempts} attempts. ` +
        `The file may still be open — please close it and re-run. ` +
        `Last error: ${(lastError as Error)?.message ?? lastError}`
    );
}

function readCredentialsFromSheet(sheet: XlsxPopulate.Sheet): LoginCredentials {
    const loginUrl = sheet.cell(LOGIN_URL_CELL).value();
    const username = sheet.cell(USERNAME_CELL).value();
    const password = sheet.cell(PASSWORD_CELL).value();

    if (!loginUrl || !username || !password) {
        throw new Error(
            `Missing login data in Excel. loginUrl=${loginUrl}, username=${username}, password=${password}`
        );
    }

    return { loginUrl: String(loginUrl), username: String(username), password: String(password) };
}

/* ============================================================================
 * GENERIC "PENDING ROW" ENGINE
 * Used by flows that scan a source-policy column and write Policy No / Status
 * back to the same row: Alteration Endorsement, Policy Cancellation, Motor
 * Fleet Renewal, Motor Individual Renewal, Fire Multi-Risk Renewal.
 * ==========================================================================*/

export interface PendingRowFlowConfig {
    sourcePolicyCol: string;
    resultPolicyCol: string;
    resultStatusCol: string;
    startRow: number;
    extraFieldCell?: string; // e.g. a fixed dropdown value like Alteration's AE3
}

export interface PendingRowData {
    row: number;
    policyNo: string;
    extraFieldValue?: string;
}

/**
 * alterationEndorsement is copied exactly from your source and is safe
 * as-is. Policy Cancellation, Fleet Renewal, Individual Renewal, and Fire
 * Multi-Risk Renewal are NOT in this generic engine — they use your real
 * original code, kept as separate standalone blocks further down since
 * their exact function shapes differ slightly from this pattern.
 */
export type PendingRowFlow = 'alterationEndorsement';

export const PENDING_ROW_FLOWS: Record<PendingRowFlow, PendingRowFlowConfig> = {
    alterationEndorsement: {
        sourcePolicyCol: 'AB',
        resultPolicyCol: 'AC',
        resultStatusCol: 'AD',
        startRow: 3,
        extraFieldCell: 'AE3',
    },
};

/**
 * Scans the flow's source-policy column starting at startRow and returns the
 * first row that has a policy number but no result written back yet.
 */
function findNextPendingRow(
    sheet: XlsxPopulate.Sheet,
    config: PendingRowFlowConfig
): { row: number; policyNo: string } {
    let row = config.startRow;

    while (true) {
        const sourcePolicyValue = sheet.cell(`${config.sourcePolicyCol}${row}`).value();

        if (!sourcePolicyValue) {
            throw new Error(
                `No pending policy found. Reached empty cell at ${config.sourcePolicyCol}${row} ` +
                `with no unprocessed policy number above it.`
            );
        }

        const alreadyHasResult = !!sheet.cell(`${config.resultPolicyCol}${row}`).value();

        if (!alreadyHasResult) {
            return { row, policyNo: String(sourcePolicyValue) };
        }

        row++;
    }
}

async function readPendingRowFlowData(flow: PendingRowFlow): Promise<LoginCredentials & PendingRowData> {
    assertExcelExists(EXCEL_PATH, EXCEL_DIR);
    const config = PENDING_ROW_FLOWS[flow];

    const workbook = await XlsxPopulate.fromFileAsync(EXCEL_PATH);
    const sheet = workbook.sheet(SHEET_NAME);
    if (!sheet) {
        throw new Error(`Sheet "${SHEET_NAME}" not found in ${EXCEL_PATH}`);
    }

    const credentials = readCredentialsFromSheet(sheet);
    const { row, policyNo } = findNextPendingRow(sheet, config);

    const extraFieldValue = config.extraFieldCell
        ? String(sheet.cell(config.extraFieldCell).value() ?? '')
        : undefined;

    return { ...credentials, row, policyNo, extraFieldValue };
}

async function writePendingRowResult(
    flow: PendingRowFlow,
    row: number,
    policyNo: string,
    status: 'Pass' | 'Fail'
): Promise<void> {
    assertExcelExists(EXCEL_PATH, EXCEL_DIR);
    const config = PENDING_ROW_FLOWS[flow];

    await writeWithRetry(async () => {
        const workbook = await XlsxPopulate.fromFileAsync(EXCEL_PATH);
        const sheet = workbook.sheet(SHEET_NAME);
        if (!sheet) {
            throw new Error(`Sheet "${SHEET_NAME}" not found in ${EXCEL_PATH}`);
        }

        sheet.cell(`${config.resultPolicyCol}${row}`).value(policyNo);
        sheet.cell(`${config.resultStatusCol}${row}`).value(status);

        await workbook.toFileAsync(EXCEL_PATH);
    });

    console.log(
        `[${flow}] Result written: ${PENDING_ROW_FLOWS[flow].resultPolicyCol}${row}=${policyNo}, ` +
        `${PENDING_ROW_FLOWS[flow].resultStatusCol}${row}=${status}`
    );
}

/* ---------------------------------------------------------------------------
 * Alteration Endorsement — exact same public API as your original file
 * -------------------------------------------------------------------------*/

export type AlterationFieldType = 'Chassis No' | 'Engine No';

export interface LoginAndPolicyData {
    loginUrl: string;
    username: string;
    password: string;
    policyNo: string;
    row: number;
    fieldType: AlterationFieldType;
}

function normalizeFieldType(raw: unknown): AlterationFieldType {
    if (!raw) {
        throw new Error(
            `Missing dropdown value in Excel cell ${PENDING_ROW_FLOWS.alterationEndorsement.extraFieldCell} ` +
            `(expected "Chassis No" or "Engine No").`
        );
    }
    const normalized = String(raw).trim().toLowerCase();
    if (normalized.startsWith('chassis')) return 'Chassis No';
    if (normalized.startsWith('engine')) return 'Engine No';
    throw new Error(`Unrecognized value "${raw}". Expected "Chassis No" or "Engine No".`);
}

export async function readLoginAndPolicyData(): Promise<LoginAndPolicyData> {
    const data = await readPendingRowFlowData('alterationEndorsement');
    return {
        loginUrl: data.loginUrl,
        username: data.username,
        password: data.password,
        policyNo: data.policyNo,
        row: data.row,
        fieldType: normalizeFieldType(data.extraFieldValue),
    };
}

export async function writeAlterationResult(row: number, policyNo: string, status: 'Pass' | 'Fail') {
    return writePendingRowResult('alterationEndorsement', row, policyNo, status);
}

/* ---------------------------------------------------------------------------
 * Policy Cancellation (Y/Z/AA) — real original implementation, sync,
 * using the 'xlsx' package (matching your original file exactly).
 *
 * NOTE: your original exported this as `readLoginAndPolicyData`, which
 * collides with Alteration Endorsement's function of the same name once
 * merged into one file. Renamed to `readCancellationLoginAndPolicyData` —
 * `writeCancellationResult` was already unique and is unchanged. In your
 * cancellation spec, alias the import so nothing else in the file changes:
 *   import { readCancellationLoginAndPolicyData as readLoginAndPolicyData, writeCancellationResult } from './excelhelper';
 * -------------------------------------------------------------------------*/

const CANCELLATION_SOURCE_POLICY_COL = 'Y';
const CANCELLATION_RESULT_POLICY_COL = 'Z';
const CANCELLATION_RESULT_STATUS_COL = 'AA';
const CANCELLATION_START_ROW = 3;

export interface CancellationLoginAndPolicyData {
    loginUrl: string;
    username: string;
    password: string;
    policyNo: string;
    row: number;
}

/**
 * Scans column Y starting at row 3 and returns the first row that has a
 * policy number but no result in Z/AA yet.
 */
function findNextCancellationRow(sheet: XLSX.WorkSheet): { row: number; policyNo: string } {
    let row = CANCELLATION_START_ROW;

    while (true) {
        const sourcePolicyCell = sheet[`${CANCELLATION_SOURCE_POLICY_COL}${row}`]?.v;

        if (!sourcePolicyCell) {
            throw new Error(
                `No pending policy found. Reached empty cell at ${CANCELLATION_SOURCE_POLICY_COL}${row} ` +
                `with no unprocessed policy number above it.`
            );
        }

        const alreadyHasResult = !!sheet[`${CANCELLATION_RESULT_POLICY_COL}${row}`]?.v;

        if (!alreadyHasResult) {
            return { row, policyNo: String(sourcePolicyCell) };
        }

        row++;
    }
}

export function readCancellationLoginAndPolicyData(): CancellationLoginAndPolicyData {
    assertExcelExists(EXCEL_PATH, EXCEL_DIR);

    const workbook = XLSX.readFile(EXCEL_PATH);
    const sheet = workbook.Sheets[SHEET_NAME];

    const loginUrl = sheet[LOGIN_URL_CELL]?.v;
    const username = sheet[USERNAME_CELL]?.v;
    const password = sheet[PASSWORD_CELL]?.v;

    if (!loginUrl || !username || !password) {
        throw new Error(
            `Missing login data in Excel. loginUrl=${loginUrl}, username=${username}, password=${password}`
        );
    }

    const { row, policyNo } = findNextCancellationRow(sheet);

    return {
        loginUrl: String(loginUrl),
        username: String(username),
        password: String(password),
        policyNo,
        row,
    };
}

/**
 * Writes the result of a Policy Cancellation run back into the same row
 * (Z = Policy No, AA = Status).
 */
export function writeCancellationResult(row: number, policyNo: string, status: 'Pass' | 'Fail') {
    assertExcelExists(EXCEL_PATH, EXCEL_DIR);

    const workbook = XLSX.readFile(EXCEL_PATH);
    const sheet = workbook.Sheets[SHEET_NAME];

    const policyCellRef = `${CANCELLATION_RESULT_POLICY_COL}${row}`;
    const statusCellRef = `${CANCELLATION_RESULT_STATUS_COL}${row}`;

    sheet[policyCellRef] = { t: 's', v: policyNo };
    sheet[statusCellRef] = { t: 's', v: status };

    const range = XLSX.utils.decode_range(sheet['!ref'] as string);
    const rowIdx = row - 1;
    const colIdxStatus = XLSX.utils.decode_col(CANCELLATION_RESULT_STATUS_COL);
    if (rowIdx > range.e.r) range.e.r = rowIdx;
    if (colIdxStatus > range.e.c) range.e.c = colIdxStatus;
    sheet['!ref'] = XLSX.utils.encode_range(range);

    XLSX.writeFile(workbook, EXCEL_PATH);
    console.log(`Result written to Excel: ${policyCellRef}=${policyNo}, ${statusCellRef}=${status}`);
}

/* ============================================================================
 * MOTOR FLEET RENEWAL, MOTOR INDIVIDUAL RENEWAL, FIRE MULTI-RISK RENEWAL
 * Same behavior as your three original standalone helpers, collapsed onto
 * one shared generic implementation since all three only differ by column
 * letters. Every exported function name below matches your originals
 * exactly (same params, same return shapes, same sync/async-ness) — only
 * `readLoginCredentials` collided across files and needed a rename, so your
 * 3 specs still just need the import alias, e.g. for the fleet spec:
 *   import { readFleetLoginCredentials as readLoginCredentials, getNextRenewalRow, writeRenewalResult } from './excelhelper';
 * ==========================================================================*/

export interface RenewalCredentials {
    url: string;
    username: string;
    password: string;
}

export interface RenewalRow {
    rowNumber: number;
    policyNo: string;
}
export type IndividualRenewalRow = RenewalRow;
export type FireMultiRenewalRow = RenewalRow;

interface SimpleRenewalConfig {
    policyCol: string;
    renPolicyCol: string;
    statusCol: string;
    firstDataRow: number;
}

const FLEET_RENEWAL: SimpleRenewalConfig = { policyCol: 'O', renPolicyCol: 'P', statusCol: 'Q', firstDataRow: 3 };
const INDIVIDUAL_RENEWAL: SimpleRenewalConfig = { policyCol: 'S', renPolicyCol: 'T', statusCol: 'U', firstDataRow: 3 };
const FIRE_RENEWAL: SimpleRenewalConfig = { policyCol: 'V', renPolicyCol: 'W', statusCol: 'X', firstDataRow: 3 };

function genericReadRenewalCredentials(): RenewalCredentials {
    const workbook = XLSX.readFile(EXCEL_PATH);
    const sheet = workbook.Sheets[SHEET_NAME];
    if (!sheet) {
        throw new Error(`Sheet "${SHEET_NAME}" not found in ${EXCEL_PATH}`);
    }

    const getCell = (cellRef: string): string => {
        const cell = sheet[cellRef];
        return cell ? String(cell.v).trim() : '';
    };

    const url = getCell('E3');
    const username = getCell('E4');
    const password = getCell('E5');

    if (!url || !username || !password) {
        throw new Error(`Login credentials missing in Excel (E3=${url}, E4=${username}, E5=${password}).`);
    }

    return { url, username, password };
}

/**
 * Finds the first row (starting at firstDataRow) where the policy column
 * has a value but the ren-policy column is still empty.
 */
function genericGetNextRenewalRow(config: SimpleRenewalConfig): RenewalRow {
    const workbook = XLSX.readFile(EXCEL_PATH);
    const sheet = workbook.Sheets[SHEET_NAME];
    if (!sheet) {
        throw new Error(`Sheet "${SHEET_NAME}" not found in ${EXCEL_PATH}`);
    }

    const range = XLSX.utils.decode_range(sheet['!ref'] ?? 'A1:A1');

    for (let row = config.firstDataRow; row <= range.e.r + 1; row++) {
        const policyCell = sheet[`${config.policyCol}${row}`];
        const renCell = sheet[`${config.renPolicyCol}${row}`];

        const policyNo = policyCell ? String(policyCell.v).trim() : '';
        const alreadyProcessed = renCell ? String(renCell.v).trim() !== '' : false;

        if (policyNo && !alreadyProcessed) {
            return { rowNumber: row, policyNo };
        }
    }

    throw new Error(`No unprocessed renewal rows found in column ${config.policyCol} of sheet "${SHEET_NAME}"`);
}

/** Synchronous write, matching Fleet/Individual's original (no retry). */
function genericWriteRenewalResult(
    config: SimpleRenewalConfig,
    rowNumber: number,
    renewalPolicyNo: string,
    status: 'Pass' | 'Fail'
): void {
    const workbook = XLSX.readFile(EXCEL_PATH);
    const sheet = workbook.Sheets[SHEET_NAME];
    if (!sheet) {
        throw new Error(`Sheet "${SHEET_NAME}" not found in ${EXCEL_PATH}`);
    }

    sheet[`${config.renPolicyCol}${rowNumber}`] = { t: 's', v: renewalPolicyNo };
    sheet[`${config.statusCol}${rowNumber}`] = { t: 's', v: status };

    const range = XLSX.utils.decode_range(sheet['!ref'] ?? 'A1:A1');
    range.e.c = Math.max(range.e.c, XLSX.utils.decode_col(config.statusCol));
    range.e.r = Math.max(range.e.r, rowNumber - 1);
    sheet['!ref'] = XLSX.utils.encode_range(range);

    XLSX.writeFile(workbook, EXCEL_PATH);
    console.log(`Written to Excel row ${rowNumber}: Ren Policy No ${renewalPolicyNo}, Status ${status}`);
}

/** Async write with EBUSY retry, matching Fire's original. */
async function genericWriteRenewalResultWithRetry(
    config: SimpleRenewalConfig,
    rowNumber: number,
    renewalPolicyNo: string,
    status: 'Pass' | 'Fail'
): Promise<void> {
    const maxAttempts = 5;
    const delayMs = 2000;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
        try {
            genericWriteRenewalResult(config, rowNumber, renewalPolicyNo, status);
            return;
        } catch (err: any) {
            const isLocked = err?.code === 'EBUSY' || /busy or locked/i.test(err?.message ?? '');
            if (!isLocked || attempt === maxAttempts) {
                throw new Error(
                    `Failed to write to "${EXCEL_PATH}" after ${attempt} attempt(s). ` +
                    (isLocked
                        ? 'The file appears to be open in Excel — please close it and re-run.'
                        : `Original error: ${err?.message}`)
                );
            }
            console.log(`Excel file busy (attempt ${attempt}/${maxAttempts}), retrying in ${delayMs}ms...`);
            await new Promise((resolve) => setTimeout(resolve, delayMs));
        }
    }
}

/* --------------------------- Motor Fleet Renewal (O/P/Q) ------------------------- */
export function readFleetLoginCredentials(): RenewalCredentials {
    return genericReadRenewalCredentials();
}
export function getNextRenewalRow(): RenewalRow {
    return genericGetNextRenewalRow(FLEET_RENEWAL);
}
export function writeRenewalResult(rowNumber: number, policyNo: string, status: 'Pass' | 'Fail'): void {
    return genericWriteRenewalResult(FLEET_RENEWAL, rowNumber, policyNo, status);
}

/* ------------------------- Motor Individual Renewal (S/T/U) ---------------------- */
export function readIndividualRenewalLoginCredentials(): RenewalCredentials {
    return genericReadRenewalCredentials();
}
export function getNextIndividualRenewalRow(): IndividualRenewalRow {
    return genericGetNextRenewalRow(INDIVIDUAL_RENEWAL);
}
export function writeIndividualRenewalResult(rowNumber: number, policyNo: string, status: 'Pass' | 'Fail'): void {
    return genericWriteRenewalResult(INDIVIDUAL_RENEWAL, rowNumber, policyNo, status);
}

/* -------------------------- Fire Multi-Risk Renewal (V/W/X) ---------------------- */
export function readFireMultiRenewalLoginCredentials(): RenewalCredentials {
    return genericReadRenewalCredentials();
}
export function getNextFireMultiRenewalRow(): FireMultiRenewalRow {
    return genericGetNextRenewalRow(FIRE_RENEWAL);
}
export async function writeFireMultiRenewalResult(rowNumber: number, policyNo: string, status: 'Pass' | 'Fail'): Promise<void> {
    return genericWriteRenewalResultWithRetry(FIRE_RENEWAL, rowNumber, policyNo, status);
}


/* ============================================================================
 * COMPANY REGISTRATION
 * Same public API as your original excelhelper.ts (loadCredentials /
 * appendRunResult), ported from the 'xlsx' package onto xlsx-populate and
 * given the shared EBUSY retry wrapper. Still reads column config from your
 * existing testdata.ts (EXCEL_CELLS / RESULT_COLUMNS) since I don't have the
 * literal column letters — swap the import path below if testdata.ts lives
 * somewhere else relative to this file.
 * ==========================================================================*/

import { EXCEL_CELLS, RESULT_COLUMNS } from './datagenerator';

export interface CompanyRegistrationCredentials {
    url: string;
    userName: string;
    password: string;
    township: string;
}

export async function loadCredentials(filePath: string, sheetName: string): Promise<CompanyRegistrationCredentials> {
    assertExcelExists(filePath, path.dirname(filePath));

    const workbook = await XlsxPopulate.fromFileAsync(filePath);
    const sheet = workbook.sheet(sheetName);
    if (!sheet) {
        throw new Error(`Sheet "${sheetName}" not found in ${filePath}`);
    }

    const readCell = (cellAddress: string, fieldName: string): string => {
        const value = sheet.cell(cellAddress).value();
        const str = value !== undefined && value !== null ? String(value).trim() : '';
        if (!str) {
            throw new Error(`Excel cell ${cellAddress} (${fieldName}) is empty. Please populate it before running the test.`);
        }
        return str;
    };

    return {
        url: readCell(EXCEL_CELLS.url, 'URL'),
        userName: readCell(EXCEL_CELLS.userName, 'Username'),
        password: readCell(EXCEL_CELLS.password, 'Password'),
        township: readCell(EXCEL_CELLS.township, 'Township'),
    };
}

export async function appendRunResult(
    filePath: string,
    sheetName: string,
    companyName: string,
    companyCode: string
): Promise<void> {
    assertExcelExists(filePath, path.dirname(filePath));

    await writeWithRetry(async () => {
        const workbook = await XlsxPopulate.fromFileAsync(filePath);
        const sheet = workbook.sheet(sheetName);
        if (!sheet) {
            throw new Error(`Sheet "${sheetName}" not found in ${filePath}`);
        }

        const nameCol = RESULT_COLUMNS.companyName;
        const codeCol = RESULT_COLUMNS.companyCode;

        let row = RESULT_COLUMNS.startRow;
        while (sheet.cell(`${nameCol}${row}`).value()) {
            row++;
        }

        sheet.cell(`${nameCol}${row}`).value(companyName);
        sheet.cell(`${codeCol}${row}`).value(companyCode);

        await workbook.toFileAsync(filePath);
        console.log(`[Excel] Row ${row}: Company Name = "${companyName}", Company Code = "${companyCode}"`);
    });
}

/* ============================================================================
 * CUSTOMER REGISTRATION
 * Same public API as your original file (appendCustomerRunResult), ported
 * onto xlsx-populate + the shared async retry wrapper (replacing the
 * original's synchronous busy-wait loop).
 * ==========================================================================*/

const CUSTOMER_REF_NO_COL = 'K';
const CUSTOMER_NAME_COL = 'L';
const CUSTOMER_IDEN_NO_COL = 'M';
const CUSTOMER_START_ROW = 3;

export async function appendCustomerRunResult(
    excelPath: string,
    sheetName: string,
    referenceNo: string,
    customerName: string,
    identificationNumber: string
): Promise<void> {
    assertExcelExists(excelPath, path.dirname(excelPath));

    await writeWithRetry(async () => {
        const workbook = await XlsxPopulate.fromFileAsync(excelPath);
        const sheet = workbook.sheet(sheetName);
        if (!sheet) {
            throw new Error(`Sheet "${sheetName}" not found in ${excelPath}`);
        }

        let targetRow = CUSTOMER_START_ROW;
        while (sheet.cell(`${CUSTOMER_REF_NO_COL}${targetRow}`).value()) {
            targetRow++;
        }

        sheet.cell(`${CUSTOMER_REF_NO_COL}${targetRow}`).value(referenceNo);
        sheet.cell(`${CUSTOMER_NAME_COL}${targetRow}`).value(customerName);
        sheet.cell(`${CUSTOMER_IDEN_NO_COL}${targetRow}`).value(identificationNumber);

        await workbook.toFileAsync(excelPath);
        console.log(
            `Written to Excel row ${targetRow}: ${referenceNo}, ${customerName}, ${identificationNumber}`
        );
    });
}