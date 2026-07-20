/**
 * Central configuration, static test data, and randomized test-data
 * generators for Company Registration.
 * Keeping these values here (instead of inline in tests) makes them
 * easy to update without touching test logic.
 */

export const CONFIG = {
  EXCEL_PATH: String.raw`\\10.100.1.27\kurnia\QE\Kishore S\Playwright_KBZ\Login URL.xlsx`,
  SHEET_NAME: 'Login Creden',
  TEST_TIMEOUT_MS: 120_000,
};

/** Cell addresses for credentials/config read from the Excel sheet */
export const EXCEL_CELLS = {
  url: 'E3',
  userName: 'E4',
  password: 'E5',
  township: 'E14',
} as const;

/** Column where run results (Company Name / Company Code) are appended */
export const RESULT_COLUMNS = {
  companyName: 'H',
  companyCode: 'I',
  startRow: 3,
};

/** Myanmar cities used to randomize the "Company Branch" field */
export const MYANMAR_CITIES = [
  'Yangon', 'Mandalay', 'Naypyidaw', 'Bago', 'Mawlamyine',
  'Taunggyi', 'Pathein', 'Monywa', 'Meiktila', 'Myitkyina',
  'Pyay', 'Sittwe', 'Loikaw', 'Hpa-An', 'Dawei',
  'Myeik', 'Magway', 'Bhamo', 'Lashio', 'Kalaw',
] as const;

/** Base names used to build realistic-looking, unique "Company Name" values */
export const COMPANY_NAME_BASES = [
  'Company', 'Tata Company', 'Aditya Birla Group', 'KGISL',
  'Global Traders', 'Silver Star', 'Golden Dragon', 'Diamond Enterprises',
  'Sunrise Ventures', 'Blue Ocean Group', 'Everest Holdings', 'Royal Emerald',
] as const;

/** Field length limits, matched to each input's maxlength attribute in the DOM */
export const FIELD_LIMITS = {
  companyName: 30,
  companyBranch: 30,
  dicaNo: 10,
  mobileNo: 10,
  street: 10,
};

/* ============================================================================
 * TEST DATA GENERATORS
 * ==========================================================================*/

/**
 * Picks a random Myanmar city for the "Company Branch" field.
 */
export function getRandomCity(): string {
  const index = Math.floor(Math.random() * MYANMAR_CITIES.length);
  return MYANMAR_CITIES[index];
}

/**
 * Builds a realistic, unique company name by combining a random base
 * name with a short timestamp-derived suffix (guarantees uniqueness
 * across test runs without producing gibberish text).
 */
export function generateCompanyName(): string {
  const base = COMPANY_NAME_BASES[Math.floor(Math.random() * COMPANY_NAME_BASES.length)];
  const uniqueSuffix = Date.now().toString().slice(-5);
  return `${base} ${uniqueSuffix}`.slice(0, FIELD_LIMITS.companyName);
}

/**
 * Generates a unique alphanumeric string with a given prefix, capped
 * at maxLength characters. Used for fields like Street.
 */
export function generateUniqueText(prefix: string, maxLength = 10): string {
  const timestampToken = Date.now().toString(36).toUpperCase();
  const sanitized = `${prefix}${timestampToken}`.toUpperCase().replace(/[^A-Z0-9]/g, '');
  return sanitized.slice(0, maxLength);
}

/**
 * Generates a unique numeric-only string, capped at maxLength digits.
 * Used for fields like DICA No. and Mobile No.
 */
export function generateUniqueNumber(maxLength = 10): string {
  return Date.now().toString().slice(-maxLength);
}

/** Bundles all generated values needed for one company registration run. */
export interface CompanyTestData {
  companyBranch: string;
  companyName: string;
  dicaNo: string;
  mobileNo: string;
  street: string;
}

export function buildCompanyTestData(): CompanyTestData {
  return {
    companyBranch: getRandomCity(),
    companyName: generateCompanyName(),
    dicaNo: generateUniqueNumber(FIELD_LIMITS.dicaNo),
    mobileNo: generateUniqueNumber(FIELD_LIMITS.mobileNo),
    street: generateUniqueText('ST', FIELD_LIMITS.street),
  };
}