import * as fs from 'fs';
import * as path from 'path';
import { Page, Locator } from '@playwright/test';

// ─────────────────────────────────────────────────────────────
// Screenshot folder configuration (shared by every helper below)
// ─────────────────────────────────────────────────────────────

export const PASS_SCREENSHOT_DIR =
  '\\\\10.100.1.27\\kurnia\\QE\\Kishore S\\Playwright_KBZ\\Pass Screenshot';
export const FAIL_SCREENSHOT_DIR =
  '\\\\10.100.1.27\\kurnia\\QE\\Kishore S\\Playwright_KBZ\\Failed Screenshot';

function timestamp(): string {
  return new Date().toISOString().replace(/[:.]/g, '-');
}

function sanitize(label: string): string {
  return label.replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_');
}

/** Creates the target directory if it doesn't already exist. */
function ensureDirExists(dir: string): void {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
}

/** Saves a screenshot into the Pass Screenshot folder. */
export async function savePassScreenshot(page: Page, label: string): Promise<void> {
  ensureDirExists(PASS_SCREENSHOT_DIR);

  const fileName = `${sanitize(label)}_${timestamp()}.png`;
  const filePath = path.join(PASS_SCREENSHOT_DIR, fileName);
  try {
    await page.screenshot({ path: filePath, fullPage: true });
    console.log(`✅ Pass screenshot saved: ${filePath}`);
  } catch (err) {
    console.error(`Could not save pass screenshot to ${filePath}:`, err);
  }
}

/**
 * Saves a screenshot into the Failed Screenshot folder. If a locator for the
 * failing field/element is supplied, it is highlighted (red outline + glow)
 * and scrolled into view before the screenshot is taken, so the exact
 * failure point is visible in the image.
 */
export async function saveFailScreenshot(
  page: Page,
  label: string,
  locator?: Locator
): Promise<void> {
  ensureDirExists(FAIL_SCREENSHOT_DIR);

  const fileName = `${sanitize(label)}_${timestamp()}.png`;
  const filePath = path.join(FAIL_SCREENSHOT_DIR, fileName);

  if (locator) {
    try {
      await locator.evaluate((el) => {
        const element = el as HTMLElement;
        element.style.outline = '4px solid red';
        element.style.boxShadow = '0 0 12px 4px rgba(255,0,0,0.8)';
        element.scrollIntoView({ block: 'center', inline: 'nearest' });
      });
    } catch {
      // Element may not exist / may not be attached — skip highlighting,
      // still capture whatever the page looks like.
    }
  }

  try {
    await page.screenshot({ path: filePath, fullPage: true });
    console.log(`❌ Fail screenshot saved: ${filePath}`);
  } catch (err) {
    console.error(`Could not save fail screenshot to ${filePath}:`, err);
  }
}

/**
 * Fills a text/textbox-like locator. On failure, highlights that exact
 * locator in the fail screenshot before re-throwing the original error.
 */
export async function fillField(
  page: Page,
  locator: Locator,
  value: string,
  fieldLabel: string
): Promise<void> {
  try {
    await locator.fill(value);
  } catch (err) {
    await saveFailScreenshot(page, `fill_${fieldLabel}`, locator);
    throw new Error(`Failed to fill field "${fieldLabel}": ${(err as Error).message}`);
  }
}

/**
 * Clicks a locator. On failure, highlights that exact locator in the fail
 * screenshot before re-throwing the original error.
 */
export async function clickField(
  page: Page,
  locator: Locator,
  fieldLabel: string
): Promise<void> {
  try {
    await locator.click();
  } catch (err) {
    await saveFailScreenshot(page, `click_${fieldLabel}`, locator);
    throw new Error(`Failed to click "${fieldLabel}": ${(err as Error).message}`);
  }
}

/**
 * Saves a screenshot to the Pass or Failed screenshot folder depending on
 * the outcome of a renewal test, named with the policy number and a
 * timestamp. Reuses the same PASS_SCREENSHOT_DIR / FAIL_SCREENSHOT_DIR as
 * the general-purpose helpers above (originally separate constants with
 * identical values).
 */
export async function saveRenewalScreenshot(
  page: Page,
  policyNo: string,
  status: 'Pass' | 'Fail'
): Promise<void> {
  const dir = status === 'Pass' ? PASS_SCREENSHOT_DIR : FAIL_SCREENSHOT_DIR;
  ensureDirExists(dir);

  const fileName = `Renewal_${sanitize(policyNo)}_${status}_${timestamp()}.png`;
  const filePath = path.join(dir, fileName);

  await page.screenshot({ path: filePath, fullPage: true });
  console.log(`Screenshot saved: ${filePath}`);
}