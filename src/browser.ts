/**
 * Playwright Chromium lifecycle + page loading helpers.
 */
import { chromium, type Browser, type Page } from 'playwright';

export interface BrowserSession {
  browser: Browser;
  page: Page;
}

const VIEWPORT = { width: 1920, height: 1080 };

export async function openBrowser(): Promise<BrowserSession> {
  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext({
    viewport: VIEWPORT,
    deviceScaleFactor: 1, // keep element screenshots 1:1 with CSS px
  });
  const page = await context.newPage();
  return { browser, page };
}

/**
 * Navigate and wait for layout to stabilize: load event, document.fonts.ready,
 * and a short settle delay (JS-driven slideshows mutate the DOM at script end).
 */
export async function loadAndSettle(page: Page, url: string, settleMs = 150): Promise<void> {
  await page.goto(url, { waitUntil: 'load' });
  await page.evaluate(() => (document as Document).fonts.ready.then(() => undefined));
  await page.waitForTimeout(settleMs);
}

export async function closeBrowser(session: BrowserSession): Promise<void> {
  await session.browser.close();
}
