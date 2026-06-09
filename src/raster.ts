/**
 * Element-level raster fallback. NEVER used for whole slides with content —
 * only for individual elements whose painting has no native PPTX equivalent
 * (gradients), and for empty slide-container gradient backgrounds.
 * Text descendants are hidden during capture so text stays native in PPTX.
 */
import type { Page } from 'playwright';

/**
 * Screenshot a single element identified by an absolute CSS path, hiding all
 * of its descendants so only the element's own painting (background, border)
 * is captured. Uses Playwright's `style` screenshot option — a temporary
 * stylesheet applied during capture only (no DOM mutation, race-free).
 */
export async function captureElementBackground(page: Page, cssPath: string): Promise<string> {
  const buffer = await page.locator(cssPath).screenshot({
    type: 'png',
    omitBackground: false,
    style: `${cssPath} * { visibility: hidden !important; }`,
  });
  return buffer.toString('base64');
}
