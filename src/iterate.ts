/**
 * Slide iteration: mode auto-detection (static vs stepped) and per-slide
 * extraction. Stepped mode drives the deck via the generic `?slide=N`
 * (1-indexed) URL-parameter reload loop.
 */
import type { Page } from 'playwright';
import { extractSlide } from './extract.js';
import { loadAndSettle } from './browser.js';
import { captureElementBackground } from './raster.js';
import { WarningCollector } from './warn.js';
import type { ConvertOptions, SlideIR } from './types.js';

export interface IterationResult {
  mode: 'static' | 'stepped';
  slides: SlideIR[];
}

interface Probe {
  domCount: number;
  jsSlideCount: number | null;
  stageMatches: boolean;
  stageScopedMatches: boolean;
}

async function probePage(page: Page, slideSelector: string, stageSelector: string): Promise<Probe> {
  return page.evaluate(
    (sel: { slide: string; stage: string }) => {
      // a deck's `slides` array may be a window property (var / assignment) OR a
      // top-level let/const binding (global lexical scope, NOT on window) — probe both
      let jsSlides: number | null = null;
      const w = window as unknown as { slides?: unknown };
      if (Array.isArray(w.slides)) {
        jsSlides = (w.slides as unknown[]).length;
      } else {
        try {
          const s = new Function('return (typeof slides !== "undefined") ? slides : undefined')();
          if (Array.isArray(s)) jsSlides = (s as unknown[]).length;
        } catch {
          jsSlides = null;
        }
      }
      let stageScoped = false;
      try {
        stageScoped = !!document.querySelector(`${sel.stage} ${sel.slide}`);
      } catch {
        stageScoped = false;
      }
      let stageMatches = false;
      try {
        stageMatches = !!document.querySelector(sel.stage);
      } catch {
        stageMatches = false;
      }
      return {
        domCount: document.querySelectorAll(sel.slide).length,
        jsSlideCount: jsSlides,
        stageMatches,
        stageScopedMatches: stageScoped,
      };
    },
    { slide: slideSelector, stage: stageSelector }
  );
}

async function extractWithRasters(
  page: Page,
  slideSelector: string,
  index: number,
  slideNumber: number,
  warn: WarningCollector,
  opts: ConvertOptions
): Promise<SlideIR> {
  const ir = (await page.evaluate(extractSlide as unknown as (a: unknown) => SlideIR, {
    slideSelector,
    index,
    excludeSelectors: opts.excludeSelectors ?? [],
    excludeNavigation: opts.keepNavigation !== true,
  })) as SlideIR;

  for (const w of ir.warnings) warn.addForSlide(slideNumber, w);

  // capture element-level rasters while the page still shows this slide
  for (const el of ir.elements) {
    if (el.kind === 'raster') {
      el.pngBase64 = await captureElementBackground(page, el.cssPath);
    }
  }
  if (ir.background.needsRaster) {
    ir.background.pngBase64 = await captureElementBackground(page, ir.background.cssPath);
  }
  return ir;
}

/**
 * Static stacked decks (all slide containers in the DOM, hidden with
 * display:none except an "active" one) need each slide forced visible
 * before measurement. The display value is copied from the first visible
 * sibling (so `.active{display:flex}` decks keep their layout), falling
 * back to "block". Siblings are hidden during extraction so element-level
 * raster captures cannot be contaminated by stacked content.
 */
async function isolateSlide(page: Page, sel: string, index: number): Promise<boolean> {
  return page.evaluate(
    (a: { sel: string; index: number }) => {
      const els = Array.from(document.querySelectorAll(a.sel)) as HTMLElement[];
      let template = 'block';
      for (const el of els) {
        const d = getComputedStyle(el).display;
        if (d !== 'none') {
          template = d;
          break;
        }
      }
      let forced = false;
      els.forEach((el, j) => {
        if (j === a.index) {
          if (getComputedStyle(el).display === 'none') {
            el.style.display = template;
            forced = true;
          }
        } else {
          el.style.display = 'none';
        }
      });
      return forced;
    },
    { sel, index }
  );
}

async function saveInlineStyles(page: Page, sel: string): Promise<(string | null)[]> {
  return page.evaluate(
    (s: string) =>
      Array.from(document.querySelectorAll(s)).map((el) => el.getAttribute('style')),
    sel
  );
}

async function restoreInlineStyles(
  page: Page,
  sel: string,
  saved: (string | null)[]
): Promise<void> {
  await page.evaluate(
    (a: { sel: string; saved: (string | null)[] }) => {
      const els = Array.from(document.querySelectorAll(a.sel)) as HTMLElement[];
      els.forEach((el, j) => {
        const s = a.saved[j];
        if (s === null || s === undefined) el.removeAttribute('style');
        else el.setAttribute('style', s);
      });
    },
    { sel, saved }
  );
}

export async function iterateSlides(
  page: Page,
  fileUrl: string,
  opts: ConvertOptions,
  warn: WarningCollector
): Promise<IterationResult> {
  await loadAndSettle(page, fileUrl);
  const probe = await probePage(page, opts.slideSelector, opts.stageSelector);

  // ---------- decide mode ----------
  let mode: 'static' | 'stepped';
  if (opts.mode === 'static') {
    mode = 'static';
  } else if (opts.mode === 'stepped') {
    mode = 'stepped';
  } else {
    // auto detection: >=2 containers in flow -> static; single container plus
    // a global `slides` array (or a stage container) -> stepped
    if (probe.domCount >= 2) {
      mode = 'static';
    } else if (
      probe.domCount <= 1 &&
      ((probe.jsSlideCount !== null && probe.jsSlideCount > 1) ||
        (probe.stageMatches && opts.maxSlides !== undefined && opts.maxSlides > 1))
    ) {
      mode = 'stepped';
    } else if (probe.domCount === 1) {
      mode = 'static';
    } else {
      throw new Error(
        `Zero slides matched: selector "${opts.slideSelector}" matches no element, ` +
          `no global "slides" array found, and no stage detected. ` +
          `Check --slide-selector / --mode / --max-slides.`
      );
    }
  }

  // ---------- STATIC: all containers present in document flow ----------
  if (mode === 'static') {
    if (probe.domCount === 0) {
      throw new Error(`Zero slides matched by selector "${opts.slideSelector}" (static mode).`);
    }
    let count = probe.domCount;
    if (opts.maxSlides !== undefined && opts.maxSlides < count) {
      count = opts.maxSlides;
      warn.add(`--max-slides limits conversion to the first ${count} of ${probe.domCount} slides`);
    }
    const slides: SlideIR[] = [];
    const savedStyles = await saveInlineStyles(page, opts.slideSelector);
    let anyForced = false;
    for (let i = 0; i < count; i++) {
      const forced = await isolateSlide(page, opts.slideSelector, i);
      anyForced = anyForced || forced;
      slides.push(await extractWithRasters(page, opts.slideSelector, i, i + 1, warn, opts));
      await restoreInlineStyles(page, opts.slideSelector, savedStyles);
    }
    if (anyForced) {
      warn.add(
        'static stacked deck: slides hidden with display:none were forced visible one at a time for extraction'
      );
    }
    return { mode, slides };
  }

  // ---------- STEPPED: one slide at a time via ?slide=N reload ----------
  let total: number | undefined;
  if (probe.jsSlideCount !== null && probe.jsSlideCount > 0) total = probe.jsSlideCount;
  if (opts.maxSlides !== undefined) {
    total = total === undefined ? opts.maxSlides : Math.min(total, opts.maxSlides);
  }
  if (total === undefined) {
    throw new Error(
      'Stepped mode requires a slide count: no global "slides" array was found on the page ' +
        'and --max-slides was not provided.'
    );
  }

  // effective selector inside the stage (e.g. "#stage .slide" for the NBG deck)
  const steppedSelector = probe.stageScopedMatches
    ? `${opts.stageSelector} ${opts.slideSelector}`
    : opts.slideSelector;

  const slides: SlideIR[] = [];
  const joiner = fileUrl.includes('?') ? '&' : '?';
  for (let n = 1; n <= total; n++) {
    await loadAndSettle(page, `${fileUrl}${joiner}slide=${n}`);
    slides.push(await extractWithRasters(page, steppedSelector, 0, n, warn, opts));
  }
  return { mode, slides };
}
