/**
 * IR -> pptxgenjs writer. Exact conversion formulas (see docs/research/
 * pptxgenjs-shapes-text-images.md):
 *   px -> inches   : px / 96
 *   px -> points   : px * 0.75
 *   border-radius  : rectRadius = r / min(w,h), capped at 0.5
 *   box-shadow     : type 'outer' only; angle deg CW-from-right; opacity 0..1
 *   rgba           : hex + transparency = (1 - alpha) * 100
 *   font-weight    : >= 600 -> bold; <= 300 -> "<Family> Light" font face
 *   z-order        : insertion order (shapes first, text after — document order)
 *
 * Visual tuning (user-requested, 2026-06-10):
 *   shadows render at fixed 90% transparency (opacity 0.10);
 *   box corner radii are scaled 1.8x vs the measured CSS radius;
 *   images NEVER stretch — anything that doesn't fit its box is cropped
 *   (object-fit:contain is honored; every other fit becomes cover).
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import PptxGenJS from 'pptxgenjs';
import { WarningCollector } from './warn.js';
import type { ImageIR, ObjectCounts, ShapeIR, SlideIR, TextIR } from './types.js';

const pxToIn = (px: number): number => px / 96;
const pxToPt = (px: number): number => px * 0.75;
/** shadows always render at 90% transparency */
const SHADOW_OPACITY = 0.1;
/** box corner radii are enlarged 80% vs the measured CSS value */
const RADIUS_SCALE = 1.8;
/** weights at or below this use the font family's Light variant */
const LIGHT_WEIGHT_MAX = 300;
const round = (v: number, d = 4): number => Math.round(v * 10 ** d) / 10 ** d;

interface CachedImage {
  data: string; // 'image/png;base64,....'
}

const MIME_BY_EXT: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml',
};

function resolveImageData(
  src: string,
  htmlDir: string,
  cache: Map<string, CachedImage | null>,
  warn: WarningCollector,
  slideNumber: number
): CachedImage | null {
  if (cache.has(src)) return cache.get(src) ?? null;

  let result: CachedImage | null = null;
  if (src.startsWith('data:')) {
    result = { data: src.replace(/^data:/, '') };
  } else if (src.startsWith('http://') || src.startsWith('https://')) {
    warn.addForSlide(slideNumber, `remote image skipped (local assets only in v1): ${src}`);
  } else {
    let filePath: string;
    if (src.startsWith('file://')) {
      filePath = fileURLToPath(src);
    } else {
      filePath = path.resolve(htmlDir, src);
    }
    if (!fs.existsSync(filePath)) {
      warn.addForSlide(slideNumber, `missing local image asset: ${filePath}`);
    } else {
      const ext = path.extname(filePath).toLowerCase();
      const mime = MIME_BY_EXT[ext];
      if (!mime) {
        warn.addForSlide(slideNumber, `unsupported image type "${ext}": ${filePath}`);
      } else {
        result = { data: `${mime};base64,${fs.readFileSync(filePath).toString('base64')}` };
      }
    }
  }
  cache.set(src, result);
  return result;
}

function dashTypeFor(cssStyle: string): 'solid' | 'lgDash' | 'sysDot' {
  if (cssStyle === 'dashed') return 'lgDash';
  if (cssStyle === 'dotted') return 'sysDot';
  return 'solid';
}

function addShape(pptx: PptxGenJS, slide: PptxGenJS.Slide, el: ShapeIR): void {
  const opts: PptxGenJS.ShapeProps = {
    x: round(pxToIn(el.rect.x)),
    y: round(pxToIn(el.rect.y)),
    w: round(pxToIn(el.rect.w)),
    h: round(pxToIn(el.rect.h)),
  };
  if (el.fill) {
    opts.fill = { color: el.fill.color, transparency: el.fill.transparency };
  } else {
    opts.fill = { type: 'none' };
  }
  if (el.line) {
    opts.line = {
      color: el.line.color,
      width: round(pxToPt(el.line.widthPx), 2),
      transparency: el.line.transparency,
      dashType: dashTypeFor(el.line.style),
    };
  }
  if (el.shadow) {
    opts.shadow = {
      type: 'outer',
      color: el.shadow.color,
      opacity: SHADOW_OPACITY,
      blur: Math.min(100, round(pxToPt(el.shadow.blurPx), 2)),
      offset: Math.min(200, round(pxToPt(el.shadow.offsetPx), 2)),
      angle: Math.round(el.shadow.angleDeg) % 360,
    };
  }

  let shapeType: PptxGenJS.SHAPE_NAME = 'rect';
  if (el.isCircle) {
    shapeType = 'ellipse';
  } else if (el.radiusPx > 0.5 && el.rect.w > 0 && el.rect.h > 0) {
    shapeType = 'roundRect';
    opts.rectRadius = round(
      Math.min((el.radiusPx * RADIUS_SCALE) / Math.min(el.rect.w, el.rect.h), 0.5)
    );
  }
  slide.addShape(shapeType, opts);
}

function addText(slide: PptxGenJS.Slide, el: TextIR): void {
  const runs: PptxGenJS.TextProps[] = el.runs.map((r) => {
    const o: PptxGenJS.TextPropsOptions = {
      // light weights use the family's Light variant (e.g. "Aptos Light")
      fontFace: r.weightNum <= LIGHT_WEIGHT_MAX ? `${r.fontFamily} Light` : r.fontFamily,
      fontSize: round(pxToPt(r.fontSizePx), 2),
      bold: r.bold,
      italic: r.italic,
      color: r.color,
    };
    if (r.transparency > 0) o.transparency = r.transparency;
    if (r.letterSpacingPx !== 0) o.charSpacing = round(pxToPt(r.letterSpacingPx), 2);
    if (r.breakLine) o.breakLine = true;
    return { text: r.text, options: o };
  });

  const opts: PptxGenJS.TextPropsOptions = {
    x: round(pxToIn(el.rect.x)),
    y: round(pxToIn(el.rect.y)),
    w: round(pxToIn(el.rect.w)),
    h: round(pxToIn(el.rect.h)),
    align: el.align,
    valign: el.valign,
    wrap: true,
    isTextBox: true,
    margin: [
      round(pxToPt(el.paddingPx[0]), 2),
      round(pxToPt(el.paddingPx[1]), 2),
      round(pxToPt(el.paddingPx[2]), 2),
      round(pxToPt(el.paddingPx[3]), 2),
    ],
  };
  if (el.lineHeightPx !== null) {
    opts.lineSpacing = round(pxToPt(el.lineHeightPx), 2);
  }
  if (el.bullet) {
    opts.bullet = el.bulletType === 'number' ? { type: 'number' } : true;
    if (el.indentLevel !== undefined && el.indentLevel > 0) opts.indentLevel = el.indentLevel;
  }
  slide.addText(runs, opts);
}

function addImage(
  slide: PptxGenJS.Slide,
  el: ImageIR,
  htmlDir: string,
  cache: Map<string, CachedImage | null>,
  warn: WarningCollector,
  slideNumber: number
): boolean {
  const img = resolveImageData(el.src, htmlDir, cache, warn, slideNumber);
  if (!img) return false;

  const x = round(pxToIn(el.rect.x));
  const y = round(pxToIn(el.rect.y));
  const w = round(pxToIn(el.rect.w));
  const h = round(pxToIn(el.rect.h));
  const opts: PptxGenJS.ImageProps = { data: img.data, x, y, w, h };

  // images never stretch: contain is honored, everything else crops (cover)
  opts.sizing = { type: el.objectFit === 'contain' ? 'contain' : 'cover', w, h };

  // rounded-corner handling: full circle -> ellipse mask; partial radius has
  // no native rounded-rect image mask in PPTX -> place rectangular + warn
  if (el.radiusPx > 0) {
    const minDim = Math.min(el.rect.w, el.rect.h);
    const isCircle =
      el.radiusPx >= minDim / 2 - 0.5 &&
      Math.abs(el.rect.w - el.rect.h) <= 0.1 * Math.max(el.rect.w, el.rect.h);
    if (isCircle) {
      opts.rounding = true;
    } else if (el.radiusPx > 4) {
      warn.addForSlide(
        slideNumber,
        `image with ${Math.round(el.radiusPx)}px rounded corners placed rectangular (no rounded-rect image mask in PPTX)`
      );
    }
  }
  slide.addImage(opts);
  return true;
}

export async function buildPptx(
  slides: SlideIR[],
  inputHtmlPath: string,
  outputPath: string,
  warn: WarningCollector
): Promise<ObjectCounts> {
  if (slides.length === 0) throw new Error('No slides extracted — nothing to convert.');

  const htmlDir = path.dirname(path.resolve(inputHtmlPath));
  const pptx = new PptxGenJS();

  const wPx = slides[0].widthPx;
  const hPx = slides[0].heightPx;
  pptx.defineLayout({ name: 'html2pptx', width: round(pxToIn(wPx)), height: round(pxToIn(hPx)) });
  pptx.layout = 'html2pptx';

  const counts: ObjectCounts = { text: 0, shape: 0, image: 0, raster: 0 };
  const imageCache = new Map<string, CachedImage | null>();

  slides.forEach((slideIR, idx) => {
    const slideNumber = idx + 1;
    if (slideIR.widthPx !== wPx || slideIR.heightPx !== hPx) {
      warn.addForSlide(
        slideNumber,
        `slide size ${slideIR.widthPx}x${slideIR.heightPx} differs from layout ${wPx}x${hPx} — using layout size`
      );
    }
    const slide = pptx.addSlide();

    // slide background
    if (slideIR.background.needsRaster && slideIR.background.pngBase64) {
      slide.background = { data: `image/png;base64,${slideIR.background.pngBase64}` };
      counts.raster++;
    } else if (slideIR.background.fill) {
      slide.background = {
        color: slideIR.background.fill.color,
        transparency: slideIR.background.fill.transparency,
      };
    }

    // elements in document order = paint order = PPTX z-order
    for (const el of slideIR.elements) {
      switch (el.kind) {
        case 'shape':
          addShape(pptx, slide, el);
          counts.shape++;
          break;
        case 'text':
          addText(slide, el);
          counts.text++;
          break;
        case 'image':
          if (addImage(slide, el, htmlDir, imageCache, warn, slideNumber)) counts.image++;
          break;
        case 'raster':
          if (el.pngBase64) {
            slide.addImage({
              data: `image/png;base64,${el.pngBase64}`,
              x: round(pxToIn(el.rect.x)),
              y: round(pxToIn(el.rect.y)),
              w: round(pxToIn(el.rect.w)),
              h: round(pxToIn(el.rect.h)),
            });
            counts.raster++;
          } else {
            warn.addForSlide(slideNumber, `raster element had no captured bitmap (${el.reason}) — skipped`);
          }
          break;
      }
    }
  });

  const outDir = path.dirname(path.resolve(outputPath));
  fs.mkdirSync(outDir, { recursive: true });
  const buffer = (await pptx.write({ outputType: 'nodebuffer' })) as Buffer;
  fs.writeFileSync(outputPath, buffer);

  return counts;
}
