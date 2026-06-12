/**
 * IR -> pptxgenjs writer. Exact conversion formulas (see docs/research/
 * pptxgenjs-shapes-text-images.md):
 *   px -> inches   : px / 96
 *   px -> points   : px * 0.75
 *   border-radius  : rectRadius = px/96 inches (pptxgenjs converts to an exact adj)
 *   box-shadow     : type 'outer' only; angle deg CW-from-right; opacity 0..1
 *   rgba           : hex + transparency = (1 - alpha) * 100
 *   font-weight    : resolved per-family via the face map (src/face-map.ts)
 *   z-order        : insertion order (shapes first, text after — document order)
 *
 * Visual tuning (user-requested, 2026-06-10):
 *   shadows: spread-free shadows render at fixed 90% transparency (opacity
 *   0.10); shadows with CSS spread use the calibrated spread formula in
 *   addShape (see src/calibration.ts);
 *   images NEVER stretch — anything that doesn't fit its box is cropped
 *   (object-fit:contain is honored; every other fit becomes cover).
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import PptxGenJS from 'pptxgenjs';
import { DEFAULT_SHADOW_CALIBRATION, type ShadowCalibration } from './calibration.js';
import { DEFAULT_FACE_MAP, resolveFace, type FaceMap } from './face-map.js';
import { WarningCollector } from './warn.js';
import { patchOoxml, type PatchTarget } from './patch-ooxml.js';
import type { FillIR, ImageIR, ObjectCounts, ShapeIR, SlideIR, TextIR } from './types.js';

const pxToIn = (px: number): number => px / 96;
const pxToPt = (px: number): number => px * 0.75;
/** shadows always render at 90% transparency */
const SHADOW_OPACITY = 0.1;
/**
 * Code/monospace runs must render fixed-width on ANY viewing machine or their
 * spacing (indentation, column alignment) collapses. Families below ship with
 * Office and are kept verbatim; every other mono family is substituted with
 * MONO_FACE unless the user maps it explicitly via --face-map.
 */
const MONO_SAFE_FACES = new Set([
  'courier new', 'courier', 'consolas', 'cascadia code', 'cascadia mono', 'lucida console',
]);
const MONO_FACE = 'Courier New';
const round = (v: number, d = 4): number => Math.round(v * 10 ** d) / 10 ** d;

interface CachedImage {
  data: string; // 'image/png;base64,....'
}

/** Per-slide context for assigning deterministic objectNames + collecting post-OOXML patch targets. */
interface PatchContext {
  slide: number;
  seq: number;
  patches: PatchTarget[];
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

/**
 * Alpha-composite a fill color over an opaque backdrop. Both colors must be
 * 6-char RRGGBB hex — guaranteed by the extractor's toHex (src/extract.ts).
 */
function compositeOver(fgHex: string, fgAlpha: number, bgHex: string): string {
  const ch = (hex: string, i: number): number => parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  const mix = (i: number): number => Math.round(ch(fgHex, i) * fgAlpha + ch(bgHex, i) * (1 - fgAlpha));
  return [mix(0), mix(1), mix(2)].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
}

function addShape(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  el: ShapeIR,
  cal: ShadowCalibration,
  ctx: PatchContext,
  bg: FillIR | undefined
): void {
  const opts: PptxGenJS.ShapeProps = {
    x: round(pxToIn(el.rect.x)),
    y: round(pxToIn(el.rect.y)),
    w: round(pxToIn(el.rect.w)),
    h: round(pxToIn(el.rect.h)),
  };
  if (el.fill) {
    // PowerPoint paints the outer shadow BEHIND the shape, so a semi-transparent
    // fill lets the shadow tint the fill gray. When the backdrop is a known
    // solid color, composite the fill opaque instead (R5); otherwise leave the
    // alpha fill untouched — a gray tint beats a wrong composite.
    // NOTE: bg is the SLIDE background; a translucent shadowed shape sitting
    // on another shape composites against the slide, not its real backdrop.
    if (el.shadow && el.fill.transparency > 0 && bg !== undefined) {
      const fgAlpha = 1 - el.fill.transparency / 100;
      opts.fill = { color: compositeOver(el.fill.color, fgAlpha, bg.color), transparency: 0 };
    } else {
      opts.fill = { color: el.fill.color, transparency: el.fill.transparency };
    }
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
    const s = el.shadow;
    // The spread branch reproduces the downstream translator's calibrated
    // formula exactly (incl. synthesized distance = distFactor*effBlur even
    // for zero-offset glows) so its set-shadow rule becomes a no-op (AC-1).
    // The exact spread===0 cut-off is mandated by R7.3: spread-free decks
    // must render byte-identically to the pre-R7 converter.
    if (s.spreadPx !== 0) {
      // CSS spread has no PPTX equivalent: fold it into blur/distance/alpha.
      // Negative spread shrinks the shadow before blurring, so only part of
      // the falloff is visible — same approximation the translator validated.
      const effBlur = Math.max(0, s.blurPx + s.spreadPx);
      const alphaScale = s.blurPx > 0 ? effBlur / s.blurPx : 1;
      opts.shadow = {
        type: 'outer',
        color: s.color,
        opacity: Math.min(1, round(s.opacity * alphaScale * cal.alphaFactor, 4)),
        blur: Math.min(100, round(pxToPt(cal.blurFactor * effBlur), 2)),
        offset: Math.min(200, round(pxToPt(cal.distFactor * effBlur), 2)),
        angle: Math.round(s.angleDeg) % 360,
      };
    } else {
      // spread-free shadows keep the existing calibration (R7.3 no-regression)
      opts.shadow = {
        type: 'outer',
        color: s.color,
        opacity: SHADOW_OPACITY,
        blur: Math.min(100, round(pxToPt(s.blurPx), 2)),
        offset: Math.min(200, round(pxToPt(s.offsetPx), 2)),
        angle: Math.round(s.angleDeg) % 360,
      };
    }
  }

  let shapeType: PptxGenJS.SHAPE_NAME = 'rect';
  const asymRadii = el.radiiPx !== undefined && el.radiiPx.some((r) => r !== el.radiiPx![0]);
  if (asymRadii) {
    // geometry replaced per-corner by the post-OOXML pass
    const name = `h2p-sp-${ctx.slide}-${ctx.seq++}`;
    opts.objectName = name;
    ctx.patches.push({ kind: 'per-corner', slide: ctx.slide, name, radiiPx: el.radiiPx! });
  } else if (el.isCircle) {
    shapeType = 'ellipse';
  } else if (el.radiusPx > 0.5 && el.rect.w > 0 && el.rect.h > 0) {
    shapeType = 'roundRect';
    // pptxgenjs interprets rectRadius in INCHES:
    //   adj = round(rectRadius * 914400 * 100000 / min(cx, cy))
    // so the px->inch radius yields adj = (radiusPx / minDimPx) * 100000 — exact.
    opts.rectRadius = round(pxToIn(Math.min(el.radiusPx, Math.min(el.rect.w, el.rect.h) / 2)));
  }
  slide.addShape(shapeType, opts);
}

function addText(
  slide: PptxGenJS.Slide,
  el: TextIR,
  faceMap: FaceMap,
  warn: WarningCollector,
  slideNumber: number,
  warnedMonoFamilies: Set<string>
): void {
  const frozen = el.frozenLines === true;
  const runs: PptxGenJS.TextProps[] = el.runs.map((r, i) => {
    let fe = resolveFace(faceMap, r.fontFamily, r.weightNum);
    if (r.monospace) {
      const famLower = r.fontFamily.toLowerCase();
      const mappedExplicitly = Object.keys(faceMap).some((k) => k.toLowerCase() === famLower);
      if (!mappedExplicitly && !MONO_SAFE_FACES.has(famLower)) {
        fe = { face: MONO_FACE, bold: r.weightNum >= 600 };
        if (!warnedMonoFamilies.has(famLower)) {
          warnedMonoFamilies.add(famLower);
          warn.addForSlide(
            slideNumber,
            `monospace font "${r.fontFamily}" is not PPTX-safe — substituted "${MONO_FACE}" to preserve code spacing`
          );
        }
      }
    }
    const o: PptxGenJS.TextPropsOptions = {
      fontFace: fe.face,
      fontSize: round(pxToPt(r.fontSizePx), 2),
      bold: fe.bold,
      italic: r.italic,
      color: r.color,
    };
    if (r.transparency > 0) o.transparency = r.transparency;
    if (r.letterSpacingPx !== 0) o.charSpacing = round(pxToPt(r.letterSpacingPx), 2);
    if (frozen) {
      // frozen lines stay one paragraph: a soft break (<a:br/>) starts each
      // subsequent rendered line so bullets/paragraph props apply only once
      if (i > 0 && el.runs[i - 1].breakLine) o.softBreakBefore = true;
    } else if (r.breakLine) {
      o.breakLine = true;
    }
    return { text: r.text, options: o };
  });

  const opts: PptxGenJS.TextPropsOptions = {
    x: round(pxToIn(el.rect.x)),
    y: round(pxToIn(el.rect.y)),
    w: round(pxToIn(el.rect.w)),
    h: round(pxToIn(el.rect.h)),
    align: el.align,
    valign: el.valign,
    wrap: el.frozenLines === true ? false : true,
    isTextBox: true,
    // pptxgenjs maps the margin array as [left, right, bottom, top]
    // (lIns/rIns/bIns/tIns from margin[0..3], dist/pptxgen.cjs.js genXmlBodyProperties),
    // NOT the CSS [top, right, bottom, left] order that paddingPx carries
    margin: [
      round(pxToPt(el.paddingPx[3]), 2),
      round(pxToPt(el.paddingPx[1]), 2),
      round(pxToPt(el.paddingPx[2]), 2),
      round(pxToPt(el.paddingPx[0]), 2),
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
  slideNumber: number,
  ctx: PatchContext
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

  // rounded-corner handling: full circle -> ellipse mask; partial radius gets
  // a roundRect mask injected by the post-OOXML pass (src/patch-ooxml.ts)
  if (el.radiusPx > 0) {
    const minDim = Math.min(el.rect.w, el.rect.h);
    const isCircle =
      el.radiusPx >= minDim / 2 - 0.5 &&
      Math.abs(el.rect.w - el.rect.h) <= 0.1 * Math.max(el.rect.w, el.rect.h);
    if (isCircle) {
      opts.rounding = true;
    } else if (el.radiusPx > 4) {
      // rounded mask applied by the post-OOXML pass (pptxgenjs cannot express it)
      const name = `h2p-pic-${ctx.slide}-${ctx.seq++}`;
      opts.objectName = name;
      ctx.patches.push({ kind: 'round-image', slide: ctx.slide, name, radiusPx: el.radiusPx });
    }
  }
  if (el.srcRect) {
    // exact browser crop written by the post-OOXML pass (replaces pptxgenjs's own)
    const name = opts.objectName ?? `h2p-pic-${ctx.slide}-${ctx.seq++}`;
    opts.objectName = name;
    ctx.patches.push({ kind: 'src-rect', slide: ctx.slide, name, ...el.srcRect });
  }
  slide.addImage(opts);
  return true;
}

export interface FidelityOptions {
  shadowCal?: ShadowCalibration;
  faceMap?: FaceMap;
}

export async function buildPptx(
  slides: SlideIR[],
  inputHtmlPath: string,
  outputPath: string,
  warn: WarningCollector,
  fidelity?: FidelityOptions
): Promise<ObjectCounts> {
  if (slides.length === 0) throw new Error('No slides extracted — nothing to convert.');

  const cal = fidelity?.shadowCal ?? DEFAULT_SHADOW_CALIBRATION;
  const faceMap = fidelity?.faceMap ?? DEFAULT_FACE_MAP;
  const htmlDir = path.dirname(path.resolve(inputHtmlPath));
  const pptx = new PptxGenJS();

  const wPx = slides[0].widthPx;
  const hPx = slides[0].heightPx;
  pptx.defineLayout({ name: 'html2pptx', width: round(pxToIn(wPx)), height: round(pxToIn(hPx)) });
  pptx.layout = 'html2pptx';

  const counts: ObjectCounts = { text: 0, shape: 0, image: 0, raster: 0 };
  const imageCache = new Map<string, CachedImage | null>();
  const patches: PatchTarget[] = [];
  const warnedMonoFamilies = new Set<string>(); // one substitution warning per family per deck

  slides.forEach((slideIR, idx) => {
    const slideNumber = idx + 1;
    const ctx: PatchContext = { slide: slideNumber, seq: 0, patches };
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

    // R5: a known opaque solid slide background lets us pre-composite alpha
    // fills under shadows; raster or transparent backgrounds do not.
    const solidBg =
      !slideIR.background.needsRaster &&
      slideIR.background.fill &&
      slideIR.background.fill.transparency === 0
        ? slideIR.background.fill
        : undefined;

    // elements in document order = paint order = PPTX z-order
    for (const el of slideIR.elements) {
      switch (el.kind) {
        case 'shape':
          addShape(pptx, slide, el, cal, ctx, solidBg);
          counts.shape++;
          break;
        case 'text':
          addText(slide, el, faceMap, warn, slideNumber, warnedMonoFamilies);
          counts.text++;
          break;
        case 'image':
          if (addImage(slide, el, htmlDir, imageCache, warn, slideNumber, ctx)) counts.image++;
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
  await patchOoxml(outputPath, patches, warn);

  return counts;
}
