/**
 * Intermediate Representation (IR) types shared between the in-page extractor
 * (src/extract.ts, runs inside Chromium) and the Node-side converter
 * (src/convert.ts). All geometry is in CSS pixels, normalized to the slide
 * container's own coordinate system (origin = container top-left, scale = 1).
 */

export interface RectPx {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface FillIR {
  /** 6-char uppercase hex, no '#' */
  color: string;
  /** 0 (opaque) .. 100 (invisible) */
  transparency: number;
}

export interface LineIR {
  widthPx: number;
  color: string;
  transparency: number;
  /** CSS border-style: solid | dashed | dotted */
  style: string;
}

export interface ShadowIR {
  color: string;
  /** 0..1 */
  opacity: number;
  blurPx: number;
  /** distance px (hypot of dx,dy) */
  offsetPx: number;
  /** degrees, 0 = right, clockwise (PPTX convention) */
  angleDeg: number;
}

export interface ShapeIR {
  kind: 'shape';
  rect: RectPx;
  fill?: FillIR;
  line?: LineIR;
  /** averaged corner radius in px (longhands averaged when asymmetric) */
  radiusPx: number;
  /** radius >= min(w,h)/2 and roughly square -> ellipse */
  isCircle: boolean;
  shadow?: ShadowIR;
}

export interface TextRunIR {
  text: string;
  fontFamily: string;
  fontSizePx: number;
  bold: boolean;
  /** numeric CSS font-weight (100..900) — drives light-variant font naming */
  weightNum: number;
  italic: boolean;
  color: string;
  /** 0..100 transparency from rgba alpha */
  transparency: number;
  letterSpacingPx: number;
  /** hard line break after this run (<br>) */
  breakLine?: boolean;
}

export interface TextIR {
  kind: 'text';
  rect: RectPx;
  runs: TextRunIR[];
  align: 'left' | 'center' | 'right' | 'justify';
  valign: 'top' | 'middle' | 'bottom';
  /** null when CSS line-height is 'normal' (omit lineSpacing in PPTX) */
  lineHeightPx: number | null;
  /** element padding in px (text inset) [top, right, bottom, left] */
  paddingPx: [number, number, number, number];
  bullet: boolean;
  bulletType?: 'bullet' | 'number';
  indentLevel?: number;
}

export interface ImageIR {
  kind: 'image';
  rect: RectPx;
  /** resolved URL (file://... for local assets) */
  src: string;
  naturalWidth: number;
  naturalHeight: number;
  /** CSS object-fit: fill | contain | cover | none | scale-down */
  objectFit: string;
  /** effective radius (own or rounded overflow-hidden parent) for warnings */
  radiusPx: number;
}

export interface RasterIR {
  kind: 'raster';
  rect: RectPx;
  /** absolute CSS path (nth-child chain) so Node can re-locate the element */
  cssPath: string;
  reason: string;
  /** filled in by the Node side after element screenshot (base64 PNG) */
  pngBase64?: string;
}

export type ElementIR = ShapeIR | TextIR | ImageIR | RasterIR;

export interface SlideBackgroundIR {
  /** solid color background of the slide container itself */
  fill?: FillIR;
  /** when the container itself paints a gradient: raster the empty container */
  needsRaster: boolean;
  /** CSS path of the container (for the background raster capture) */
  cssPath: string;
  /** filled in by the Node side (base64 PNG of the empty container) */
  pngBase64?: string;
}

export interface SlideIR {
  widthPx: number;
  heightPx: number;
  background: SlideBackgroundIR;
  elements: ElementIR[];
  warnings: string[];
}

/** Arguments passed into the in-page extractor */
export interface ExtractArgs {
  slideSelector: string;
  /** index into querySelectorAll(slideSelector) */
  index: number;
}

export type IterationMode = 'auto' | 'static' | 'stepped';

export interface ConvertOptions {
  input: string;
  output: string;
  mode: IterationMode;
  slideSelector: string;
  stageSelector: string;
  maxSlides?: number;
}

export interface ObjectCounts {
  text: number;
  shape: number;
  image: number;
  raster: number;
}

export interface ConversionReport {
  input: string;
  output: string;
  mode: 'static' | 'stepped';
  slides: number;
  objects: ObjectCounts;
  warnings: string[];
}
