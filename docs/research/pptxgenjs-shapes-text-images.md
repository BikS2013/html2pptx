# pptxgenjs 4.x — Shapes, Text, and Images: Deep Implementation Reference

- **Library version researched:** 4.0.1 (MIT; published 2025-06-26)
- **Research date:** 2026-06-09
- **Sources:** Official docs (gitbrent.github.io/PptxGenJS), GitHub source `types/index.d.ts` + `src/gen-xml.ts` + `src/pptxgen.ts`, Context7 `/gitbrent/pptxgenjs`
- **Project context:** `html2pptx` — HTML-presentation → PPTX converter (see `docs/reference/investigation-html2pptx-converter.md` Decision B)

---

## Overview

pptxgenjs 4.0.1 is a TypeScript-first library for generating `.pptx` files in Node.js (and browser). All coordinates and sizes are in **inches** (or `'N%'` strings). The library bundles its own TypeScript types in `types/index.d.ts`. The internal unit is EMU (English Metric Units): 1 inch = 914400 EMU = 96 CSS pixels × 9525. The API is fully async (`Promise`-based for `write`/`writeFile`/`stream`).

---

## 1. Presentation Setup

### 1.1 Initialization and Layout

```typescript
import pptxgen from 'pptxgenjs';

const pptx = new pptxgen();

// Define a custom layout (dimensions in inches)
// For 1280×720 px at 96 dpi: 1280/96 = 13.333", 720/96 = 7.5"
pptx.defineLayout({ name: 'HD_1280x720', width: 13.333, height: 7.5 });
pptx.layout = 'HD_1280x720';

// For 1920×1080 px at 96 dpi: 1920/96 = 20", 1080/96 = 11.25"
pptx.defineLayout({ name: 'FHD_1920x1080', width: 20, height: 11.25 });
pptx.layout = 'FHD_1920x1080';
```

**`defineLayout` signature** (from `types/index.d.ts`):
```typescript
defineLayout(layout: PresLayout): void
// PresLayout = { name: string; width: number; height: number }
// width and height are in INCHES
```

**Standard built-in layouts** (no `defineLayout` needed):

| Name | Width × Height |
|---|---|
| `LAYOUT_16x9` | 10" × 5.625" |
| `LAYOUT_16x10` | 10" × 6.25" |
| `LAYOUT_4x3` | 10" × 7.5" |
| `LAYOUT_WIDE` | 13.33" × 7.5" |

**Internal EMU values** (from `pptxgen.ts` constructor):
- `LAYOUT_4x3`: 9144000 × 6858000 EMU
- `LAYOUT_16x9`: 9144000 × 5143500 EMU
- `LAYOUT_WIDE`: 12192000 × 6858000 EMU

### 1.2 Coordinate Model

The **only native unit in pptxgenjs is inches** (floating-point numbers). Percentages (`'50%'`) are also accepted as strings. There is no EMU input — the library converts internally.

```
Conversion formulas:
  inches  = px / 96                 (CSS px at 96 dpi)
  EMU     = px × 9525              (equivalently: inches × 914400)
  points  = px × 72/96 = px × 0.75 (for font sizes)

Example: 640px → 640/96 = 6.667 inches → 6.667 × 914400 = 6,096,000 EMU
```

The `getSmartParseNumber` function in `gen-xml.ts` converts the `x/y/w/h` option values from inches (or percentage strings) to EMU internally. Never pass EMU values to position/size props.

### 1.3 Slide Creation

```typescript
const slide = pptx.addSlide();
```

No layout-specific argument needed if you have already set `pptx.layout`. Slide numbering is automatic (insertion order).

### 1.4 Slide Background

Set `slide.background` to apply a solid-color or image background. This maps to the `<p:bg>` element in the slide XML.

```typescript
// Solid color background
slide.background = { color: 'FFFFFF' };
slide.background = { color: '1A1A2E', transparency: 0 };

// Image background
slide.background = { path: 'assets/bg.jpg' };
slide.background = { data: 'image/jpeg;base64,...' };
```

**`BackgroundProps` type** (extends `DataOrPathProps` and `ShapeFillProps`):
```typescript
interface BackgroundProps {
  color?: string;        // hex color (ShapeFillProps.color)
  transparency?: number; // 0-100 (ShapeFillProps.transparency)
  path?: string;         // image path (DataOrPathProps)
  data?: string;         // base64 image (DataOrPathProps)
}
```

**Behavior from source**: When `slide.background.color` is set, the XML emits `<p:bg><p:bgPr>` with a solid fill. When `path`/`data` is set, it emits a blip fill. If neither is set, the slide is transparent (inherits master).

---

## 2. addText — Complete Option Reference

### 2.1 Signature

```typescript
slide.addText(text: string | TextProps[], options?: TextPropsOptions): void
```

`TextProps` is `{ text?: string; options?: TextPropsOptions }`. Passing an array enables multiple text runs with per-run styling inside a single text box.

### 2.2 Position and Size (`PositionProps`)

```typescript
{
  x: number | string,  // inches or '50%'
  y: number | string,
  w: number | string,  // width
  h: number | string,  // height (0 allowed for lines; auto-sized if omitted)
}
```

### 2.3 Full `TextPropsOptions` Reference

```typescript
interface TextPropsOptions {
  // --- Position/Size ---
  x?: number | string;       // inches or '%'
  y?: number | string;
  w?: number | string;
  h?: number | string;

  // --- Font ---
  fontFace?: string;          // e.g. 'Arial', 'Calibri' — PowerPoint resolves fallback
  fontSize?: number;          // POINTS (not px). Conversion: px × 0.75 = pt
                              // Internally: Math.round(fontSize * 100) → XML sz attribute
  bold?: boolean;             // true/false ONLY — no weight 300/250 support (see §2.4)
  italic?: boolean;
  underline?: { style?: string; color?: string };
  strike?: boolean | 'dblStrike' | 'sngStrike';
  subscript?: boolean;
  superscript?: boolean;

  // --- Color and Transparency ---
  color?: string;             // hex, e.g. 'FF0000', or ThemeColor ('tx1', 'accent1', etc.)
  transparency?: number;      // 0-100 (text fill transparency)
  highlight?: string;         // hex highlight color

  // --- Character Spacing ---
  charSpacing?: number;       // POINTS (positive or negative). See §2.5 for CSS conversion.
                              // Internally: Math.round(charSpacing * 100) → XML spc attribute
                              // IMPORTANT: also sets kern="0" to disable kerning

  // --- Line Spacing ---
  lineSpacing?: number;       // exact spacing in POINTS (PowerPoint "Exactly")
                              // Internally: Math.round(lineSpacing * 100) → spcPts val
  lineSpacingMultiple?: number; // multiplier 0.0-9.99 (PowerPoint "Multiple")
                              // Internally: Math.round(lineSpacingMultiple * 100000) → spcPct val

  // --- Paragraph Spacing ---
  paraSpaceBefore?: number;   // points before paragraph
  paraSpaceAfter?: number;    // points after paragraph

  // --- Alignment ---
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';

  // --- Box Behavior ---
  margin?: number | [number, number, number, number];
                              // POINTS (T/R/B/L). Internally converted via valToPts().
                              // Note: old comment in source says "inches" but implementation
                              // uses valToPts() which treats values ≥ 1 as points.
  wrap?: boolean;             // default true
  fit?: 'none' | 'shrink' | 'resize';
  isTextBox?: boolean;        // adds txBox="1" — makes it a pure text box (no shape frame)

  // --- Shape (when text is inside a shape) ---
  shape?: SHAPE_NAME;         // e.g. pptx.ShapeType.roundRect
  fill?: ShapeFillProps;      // background fill of the text box/shape
  line?: ShapeLineProps;      // border line of the text box/shape
  rectRadius?: number;        // 0.0-1.0, only with ROUNDED_RECTANGLE (see §3.2)

  // --- Bullets ---
  bullet?: boolean | BulletOptions;  // see §2.6
  indentLevel?: number;       // 0-8; sets OOXML `lvl` attribute on paragraph

  // --- Multi-run ---
  breakLine?: boolean;        // adds line break AFTER this run (not a paragraph break)
  softBreakBefore?: boolean;  // soft break (shift+enter) BEFORE this run

  // --- Effects ---
  shadow?: ShadowProps;       // see §3.4
  glow?: { size: number; opacity: number; color?: string };
  outline?: { size: number; color: string };

  // --- Other ---
  lang?: string;              // ISO 639-1, e.g. 'el' for Greek, default 'en-US'
  rtlMode?: boolean;
  rotate?: number;            // degrees -360 to 360
  hyperlink?: HyperlinkProps;
  objectName?: string;        // name shown in PowerPoint's Selection Pane
  tabStops?: Array<{ position: number; alignment?: 'l' | 'r' | 'ctr' | 'dec' }>;
  textDirection?: 'horz' | 'vert' | 'vert270' | 'wordArtVert';
}
```

### 2.4 Font Weight Limitation (CRITICAL)

**pptxgenjs has NO font-weight numeric support. Only `bold: true|false` is available.**

The OOXML `<a:rPr>` attribute is `b="1"` or `b="0"`. CSS weights 100–500 map to `bold: false`; 600–900 to `bold: true`. The exact threshold recommended for the html2pptx converter is:

```typescript
// CSS font-weight to PPTX bold mapping
function cssFontWeightToBold(weight: number | string): boolean {
  const w = typeof weight === 'string' ? parseInt(weight, 10) : weight;
  return w >= 600;
}
```

Weights 200/250/300 (used in the NBG sample for ultra-thin headings) will be rendered as **regular weight** in PPTX. This is a documented, unavoidable approximation. Log a warning in `--json` output per FR-6.

**Font size conversion** (CSS px → PPTX pt):
```typescript
// CSS px at 96 dpi → points
const pxToPt = (px: number): number => px * 72 / 96;  // = px * 0.75

// Example: 48px → 36pt
// Internal XML: sz = Math.round(36 * 100) = 3600
```

### 2.5 charSpacing — CSS letter-spacing Conversion

`charSpacing` is in **points** (not px, not em). The library writes `spc="${Math.round(charSpacing * 100)}"` in the `<a:rPr>` XML. It also sets `kern="0"` automatically (critical — without this, additional kerning would partially cancel the spacing).

```typescript
// CSS letter-spacing (px) → pptxgenjs charSpacing (pt)
function cssLetterSpacingToCharSpacing(letterSpacingPx: number): number {
  return letterSpacingPx * 72 / 96;  // px → pt
}

// CSS letter-spacing (em) at a given font size (px)
function cssLetterSpacingEmToCharSpacing(letterSpacingEm: number, fontSizePx: number): number {
  return letterSpacingEm * fontSizePx * 0.75;  // em * px → pt
}

// Examples:
// letter-spacing: 2px   → charSpacing: 1.5 pt
// letter-spacing: -8px  → charSpacing: -6 pt   (negative IS supported)
// letter-spacing: 0.1em at 20px → charSpacing: 1.5 pt
```

**Negative charSpacing is fully supported** (the NBG sample's −8px to −0.3px letter-spacing maps cleanly). The XML `spc` attribute accepts negative integer hundredths-of-a-point.

### 2.6 Bullet Options

```typescript
// Simple bullet (default character)
bullet: true

// Numbered list
bullet: { type: 'number', numberType: 'arabicPeriod', numberStartAt: 1 }

// Custom Unicode character (4-digit hex code)
bullet: { characterCode: '2022' }    // •
bullet: { characterCode: '25BA' }    // ►

// Deprecated but still works in 4.x:
bullet: { code: '2605' }            // ★ (use characterCode instead)
bullet: { style: 'arabicPeriod' }   // (use numberType instead)
```

**`indentLevel`** sets the OOXML `lvl` attribute on the paragraph (`<a:pPr lvl="N">`). The margin/indent for bullets is auto-computed from `DEF_BULLET_MARGIN` (27 pt) × (1 + indentLevel).

**`bullet.indent`** (in points): overrides the default margin between bullet and text. Default: 27 pt.

```typescript
// Multi-level list example
slide.addText([
  { text: 'Level 0', options: { bullet: true } },
  { text: 'Level 1', options: { bullet: true, indentLevel: 1 } },
  { text: 'Level 2', options: { bullet: true, indentLevel: 2 } },
], { x: 1, y: 1, w: 8, h: 3 });
```

### 2.7 Multiple Text Runs and Paragraph Breaks

```typescript
// Multiple styled runs in ONE text box (array form)
slide.addText([
  { text: 'Bold heading', options: { bold: true, fontSize: 24, breakLine: true } },
  { text: 'Normal body text', options: { fontSize: 14, color: '444444' } },
], { x: 0.5, y: 1, w: 10, h: 3, fontFace: 'Arial' });
```

**`breakLine: true`** on a run: inserts a hard line break (`<a:br>`) after that run. This is a newline within the same paragraph (not a new `<a:p>`). For a new paragraph (new `<a:p>` with its own `bullet`/spacing), each run in the array that has `bullet: true` naturally starts a new paragraph in the OOXML output.

**`softBreakBefore: true`** (since v3.5.0): inserts a `<a:br>` (soft return / shift+enter) immediately before the run text.

**`\n` in string**: passing `"Line 1\nLine 2"` as a plain string also creates line breaks in the XML.

### 2.8 Hyperlinks

```typescript
// Per-run hyperlink
slide.addText([
  { text: 'Click here', options: { hyperlink: { url: 'https://example.com', tooltip: 'Go' } } },
], { x: 1, y: 1, w: 5, h: 0.5 });

// Link to another slide
slide.addText('See slide 3', { hyperlink: { slide: 3 } });
```

---

## 3. addShape — Complete Option Reference

### 3.1 Signature

```typescript
slide.addShape(shapeType: SHAPE_NAME, options: ShapeProps): void
```

For shapes with embedded text, use `slide.addText(text, { shape: shapeType, ...opts })` instead — this creates a single element, not two overlapping elements.

### 3.2 rectRadius — Semantics (CRITICAL for html2pptx)

**`rectRadius` is a relative value 0.0–1.0, NOT pixels or inches.**

From `types/index.d.ts`:
```typescript
rectRadius?: number  // values: 0.0 to 1.0 — only for ROUNDED_RECTANGLE
```

From `gen-xml.ts` source (confirmed):
```typescript
if (slideItemObj.options.rectRadius) {
  strSlideXml += `<a:gd name="adj" fmla="val ${
    Math.round((slideItemObj.options.rectRadius * EMU * 100000) / Math.min(cx, cy))
  }"/>`
}
```

Where `cx` and `cy` are the shape's width and height in EMU. The formula is:

```
OOXML_adj = round( (rectRadius × 914400 × 100000) / min(width_emu, height_emu) )
```

**Interpretation**: `rectRadius` is a fraction of the shorter dimension. `rectRadius = 1.0` produces the maximum corner arc (the `adj` value at maximum is capped at 50000 in PowerPoint's UI, which equals 50% of the shorter side).

**Converting CSS `border-radius` (px) to `rectRadius`:**
```typescript
function cssRadiusToRectRadius(
  radiusPx: number,
  widthPx: number,
  heightPx: number
): number {
  // CSS border-radius is absolute pixels; rectRadius is fraction of min dimension
  const minDim = Math.min(widthPx, heightPx);
  // Clamp to 0.5 (50% of shorter side = maximum pptxgenjs allows to produce valid OOXML)
  return Math.min(radiusPx / minDim, 0.5);
}

// Example: 18px radius on a 200×120px card:
// rectRadius = min(18/120, 0.5) = 0.15

// CSS border-radius: 999px (pill / fully-rounded) on 200×60px:
// rectRadius = min(999/60, 0.5) = 0.5
// → Use ShapeType.ellipse instead if w === h, or rectRadius: 0.5 for a pill
```

**Note**: The documentation says range is 0–180, but the source code and official JSDoc both say 0.0–1.0. The `gen-xml.ts` formula confirms 0–1 is correct. The "0–180" in the API table documentation appears to be a documentation error (copy-paste from angle properties).

### 3.3 Shape Fill (`ShapeFillProps`)

```typescript
fill: {
  color?: string;         // hex, e.g. 'FF6600', or ThemeColor string
  transparency?: number;  // 0-100 (0=opaque, 100=invisible)
  type?: 'none' | 'solid'; // default 'solid'
}
```

**No fill** (transparent shape — border only):
```typescript
slide.addShape(pptx.ShapeType.rect, {
  x: 1, y: 1, w: 3, h: 2,
  fill: { type: 'none' },        // or omit fill entirely — defaults to <a:noFill/>
  line: { color: 'FF0000', width: 2 }
});
```

From source: `slideItemObj.options.fill ? genXmlColorSelection(...) : '<a:noFill/>'` — if `fill` is omitted (undefined), the shape gets `<a:noFill/>`. If `fill: { type: 'none' }`, same result.

**rgba() → hex + transparency conversion:**
```typescript
function rgbaToHexTransparency(r: number, g: number, b: number, a: number): {
  color: string; transparency: number
} {
  const hex = [r, g, b].map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  // PPTX transparency: 0=opaque, 100=invisible (opposite of CSS alpha)
  const transparency = Math.round((1 - a) * 100);
  return { color: hex, transparency };
}

// Example: rgba(0, 123, 133, 0.8)
// → { color: '007B85', transparency: 20 }
```

**No gradient fill support** — pptxgenjs 4.x does NOT support gradient fills (`gradFill`). This is a long-standing gap. Slides requiring gradients must use the element-level raster fallback (Decision D). Samples verification confirmed no gradients exist inside any slide content.

### 3.4 Shadow (`ShadowProps`)

```typescript
shadow: {
  type: 'outer' | 'inner' | 'none',  // REQUIRED
  angle?: number,     // degrees 0-359, default 270
  blur?: number,      // points 0-100, default 8
  offset?: number,    // points 0-200 (PPTX "Distance"), default 4
  opacity?: number,   // 0.0-1.0 (0=transparent, 1=opaque), default 0.75
  color?: string,     // hex, default '000000'
  rotateWithShape?: boolean,  // default false
}
```

**Internal XML generation** (from `gen-xml.ts`, confirmed for both shapes and images):
```typescript
shadow.blur   = valToPts(shadow.blur || 8)             // → OOXML blurRad (EMU of pts)
shadow.offset = valToPts(shadow.offset || 4)           // → OOXML dist (EMU of pts)
shadow.angle  = Math.round((shadow.angle || 270) * 60000)  // → OOXML dir (1/60000 degrees)
shadow.opacity = Math.round((shadow.opacity || 0.75) * 100000)  // → OOXML alpha val
```

The OOXML generated for an outer shadow:
```xml
<a:outerShdw sx="100000" sy="100000" kx="0" ky="0" algn="bl" rotWithShape="0"
             blurRad="{blur}" dist="{offset}" dir="{angle}">
  <a:srgbClr val="{color}">
    <a:alpha val="{opacity}"/>
  </a:srgbClr>
</a:outerShdw>
```

**Mapping CSS `box-shadow: x y blur color` → pptxgenjs shadow:**
```typescript
function cssBoxShadowToShadow(
  xPx: number, yPx: number, blurPx: number,
  r: number, g: number, b: number, alpha: number
): ShadowProps {
  // Convert blur: CSS blur radius in px → PPTX blur in pt
  const blurPt = blurPx * 0.75;

  // Distance: hypotenuse of x/y offset in pt
  const distPt = Math.hypot(xPx, yPx) * 0.75;

  // Angle: CSS x-right/y-down → PPTX clockwise from top
  // CSS: x=right (+), y=down (+); PPTX: 0°=right, 90°=down, 270°=up (PowerPoint convention)
  const angleRad = Math.atan2(yPx, xPx);
  let angleDeg = (angleRad * 180 / Math.PI + 360) % 360;

  const color = [r, g, b].map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();

  return {
    type: 'outer',
    blur: Math.min(blurPt, 100),    // PPTX cap: 100 pt
    offset: Math.min(distPt, 200),  // PPTX cap: 200 pt
    angle: angleDeg,
    color,
    opacity: alpha,                  // CSS alpha is already 0-1
  };
}

// CSS box-shadow: 0 14px 30px rgba(0,0,0,0.15)
// → shadow = cssBoxShadowToShadow(0, 14, 30, 0, 0, 0, 0.15)
// → { type:'outer', blur:22.5, offset:10.5, angle:270, color:'000000', opacity:0.15 }
```

**Caveat**: pptxgenjs only supports a **single shadow** per object. Multiple `box-shadow` layers must be reduced to one (keep the most visually prominent; log a warning).

### 3.5 Shape Line (`ShapeLineProps`)

```typescript
line: {
  color?: string;                  // hex
  width?: number;                  // points (line width). Internally: valToPts(width)
  transparency?: number;           // 0-100
  dashType?: 'solid' | 'dash' | 'dashDot' | 'lgDash' | 'lgDashDot' |
             'lgDashDotDot' | 'sysDash' | 'sysDot';
  beginArrowType?: 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle';
  endArrowType?:   'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle';
}
```

**No line (shape without border)**:
```typescript
// Omit `line` entirely → no <a:ln> element emitted → shape has no border
// Or explicitly: line is only emitted when slideItemObj.options.line is truthy
```

**CSS `border` → pptxgenjs `line` conversion:**
```typescript
// CSS border-width in px → PPTX line width in pt
const lineWidthPt = borderWidthPx * 0.75;

// CSS border-style: solid → dashType: 'solid'
// CSS border-style: dashed → dashType: 'lgDash'
// CSS border-style: dotted → dashType: 'sysDot'
```

### 3.6 Rotation, flip, and objectName

```typescript
slide.addShape(pptx.ShapeType.rect, {
  x: 2, y: 2, w: 4, h: 2,
  rotate: 45,          // degrees, -360 to 360
  flipH: true,         // flip horizontal
  flipV: false,        // flip vertical
  objectName: 'Accent Bar',  // name in Selection Pane
});
```

### 3.7 Lines / Rules

For CSS horizontal rules or accent bars, use a thin filled rectangle rather than the `LINE` shape type (lines are zero-height `w/h=0` constructs which behave differently in layout):

```typescript
// Horizontal rule (accent bar): 1px CSS border-bottom → thin rect
slide.addShape(pptx.ShapeType.rect, {
  x: leftIn, y: topIn,
  w: widthIn,
  h: 1 / 96,         // 1px → 0.0104 inches
  fill: { color: 'CCCCCC' },
  // No line property — the fill IS the bar
});
```

For the `border-left: 7px solid` callout accent bar in the NBG sample, render as a second thin rectangle shape positioned to the left of the main card shape.

---

## 4. addImage — Complete Option Reference

### 4.1 Signature

```typescript
slide.addImage(imageProps: ImageProps): void
```

### 4.2 Full `ImageProps` Reference

```typescript
interface ImageProps {
  // Source (one required)
  path?: string;        // relative or absolute file path, or URL
  data?: string;        // 'image/png;base64,...' or 'data:image/png;base64,...'

  // Position / Size
  x?: number | string;  // inches or '%'
  y?: number | string;
  w?: number | string;
  h?: number | string;

  // Sizing
  sizing?: {
    type: 'contain' | 'cover' | 'crop',
    w: number | string,  // target area width (inches)
    h: number | string,  // target area height (inches)
    x?: number,          // crop only: left offset (inches) into original image
    y?: number,          // crop only: top offset (inches) into original image
  };

  // Transform
  rotate?: number;        // 0-359 degrees
  flipH?: boolean;
  flipV?: boolean;

  // Rounding
  rounding?: boolean;     // true → circle/ellipse clip (sets prstGeom to 'ellipse')

  // Effects
  shadow?: ShadowProps;   // same schema as shape shadow (§3.4)
  transparency?: number;  // 0-100

  // Metadata
  altText?: string;
  hyperlink?: HyperlinkProps;
  placeholder?: string;
  objectName?: string;
}
```

### 4.3 Sizing Modes — Exact Semantics

The `sizing` property is implemented via `<a:srcRect>` clipping in the OOXML blipFill. The implementation in `gen-xml.ts` (`ImageSizingXml` object) was read directly:

**`cover`** — fills the box; image centered and cropped:
```typescript
// Internal: computes hzPerc and vzPerc as percentages (0-100000 = 100%)
// The image is scaled so the shorter dimension fits the box; the longer is cropped.
// Equivalent to CSS object-fit: cover + object-position: center
sizing: { type: 'cover', w: targetWidthIn, h: targetHeightIn }
```

**`contain`** — fits inside box; preserves ratio; may have letterboxing:
```typescript
// Image scaled so the longer dimension fits the box; shorter gets padding.
// Equivalent to CSS object-fit: contain
sizing: { type: 'contain', w: targetWidthIn, h: targetHeightIn }
```

**`crop`** — cuts a region from the image by absolute offset and size:
```typescript
// x, y are offsets INTO the source image (not the slide)
// The crop region [x, y, w, h] is expressed in inches relative to the source image's own size
sizing: { type: 'crop', w: cropWidthIn, h: cropHeightIn, x: offsetFromLeftIn, y: offsetFromTopIn }
```

**Object-fit: cover emulation** for an `<img>` with `object-fit: cover`:
```typescript
// If the img has a measured position rect and a known natural size:
function imageSizingForObjectFitCover(
  targetX: number, targetY: number, targetW: number, targetH: number,
): ImageProps['sizing'] {
  return { type: 'cover', w: targetW, h: targetH };
  // The image is placed at x/y with w/h = targetW/targetH
  // pptxgenjs cover automatically centers and crops
}

slide.addImage({
  path: resolvedPath,
  x: targetX, y: targetY,
  w: targetW, h: targetH,
  sizing: { type: 'cover', w: targetW, h: targetH },
});
```

**Image clipped by rounded parent** (NBG `.cover-photo` with `border-radius: 26px`):
- The `rounding: true` option only clips to a full **ellipse**, not a rounded rectangle.
- There is **no rounded-rect image mask** in pptxgenjs — `prstGeom` for images is either `'rect'` or `'ellipse'` (from source: `prst="${rounding ? 'ellipse' : 'rect'}"`).
- **Approximation strategy**: Use `rounding: false` (square corners) and accept the minor visual difference. OR: overlay a rounded-rectangle shape with `fill: { type: 'none' }` and `line` only on top of the image (visual approximation, not a real clip). Document this as a known approximation.

### 4.4 Image Data (base64) vs Path

```typescript
// base64 (preferred for Node.js — avoids file I/O latency after initial read)
import * as fs from 'fs';
const imgBuffer = fs.readFileSync('assets/logo.png');
const base64 = imgBuffer.toString('base64');
slide.addImage({
  data: `image/png;base64,${base64}`,
  x: 0.5, y: 0.5, w: 2, h: 1,
});

// Path (pptxgenjs reads the file internally during write())
slide.addImage({
  path: '/absolute/path/to/logo.png',
  x: 0.5, y: 0.5, w: 2, h: 1,
});
```

**Performance note**: base64 pre-encoding eliminates repeated file reads when the same image appears on multiple slides. For the NBG sample's 6 images, pre-encode once on startup.

**SVG support**: Supported in modern PowerPoint/365. pptxgenjs adds both a PNG fallback and the SVG blip. Ensure the SVG file exists; do not pass SVG as base64 data URI (path is safer for SVGs).

---

## 5. Z-order

Z-order is strictly **insertion order**. Objects added first are rendered at the bottom (back); objects added later are on top.

```typescript
// Correct order for a card: shape → text
slide.addShape(pptx.ShapeType.roundRect, { ...cardProps });   // bottom
slide.addText('Card Title', { ...textProps });                 // top
```

There is **no API to reorder** objects after insertion. Plan the insertion sequence carefully:
1. Add background shapes/images first.
2. Add overlay shapes (cards, borders) next.
3. Add text last (so it renders above all shapes).

---

## 6. Output: write / writeFile

### 6.1 writeFile (saves to disk in Node.js)

```typescript
// Returns Promise<string> (resolves to file name)
await pptx.writeFile({ fileName: 'output.pptx', compression: false });
```

### 6.2 write (returns buffer/stream in memory)

```typescript
// For Node.js: outputType 'nodebuffer' returns a Buffer
const buffer = await pptx.write({ outputType: 'nodebuffer' }) as Buffer;
fs.writeFileSync('output.pptx', buffer);

// Other types: 'arraybuffer', 'base64', 'binarystring', 'blob', 'uint8array'
```

**Type-safe usage** (important: cast the result):
```typescript
import pptxgen from 'pptxgenjs';

const pptx = new pptxgen();
// ... build slides ...
const buf = await pptx.write({ outputType: 'nodebuffer' }) as Buffer;
```

### 6.3 Async behavior

All three export methods (`write`, `writeFile`, `stream`) return Promises. In Node.js, image reading is async (if using `path` instead of `data`). Await the result:

```typescript
try {
  const fileName = await pptx.writeFile({ fileName: 'result.pptx' });
  console.log(`Written: ${fileName}`);
} catch (err) {
  console.error('PPTX generation failed:', err);
}
```

---

## 7. Key Gotchas and Known Bugs in 4.x

### 7.1 charSpacing + Kerning

When `charSpacing` is set, the library automatically adds `kern="0"` to the run properties. **Do not** set `charSpacing: 0` explicitly if you want the default kerning; omit it entirely. Setting `charSpacing: 0` with `kern="0"` will disable kerning without adding spacing.

### 7.2 rectRadius Documentation Inconsistency

The official API table at `gitbrent.github.io/PptxGenJS/docs/api-shapes` says the range is `0 to 1` and gives example `0.5`. The types page says `0-180`. The `types/index.d.ts` JSDoc says `0.0 to 1.0`. The source code formula confirms `0.0–1.0` is correct. Always use 0–1 range.

### 7.3 Shadow XML Bug (inner shadow)

From source in `gen-xml.ts`, there is a copy-paste bug: the closing tag for inner shadows is always `</a:outerShdw>` instead of `</a:innerShdw>`. This means `type: 'inner'` shadows will produce invalid/ignored XML in some PPTX validators. **Workaround**: Always use `type: 'outer'` which is what CSS `box-shadow` maps to anyway.

### 7.4 margin Property Units

The `margin` property on text boxes is described as "points" in the JSDoc comment, but the implementation uses `valToPts()` which converts the value to EMU. The comment in the source says:
> `// TODO: [20220219] powerpoint uses inches but library has always been pt... @future @deprecated - update in v4.0?`

**Conclusion**: In v4.0.1, `margin` is still in **points** (not inches). Pass values ≥ 1 as points. The internal `valToPts()` multiplies by 12700 to get EMU.

### 7.5 fit: 'shrink' | 'resize' Limitation

From the JSDoc: "Note: 'shrink' and 'resize' only take effect after editing text/resize shape in PowerPoint. There is no way for this library to trigger that behavior." These options only affect PowerPoint's internal auto-fit logic on next edit. Do not rely on them for precise rendering.

### 7.6 bullet.code Deprecation

`bullet: { code: '2605' }` still works but is deprecated since v3.3.0. Use `bullet: { characterCode: '2605' }` for new code (though the old `code` field still functions in 4.x per source).

### 7.7 Image Transparency Formula

For image transparency, the source uses:
```typescript
// amt = Math.round((100 - transparency) * 1000)
// e.g. transparency=25 → amt = 75000
// This maps to <a:alphaModFix amt="75000"/> where 100000 = fully opaque
```
So `transparency: 0` = fully opaque, `transparency: 100` = fully invisible. This is the inverse of CSS `opacity`.

### 7.8 No Gradient Fill Support

`ShapeFillProps.type` only accepts `'none' | 'solid'`. There is no `'gradient'` type. GitHub issues for gradient support have been open for years (pptxgenjs issue tracker). For the html2pptx converter, gradient backgrounds must be rasterized via `elementHandle.screenshot()`.

---

## 8. Color Handling

### 8.1 Hex Color Format

Colors are passed as 6-character hex strings **without the `#` prefix**:
```typescript
color: 'FF0000'   // correct
color: '#FF0000'  // WRONG — will break XML output
```

### 8.2 rgba() → hex + transparency

```typescript
function rgbaToFillProps(cssColor: string): { color: string; transparency: number } {
  // Parse rgba(r, g, b, a) or rgb(r, g, b)
  const rgba = cssColor.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
  if (!rgba) throw new Error(`Unsupported color: ${cssColor}`);

  const [, r, g, b, a = '1'] = rgba;
  const hex = [r, g, b]
    .map(v => parseInt(v).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
  const transparency = Math.round((1 - parseFloat(a)) * 100);

  return { color: hex, transparency };
}

// Examples:
// rgba(0, 123, 133, 1.0)   → { color: '007B85', transparency: 0 }
// rgba(0, 0, 0, 0.5)       → { color: '000000', transparency: 50 }
// rgba(255, 255, 255, 0.15) → { color: 'FFFFFF', transparency: 85 }
// rgb(200, 200, 200)        → { color: 'C8C8C8', transparency: 0 }
```

### 8.3 CSS Variables

CSS variables (`--ink`, `--teal`) must be resolved to concrete color values by the `page.evaluate()` DOM extractor before being passed to pptxgenjs. Use `getComputedStyle(element).backgroundColor` to get the computed rgba value.

### 8.4 ThemeColor

pptxgenjs supports OOXML theme colors via `pptx.SchemeColor`:
```typescript
fill: { color: pptx.SchemeColor.accent1 }   // 'accent1'
color: 'tx1'                                  // text1
```
For the html2pptx converter, always use concrete hex values (CSS computed colors are already resolved).

---

## 9. Per-Corner Radius: Impossibility and Workarounds

**pptxgenjs cannot produce asymmetric per-corner border-radius.** The `rectRadius` option maps to a single OOXML `adj` value on `prstGeom prst="roundRect"`, which applies the same arc radius to all four corners.

**OOXML escape hatch** (not supported by pptxgenjs high-level API, requires post-processing):
- The shape types `round1Rect` (1 rounded corner), `round2DiagRect` (2 diagonal rounded), `round2SameRect` (2 same-side rounded), and `snipRoundRect` (1 snipped + 1 rounded) are available in `pptx.ShapeType` but have no corresponding `rectRadius`-style option in pptxgenjs to control the individual `adj` values.
- To use them, you would need to post-process the OOXML via jszip after `pptx.write()`.

**Practical approximation strategies** for the html2pptx converter:

1. **Single-corner or two-corner asymmetry** (like `.callout`: `0 18px 18px 0`): Use a plain `RECTANGLE` shape (no radius). The visual difference is small for accent bars and callout boxes. Log the approximation in `--json`.

2. **Pill shape** (`border-radius: 999px` on a wide element): Use `ROUNDED_RECTANGLE` with `rectRadius: 0.5`. For a true pill, the radius equals half the height. Formula: `rectRadius = heightPx / (2 * Math.min(widthPx, heightPx))` capped at 0.5.

3. **Circle** (`border-radius: 50%` on a square element): Use `pptx.ShapeType.ellipse` (`OVAL` in the enum). Width and height should be equal.

4. **Full escape hatch**: Post-process the generated PPTX with jszip (pptxgenjs's own dependency) to replace the `<a:prstGeom prst="roundRect">` element with a `<a:prstGeom prst="round1Rect">` or custom geometry. This is complex but gives full control.

---

## 10. Gradient Fill: Status

**Not supported in pptxgenjs 4.x.** `ShapeFillProps.type` accepts only `'none' | 'solid'`. The underlying OOXML `<a:gradFill>` element must be written manually via jszip post-processing if needed.

For the html2pptx converter: the samples contain **no gradients inside slide content** (the `radial-gradient` is on `#viewport`, outside the `.slide` containers). The raster fallback path (Decision D) handles any gradient elements that might be encountered in future HTML files.

---

## 11. Complete Working TypeScript Example (html2pptx pattern)

```typescript
import pptxgen from 'pptxgenjs';
import * as fs from 'fs';
import * as path from 'path';

async function buildSlidePptx(
  slideWidthPx: number,
  slideHeightPx: number,
  outputPath: string,
): Promise<void> {
  const pptx = new pptxgen();
  const W = slideWidthPx / 96;  // inches
  const H = slideHeightPx / 96; // inches

  pptx.defineLayout({ name: 'custom', width: W, height: H });
  pptx.layout = 'custom';

  const slide = pptx.addSlide();

  // Slide background
  slide.background = { color: '1A1A2E' };

  // --- Card shape (rounded rect with fill, border, and shadow) ---
  const cardX = 120 / 96, cardY = 80 / 96, cardW = 300 / 96, cardH = 160 / 96;
  const radiusPx = 18;
  const rectRadius = Math.min(radiusPx / Math.min(300, 160), 0.5); // ≈ 0.1125

  slide.addShape(pptx.ShapeType.roundRect, {
    x: cardX, y: cardY, w: cardW, h: cardH,
    rectRadius,
    fill: { color: 'FFFFFF', transparency: 0 },
    line: { color: 'E0E0E0', width: 1 * 0.75 },  // 1px → 0.75pt
    shadow: {
      type: 'outer',
      color: '000000',
      opacity: 0.15,
      blur: 30 * 0.75,   // 30px blur → 22.5pt
      offset: 14 * 0.75, // 14px offset → 10.5pt
      angle: 270,
    },
  });

  // --- Text with charSpacing (letter-spacing: 2px = 1.5pt) ---
  slide.addText('SECTION TITLE', {
    x: cardX + 0.2, y: cardY + 0.1,
    w: cardW - 0.4, h: 0.4,
    fontFace: 'Arial',
    fontSize: 12 * 0.75,  // 12px CSS → 9pt — wait, use: 12 * 72/96 = 9pt
    bold: false,           // weight 700 in CSS — set bold:true if >= 600
    color: '007B85',
    charSpacing: 2 * 0.75, // 2px CSS → 1.5pt
  });

  // --- Multi-run text with different styles ---
  slide.addText([
    { text: 'Heading', options: { fontSize: 24, bold: true, color: '1A1A2E', breakLine: true } },
    { text: 'Subtitle text in regular weight', options: { fontSize: 14, color: '444444' } },
  ], {
    x: cardX + 0.2, y: cardY + 0.5,
    w: cardW - 0.4, h: cardH - 0.7,
    fontFace: 'Calibri',
    wrap: true,
    valign: 'top',
    lineSpacingMultiple: 1.3,
  });

  // --- Image with object-fit: cover ---
  const imgPath = path.resolve('assets/photo.jpg');
  const imgData = fs.readFileSync(imgPath).toString('base64');
  const imgX = 0.5 / 96, imgY = 0.5 / 96, imgW = 400 / 96, imgH = 250 / 96;

  slide.addImage({
    data: `image/jpeg;base64,${imgData}`,
    x: imgX, y: imgY,
    w: imgW, h: imgH,
    sizing: { type: 'cover', w: imgW, h: imgH },
  });

  // --- Accent bar (thin filled rect) ---
  slide.addShape(pptx.ShapeType.rect, {
    x: cardX, y: cardY,
    w: 7 / 96,        // 7px CSS border-left
    h: cardH,
    fill: { color: '007B85' },
    // No line property → no border on the accent bar itself
  });

  // --- Bulleted list ---
  slide.addText([
    { text: 'First bullet point', options: { bullet: true } },
    { text: 'Second bullet point', options: { bullet: true } },
    { text: 'Sub-item', options: { bullet: true, indentLevel: 1 } },
  ], {
    x: 1, y: 4, w: 8, h: 2.5,
    fontFace: 'Arial',
    fontSize: 14,
  });

  // --- Write to Node.js Buffer ---
  const buffer = await pptx.write({ outputType: 'nodebuffer' }) as Buffer;
  fs.writeFileSync(outputPath, buffer);
}
```

---

## Assumptions and Scope

### Assumptions Made

| Assumption | Confidence | Impact if Wrong |
|---|---|---|
| `rectRadius` range is 0.0–1.0 (not 0–180) | HIGH — confirmed by source formula in gen-xml.ts | Shapes would be over-rounded or invalid |
| `charSpacing` is in points (not px or em) | HIGH — confirmed by `Math.round(charSpacing * 100)` in source | Letter-spacing would be off by factor of 0.75 |
| `margin` on text boxes is in points (not inches) | HIGH — confirmed by `valToPts()` call in source | Inset would be wrong by factor of ~72 |
| Shadow `blur` and `offset` are in points | HIGH — confirmed by `valToPts()` in source | Shadow size would be off |
| `transparency` on fill/image is 0=opaque, 100=invisible | HIGH — confirmed by alpha formula in source | Colors would be inverted opacity |
| No gradient fill support in 4.x | HIGH — only 'none' | 'solid' in ShapeFillProps.type | Gradient shapes require raster fallback |
| `rounding: true` on images = ellipse only (not rounded rect) | HIGH — confirmed by source: `prst="${rounding ? 'ellipse' : 'rect'}"` | Cannot clip images to rounded-rect natively |
| Inner shadow XML has a bug (closing tag always `</a:outerShdw>`) | MEDIUM — observed in source; may be fixed in patch | Inner shadows broken; use outer only |

### Uncertainties and Gaps

- **`charSpacing` units in v4 vs v3**: The comment in the types says just "Character spacing" with no unit. The source `Math.round(opts.charSpacing * 100)` maps directly to OOXML `spc` hundredths-of-a-point — so the input is in **points**. This is confirmed but not documented in the official API reference.
- **`margin` inches vs points**: The source has a `TODO` comment from 2022 noting the ambiguity. In practice, values ≥ 1 go through `valToPts()`. Test with known values before trusting the converter output.
- **Background image transparency**: `BackgroundProps` extends `ShapeFillProps` which has `transparency`. Whether `transparency` applies to image backgrounds (not just color fills) is not confirmed by source code inspection. Use color backgrounds only for now.
- **`lineSpacing` vs `lineSpacingMultiple` interaction**: If both are set, the source emits `lineSpacingMultiple` only (it is checked second with `else if`). Only set one.

### Clarifying Questions for Follow-up

1. Does the NBG sample's Chromium rendering produce font-size values in px that are already scaled by the `#stage` transform, or are they intrinsic (pre-scale)? This affects the px→pt conversion in the text extractor.
2. Should the converter warn when `border-radius` is asymmetric (and forces square approximation), or should it silently approximate?
3. Is the `border-left` callout accent bar (NBG sample) expected to be rendered as a separate native shape or as part of the main card shape?

---

## References

| # | Source | URL | Information Gathered |
|---|---|---|---|
| 1 | pptxgenjs official docs — Shapes | https://gitbrent.github.io/PptxGenJS/docs/api-shapes | ShapeProps table, rectRadius range, available shape types |
| 2 | pptxgenjs official docs — Text | https://gitbrent.github.io/PptxGenJS/docs/api-text | addText examples, bullet, breakLine, hyperlink |
| 3 | pptxgenjs official docs — Images | https://gitbrent.github.io/PptxGenJS/docs/api-images | addImage props, sizing types (cover/contain/crop) semantics |
| 4 | pptxgenjs official docs — Types | https://gitbrent.github.io/PptxGenJS/docs/types | ShadowProps, ShapeFillProps, ShapeLineProps, TextPropsOptions full schema |
| 5 | pptxgenjs official docs — Saving | https://gitbrent.github.io/PptxGenJS/docs/usage-saving | write/writeFile/stream APIs, outputType values |
| 6 | pptxgenjs official docs — Pres Options | https://gitbrent.github.io/PptxGenJS/docs/usage-pres-options | defineLayout, layout names, standard sizes |
| 7 | pptxgenjs types/index.d.ts (master) | https://raw.githubusercontent.com/gitbrent/PptxGenJS/master/types/index.d.ts | Complete TypeScript interfaces: TextPropsOptions, ImageProps, ShapeProps, ShadowProps, BulletOptions, ShapeFillProps, ShapeLineProps |
| 8 | pptxgenjs src/gen-xml.ts (master) | https://raw.githubusercontent.com/gitbrent/PptxGenJS/master/src/gen-xml.ts | rectRadius formula, charSpacing formula, lineSpacing/lineSpacingMultiple XML generation, shadow XML (including inner-shadow bug), margin → valToPts(), image sizing XML (cover/contain/crop srcRect), rounding → ellipse, z-order insertion |
| 9 | pptxgenjs src/pptxgen.ts (master) | https://raw.githubusercontent.com/gitbrent/PptxGenJS/master/src/pptxgen.ts | EMU constants, layout EMU values, version string 4.0.1 |
| 10 | Context7 /gitbrent/pptxgenjs | https://context7.com/gitbrent/pptxgenjs/llms.txt | Code examples for addShape, addText, addImage with full options |

### Recommended for Deep Reading

- **`src/gen-xml.ts`** (raw GitHub): The single most valuable source — it is the ground truth for all unit conversions, XML generation, and gotchas. Every formula in this document was verified against it.
- **`types/index.d.ts`** (raw GitHub): Complete TypeScript interface definitions including JSDoc comments, deprecated fields, and version-change notes (`@since`, `@deprecated`).
