# DOM Measurement & Style Extraction Patterns in Headless Chromium (Playwright)

- **Date:** 2026-06-09
- **Depth:** High — implementation-level with working TypeScript/JS snippets
- **Project root:** `/Users/giorgosmarinos/office-and-personal/html2pptx`
- **Feeds into:** `docs/reference/investigation-html2pptx-converter.md` Decision C (in-page `page.evaluate` walk)

---

## Overview

This document covers every DOM measurement and style-extraction technique needed to
implement the `html2pptx` in-page scene-graph extractor: element visibility, geometry
normalization across scaled containers, text-run extraction, shape style parsing
(background, border, border-radius, box-shadow), image handling, slide enumeration for
both static and JS-driven slideshows, and element-screenshot fallback. All snippets are
designed to run inside `page.evaluate()` and return plain JSON (structured-clone safe).

---

## Key Concepts

- **`getBoundingClientRect()`** returns the element's rendered border-box in viewport
  coordinates (post-transform, including ancestor transforms). When an ancestor has
  `transform: scale(s)`, the rect dimensions already reflect the scaled size.
- **`offsetWidth` / `offsetHeight`** return the element's layout dimensions before any
  ancestor transform is applied — the "logical" CSS width/height.
- **`getComputedStyle(el)`** returns resolved values: unitless numbers resolved to px,
  CSS variables resolved, shorthands expanded. Color values always serialize as `rgb(R,G,B)`
  or `rgba(R,G,B,A)` (legacy comma syntax) in Chromium.
- **`Range.getClientRects()`** returns one `DOMRect` per line box of a text range — the
  correct API for measuring per-line text bounds.
- **`document.fonts.ready`** is a Promise that resolves after all fonts used on the page
  have loaded and the layout has stabilized. Always await it before measuring.
- **Scale normalization:** for a scaled container (NBG `#stage`), the ratio
  `container.getBoundingClientRect().width / container.offsetWidth` gives the effective
  CSS transform scale, allowing all measured rects to be "unscaled" back to native
  slide coordinates.

---

## Installation / Setup

```typescript
// Playwright page setup before measuring any slide
import { chromium } from 'playwright';

const browser = await chromium.launch({ headless: true });
const page = await browser.newPage();

// Viewport must be at least as large as the slide (1920×1080 for NBG)
// deviceScaleFactor: 1 prevents HiDPI doubling of element screenshot pixel density
await page.setViewportSize({ width: 1920, height: 1080 });
// OR for the generic 1280×720 sample: { width: 1280, height: 720 }

await page.goto(`file://${absoluteHtmlPath}`);

// Wait for fonts to stabilize before any getBoundingClientRect measurement
await page.evaluate(() => document.fonts.ready);
```

---

## Core Features

### 1. Visibility Detection

An element is considered invisible (and must be skipped in the scene graph) when any of
these conditions is true:

| Condition | API to check |
|---|---|
| `display: none` on self or ancestor | `getComputedStyle(el).display === 'none'` — but this only checks the element itself, not ancestors. Use `getBoundingClientRect()` which returns a zero-size rect if any ancestor hides it |
| `visibility: hidden` | `getComputedStyle(el).visibility === 'hidden'` — does NOT hide descendants with `visibility: visible` explicitly set |
| `opacity: 0` | `getComputedStyle(el).opacity === '0'` — check numeric value, not string identity |
| Zero dimensions | `rect.width === 0 && rect.height === 0` after `getBoundingClientRect()` |
| Clipped out by `overflow: hidden` ancestor | If the element's rect does not intersect the slide container's rect |

```typescript
// In-page evaluate — complete visibility check
function isVisible(el: Element, slideRect: DOMRect): boolean {
  const cs = window.getComputedStyle(el);
  if (cs.display === 'none') return false;
  if (cs.visibility === 'hidden') return false;
  if (parseFloat(cs.opacity) === 0) return false;

  const rect = el.getBoundingClientRect();
  if (rect.width === 0 && rect.height === 0) return false;

  // Overlap check: element must intersect the slide container's rect
  if (rect.right <= slideRect.left || rect.left >= slideRect.right) return false;
  if (rect.bottom <= slideRect.top || rect.top >= slideRect.bottom) return false;

  return true;
}
```

**Critical note on `display:none` and ancestors:** `getComputedStyle(el).display` reflects
the element's own computed display including CSS inheritance, but it does NOT walk up the
ancestor chain to detect a parent with `display:none`. The reliable shortcut is that
`getBoundingClientRect()` returns a zero-size rect `{width:0, height:0, top:0, ...}` for
hidden subtrees — use this as the primary zero-size guard.

**`overflow: hidden` clipping:** Elements inside a container with `overflow:hidden` that
scroll out of view (or are absolutely positioned outside the container) will still return
non-zero rects from `getBoundingClientRect()` — Chromium does not clip the rect. Use the
slide-container intersection check above to detect fully-clipped elements. For partial
clipping, the element should still be emitted (it is visible in the slide's rendered area).

---

### 2. Element Classification: Shape vs Text Box vs Image

Walk the slide subtree depth-first and classify each element node. The logic below covers
both sample files.

```typescript
type NodeKind = 'shape' | 'textbox' | 'image' | 'skip';

function classifyElement(el: Element): NodeKind {
  const tag = el.tagName.toLowerCase();

  // <img> always becomes a PPTX picture object
  if (tag === 'img') return 'image';

  const cs = window.getComputedStyle(el);
  const bg = cs.backgroundColor;
  const bgImage = cs.backgroundImage;
  const border = cs.borderTopWidth; // px
  const shadow = cs.boxShadow;

  // Determine if this element contributes a visible background/border/shadow
  const hasBackground =
    bg !== '' && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent';
  const hasBorder =
    parseFloat(border) > 0 && cs.borderTopStyle !== 'none';
  const hasShadow = shadow !== '' && shadow !== 'none';
  const hasBgImage = bgImage !== '' && bgImage !== 'none';
  const isShape = hasBackground || hasBorder || hasShadow || hasBgImage;

  // Determine if element has direct text content (text nodes as direct children)
  const hasDirectText = Array.from(el.childNodes).some(
    (n) => n.nodeType === Node.TEXT_NODE && n.textContent!.trim().length > 0
  );

  if (isShape) return 'shape'; // shape may also hold text — emit shape + text separately
  if (hasDirectText) return 'textbox';

  return 'skip'; // layout container with no own visual contribution
}
```

**Key design decision:** An element that is BOTH a shape (has background/border) AND
contains text should emit TWO PPTX primitives in z-order: shape first, then a text box at
the same position. This is the standard PowerPoint model. The text box uses the element's
own padding as the inset (`inset` option in pptxgenjs).

---

### 3. TEXT Extraction

#### 3.1 Block-level text grouping

For each block-level element that holds text, collect all text content as a single PPTX
text array with multiple runs (one run per inline span/b/em/strong with its own styles).

```typescript
interface TextRun {
  text: string;
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  color: string;       // hex '#RRGGBB'
  charSpacingPt: number;
  lineHeightPx: number;
  align: 'left' | 'center' | 'right' | 'justify';
  textTransform: string;
}

function extractTextRuns(blockEl: Element): TextRun[] {
  const runs: TextRun[] = [];
  const walker = document.createTreeWalker(blockEl, NodeFilter.SHOW_TEXT);

  let node: Node | null;
  while ((node = walker.nextNode()) !== null) {
    const textNode = node as Text;
    const raw = textNode.textContent ?? '';
    const trimmed = raw.trim();
    if (!trimmed) continue;

    // The closest block ancestor of the text node carries the computed style
    const parent = textNode.parentElement!;
    const cs = window.getComputedStyle(parent);

    // Apply text-transform in the extractor (innerText does NOT apply transforms)
    let text = trimmed;
    const transform = cs.textTransform;
    if (transform === 'uppercase') text = text.toUpperCase();
    else if (transform === 'lowercase') text = text.toLowerCase();
    else if (transform === 'capitalize') {
      text = text.replace(/\b\w/g, (c) => c.toUpperCase());
    }

    runs.push({
      text,
      fontFamily: parsePrimaryFont(cs.fontFamily),
      fontSizePt: pxToPt(parseFloat(cs.fontSize)),
      bold: parseInt(cs.fontWeight, 10) >= 600,
      italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
      color: rgbToHex(cs.color),
      charSpacingPt: pxToPt(parseFloat(cs.letterSpacing) || 0),
      lineHeightPx: resolveLineHeight(cs),
      align: cs.textAlign as TextRun['align'],
      textTransform: transform,
    });
  }
  return runs;
}
```

#### 3.2 Font family parsing

`getComputedStyle(el).fontFamily` returns the full font-family stack as a comma-separated
string, e.g. `"Aptos, Inter, -apple-system, BlinkMacSystemFont, \"Segoe UI\", Helvetica, Arial, sans-serif"`.
Extract only the **first** token (which is what the browser used):

```typescript
function parsePrimaryFont(fontFamilyStack: string): string {
  // Split on comma, trim whitespace and quotes
  const first = fontFamilyStack.split(',')[0].trim().replace(/^["']|["']$/g, '');
  // Strip CSS generic keywords if they are first (rare, only if no named font)
  const generics = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);
  if (generics.has(first.toLowerCase())) return 'Arial'; // safe PPTX fallback
  return first; // e.g. "Aptos", "Inter", "Segoe UI"
}
```

**Uncertainty:** Chromium on macOS may substitute `Aptos` with a system fallback if the
font is not installed. `document.fonts.check('1em Aptos')` can detect this but does not
affect the extraction — we write the measured font name regardless (per Assumption A-6).

#### 3.3 Line-height resolution

`getComputedStyle(el).lineHeight` returns the RESOLVED value in px for all cases EXCEPT
when the computed value is `normal`. When it is `normal`, the browser's actual line height
is approximately `1.2 × fontSize`, but the exact value depends on the font's built-in
metrics and cannot be queried directly. Use the `normal` sentinel and let pptxgenjs omit
`lineSpacing` (which defaults to normal spacing).

```typescript
function resolveLineHeight(cs: CSSStyleDeclaration): number {
  const lh = cs.lineHeight;
  if (lh === 'normal') {
    // Best approximation: 1.2 × font-size
    return parseFloat(cs.fontSize) * 1.2;
  }
  return parseFloat(lh); // already in px when resolved
}

// Conversion for pptxgenjs: lineSpacing is in points
function lineHeightToPt(lineHeightPx: number): number {
  return pxToPt(lineHeightPx);
}

function pxToPt(px: number): number {
  return px * 0.75; // 1px = 0.75pt at 96dpi (96px/in ÷ 72pt/in)
}
```

#### 3.4 Text bounds via Range.getClientRects

For determining the exact bounding box of a text block (for positioning in PPTX), use the
block element's own `getBoundingClientRect()`. `Range.getClientRects()` is most useful
when you need **per-line** bounds (e.g., to detect multi-line text blocks). In most cases
for PPTX, the block element's bounding rect is sufficient:

```typescript
// Get the bounding rect of a text block element
const blockRect = blockEl.getBoundingClientRect();
// Normalize to slide coordinates (see Section 4 below)
```

For inline elements whose exact character-level bounds are needed, `Range.getClientRects()`
provides one rect per line fragment:

```typescript
function getTextNodeLineRects(textNode: Text): DOMRect[] {
  const range = document.createRange();
  range.selectNodeContents(textNode);
  return Array.from(range.getClientRects());
  // Returns one DOMRect per wrapped line — useful for detecting actual line count
  // and for multi-column text that wraps differently than the parent block
}
```

**Practical note:** `Range.getClientRects()` on a text node returns rects in the page's
coordinate system (same as `getBoundingClientRect()`), so the same scale normalization
applies.

#### 3.5 List items (ul/ol) and ::marker

List items (`<li>`) have `display: list-item` and render a `::marker` pseudo-element.
Detect them via `getComputedStyle(el).display === 'list-item'`.

```typescript
function isListItem(el: Element): boolean {
  return window.getComputedStyle(el).display === 'list-item';
}

function getListType(listEl: Element): 'bullet' | 'number' {
  const tag = listEl.closest('ol') ? 'number' : 'bullet';
  return tag;
}

function getListDepth(el: Element): number {
  let depth = 0;
  let parent = el.parentElement;
  while (parent) {
    if (parent.tagName === 'UL' || parent.tagName === 'OL') depth++;
    parent = parent.parentElement;
  }
  return Math.max(0, depth - 1); // root list = indentLevel 0
}
```

The `::marker` content is NOT accessible via `textContent` on the `<li>` element — it is
a pseudo-element. In PPTX, list bullets are rendered by pptxgenjs when `bullet: true` is
set on the text run, so the extractor should NOT include the marker character in the text
string.

To read the marker's computed content (for custom bullet characters):
```typescript
const markerContent = window.getComputedStyle(liEl, '::marker').content;
// Returns e.g. '"• "', '"1. "', '"- "' or 'none'
```

---

### 4. Geometry Normalization

#### 4.1 Scale neutralization for transformed ancestors (NBG #stage)

The NBG sample uses `transform: translate(Xpx, Ypx) scale(s)` on `#stage` with
`transform-origin: 0 0`. This means all `getBoundingClientRect()` calls on child elements
return values already scaled by `s`. To recover native slide coordinates (1920×1080 px):

```typescript
function computeScaleAndOffset(container: Element): {
  scaleX: number;
  scaleY: number;
  originX: number;
  originY: number;
} {
  const rect = container.getBoundingClientRect();
  // offsetWidth/offsetHeight are layout dimensions — unaffected by transforms
  const scaleX = rect.width / (container as HTMLElement).offsetWidth;
  const scaleY = rect.height / (container as HTMLElement).offsetHeight;
  return {
    scaleX,
    scaleY,
    originX: rect.left,
    originY: rect.top,
  };
}

function normalizeRect(
  rect: DOMRect,
  container: { scaleX: number; scaleY: number; originX: number; originY: number }
): { x: number; y: number; w: number; h: number } {
  return {
    x: (rect.left - container.originX) / container.scaleX,
    y: (rect.top - container.originY) / container.scaleY,
    w: rect.width / container.scaleX,
    h: rect.height / container.scaleY,
  };
}
```

**Why this works generically:** If no transform is applied, `rect.width === offsetWidth`
and `scaleX === 1`. For any scale transform, the ratio recovers the logical CSS
coordinates without needing to parse the `transform` CSS value string.

**Important caveat:** `offsetWidth` returns `0` for elements with `display:none`. Since
the NBG `#stage` is always visible (it is the container, not a hidden slide), this is safe.
However, if you are trying to normalize against a hidden element, show it first.

#### 4.2 Border-box coordinates for PPTX shapes

`getBoundingClientRect()` already returns the border-box (including border width). With
`box-sizing: border-box` (set globally in both samples via `* { box-sizing: border-box; }`),
the element's CSS `width`/`height` equals its border-box width/height. PPTX shape
geometry should be the border-box rect — no adjustment needed.

```typescript
// After normalizeRect(), x/y/w/h are the PPTX shape coordinates in slide px
// Convert to inches for pptxgenjs: pxToIn(x), pxToIn(y), etc.
function pxToIn(px: number): number {
  return px / 96; // 96 CSS px per inch
}
```

#### 4.3 devicePixelRatio considerations

For `page.evaluate()` measurements, `devicePixelRatio` does NOT affect the values returned
by `getBoundingClientRect()` or `getComputedStyle()`. These APIs always return CSS pixel
values. `devicePixelRatio` only affects the pixel density of screenshots (element/page
screenshots), not DOM measurements.

For **element screenshots**, a `deviceScaleFactor` of 1 (set at browser launch) prevents
the screenshot buffer from being double-sized on HiDPI displays, ensuring the captured
bitmap aligns 1:1 with the DOM measurements.

---

### 5. Shape Style Extraction

#### 5.1 Background color (rgba parse)

Chromium always serializes `background-color` as `rgb(R, G, B)` or `rgba(R, G, B, A)`.

```typescript
function parseRgb(cssColor: string): { r: number; g: number; b: number; a: number } | null {
  // Matches both rgb(...) and rgba(...)
  const m = cssColor.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
  if (!m) return null;
  return {
    r: parseInt(m[1], 10),
    g: parseInt(m[2], 10),
    b: parseInt(m[3], 10),
    a: m[4] !== undefined ? parseFloat(m[4]) : 1,
  };
}

function rgbToHex(cssColor: string): string {
  const c = parseRgb(cssColor);
  if (!c) return '000000';
  return [c.r, c.g, c.b]
    .map((v) => v.toString(16).padStart(2, '0'))
    .join('');
}

// pptxgenjs transparency: 0 = opaque, 100 = fully transparent
function alphaToTransparency(alpha: number): number {
  return Math.round((1 - alpha) * 100);
}
```

#### 5.2 Background image detection

```typescript
function getBackgroundImageType(bgImage: string): 'none' | 'url' | 'gradient' {
  if (bgImage === 'none' || bgImage === '') return 'none';
  if (bgImage.startsWith('url(')) return 'url';
  if (bgImage.includes('gradient')) return 'gradient';
  return 'none'; // ignore other CSS image functions (conic-gradient, etc.)
}
```

- `'url'` — treat the element as a background image source (extract URL, resolve relative path)
- `'gradient'` — flag for element-level raster fallback (Decision D)
- Note: in both project samples, no gradients appear inside slide containers (the only
  `radial-gradient` is on `#viewport`, outside the slide subtree)

#### 5.3 Border extraction

```typescript
interface BorderStyle {
  width: number;    // px
  color: string;    // hex
  style: string;    // 'solid' | 'dashed' | 'dotted' | 'none'
}

function extractBorders(cs: CSSStyleDeclaration): {
  top: BorderStyle; right: BorderStyle; bottom: BorderStyle; left: BorderStyle;
  isUniform: boolean;
} {
  const sides = ['top', 'right', 'bottom', 'left'] as const;
  const borders = Object.fromEntries(
    sides.map((s) => [
      s,
      {
        width: parseFloat(cs.getPropertyValue(`border-${s}-width`) || '0'),
        color: rgbToHex(cs.getPropertyValue(`border-${s}-color`) || 'rgb(0,0,0)'),
        style: cs.getPropertyValue(`border-${s}-style`) || 'none',
      } as BorderStyle,
    ])
  ) as Record<typeof sides[number], BorderStyle>;

  const isUniform =
    sides.every((s) => borders[s].width === borders.top.width) &&
    sides.every((s) => borders[s].color === borders.top.color) &&
    sides.every((s) => borders[s].style === borders.top.style);

  return { ...borders, isUniform };
}
```

**The `.callout` case (`border-left: 7px solid var(--bright)`):** This has `border-left`
only — `isUniform` will be false. The recommended approximation is to emit the main shape
as a square/rectangle (no border line) and render the left accent bar as a separate thin
filled `RECTANGLE` shape positioned `{x: shape.x, y: shape.y, w: 7/96 in, h: shape.h}`.
This is fully native — no raster needed.

#### 5.4 Border-radius (per-corner, px and %)

```typescript
interface CornerRadii {
  topLeft: number; topRight: number; bottomRight: number; bottomLeft: number;
  isUniform: boolean;
  averagePx: number;
}

function extractBorderRadius(cs: CSSStyleDeclaration, elWidth: number, elHeight: number): CornerRadii {
  function resolveRadius(val: string): number {
    if (val.endsWith('%')) {
      // CSS border-radius percentages are relative to the element's dimensions
      // For the horizontal radius, it's relative to width; vertical to height
      // getComputedStyle resolves border-radius percentages as px strings in Chromium
      // so this branch is only hit if we read the shorthand before resolution
      return (parseFloat(val) / 100) * Math.min(elWidth, elHeight) / 2;
    }
    return parseFloat(val) || 0;
  }

  // Chromium resolves all border-radius values to px in getComputedStyle longhand
  const tl = resolveRadius(cs.borderTopLeftRadius);
  const tr = resolveRadius(cs.borderTopRightRadius);
  const br = resolveRadius(cs.borderBottomRightRadius);
  const bl = resolveRadius(cs.borderBottomLeftRadius);

  const isUniform = tl === tr && tr === br && br === bl;
  const averagePx = (tl + tr + br + bl) / 4;

  return { topLeft: tl, topRight: tr, bottomRight: br, bottomLeft: bl, isUniform, averagePx };
}
```

**Special cases:**
- `border-radius: 999px` (pills): produces a radius larger than `height/2`. Chromium
  clamps it at layout time so `getComputedStyle` returns the clamped value. If the
  computed radius ≥ `min(width,height)/2`, treat it as a pill/oval.
- `border-radius: 50%` (circles): Chromium resolves this to `width/2` px and `height/2` px.
  If `width ≈ height`, emit as `OVAL` shape; otherwise emit as `ROUNDED_RECTANGLE` with
  `rectRadius` clamped at 0.5 (pptxgenjs limit is 0..0.5 of the shorter dimension).
- **Asymmetric radius** (`.callout: 0 18px 18px 0`): `isUniform === false`. Use
  `averagePx` as the uniform approximation, or use pptxgenjs raw-OOXML escape hatch for
  exact per-corner via `custGeom`. For v1, the approximation is documented.

**pptxgenjs `rectRadius` unit:** pptxgenjs `rectRadius` is a fraction of the shape's
shorter dimension — NOT absolute px. Convert with:
```typescript
function pxToRectRadius(radiusPx: number, shapeW: number, shapeH: number): number {
  const shorter = Math.min(shapeW, shapeH);
  return Math.min(radiusPx / shorter, 0.5); // cap at 0.5
}
```

#### 5.5 Box-shadow parsing

CSS `box-shadow` format: `[inset] <offset-x> <offset-y> [<blur-radius>] [<spread-radius>] <color>`

```typescript
interface PptxShadow {
  type: 'outer';
  color: string;   // hex without '#'
  opacity: number; // 0..100
  blur: number;    // points
  offset: number;  // points — distance from element
  angle: number;   // degrees — direction the shadow is cast
}

function parseBoxShadow(boxShadow: string): PptxShadow | null {
  if (!boxShadow || boxShadow === 'none') return null;

  // Take only the first shadow layer (pptxgenjs supports one outer shadow)
  // Split on ',' but not inside color functions
  const firstShadow = boxShadow.split(/,(?![^(]*\))/)[0].trim();
  if (firstShadow.includes('inset')) return null; // inset shadows not mappable

  // Parse tokens: colors can be rgb(...) or rgba(...)
  // Strategy: extract color first, then parse remaining length tokens
  const colorMatch = firstShadow.match(/rgba?\([^)]+\)/);
  const colorStr = colorMatch ? colorMatch[0] : '#000000';
  const colorHex = rgbToHex(colorStr);
  const alpha = parseRgb(colorStr)?.a ?? 1;

  const lengthsStr = firstShadow.replace(/rgba?\([^)]+\)/, '').trim();
  const lengths = lengthsStr.split(/\s+/).map((v) => parseFloat(v)).filter((v) => !isNaN(v));

  const offsetX = lengths[0] ?? 0; // px
  const offsetY = lengths[1] ?? 0; // px
  const blur = lengths[2] ?? 0;    // px (spread at index 3 ignored — no pptx equivalent)

  // pptxgenjs shadow angle: 0 = right, going clockwise.
  // CSS box-shadow offset: positive X = shadow to the right, positive Y = shadow down.
  // atan2(y, x) gives the angle from positive X axis; pptx uses clockwise from top (270° = up).
  // Convert: CSS angle (standard math) → pptx clockwise-from-top:
  const angleDeg = (Math.atan2(offsetY, offsetX) * 180) / Math.PI;
  // pptx angle convention: 0 = right, 90 = down, 180 = left, 270 = up
  const pptxAngle = ((angleDeg % 360) + 360) % 360;

  const offsetPx = Math.sqrt(offsetX * offsetX + offsetY * offsetY);

  return {
    type: 'outer',
    color: colorHex,
    opacity: Math.round(alpha * 100),
    blur: pxToPt(blur),
    offset: pxToPt(offsetPx),
    angle: pptxAngle,
  };
}
```

**Sample shadows to validate against:**
- Generic: `0 14px 30px rgba(18, 59, 64, .14)` → offsetX=0, offsetY=14, blur=30, alpha=0.14
- NBG cover: `0 30px 80px rgba(0,0,0,.22)` → same pattern
- NBG card: `0 18px 45px -34px rgba(0,56,65,.55)` → spread=-34 (ignored in pptx mapping)

#### 5.6 Opacity inheritance

`getComputedStyle(el).opacity` returns the element's OWN opacity. The effective rendered
opacity is the product of the element's opacity and all ancestor opacities. For the project
samples, opacity is not used inside slides (CSS variable `--muted` uses `rgba()` on the
color, not `opacity:` property). To be safe, track effective opacity by multiplying along
the ancestor chain if needed:

```typescript
function getEffectiveOpacity(el: Element): number {
  let opacity = 1;
  let node: Element | null = el;
  while (node) {
    const cs = window.getComputedStyle(node);
    opacity *= parseFloat(cs.opacity);
    node = node.parentElement;
  }
  return opacity;
}
```

---

### 6. Images

#### 6.1 `<img>` elements

```typescript
interface ImageInfo {
  src: string;          // the resolved currentSrc (use for loading)
  naturalWidth: number;
  naturalHeight: number;
  objectFit: string;    // 'contain' | 'cover' | 'fill' | 'none' | 'scale-down'
  borderRadius: CornerRadii;
  rect: { x: number; y: number; w: number; h: number }; // normalized slide coords
}

function extractImage(imgEl: HTMLImageElement, slideTransform: ReturnType<typeof computeScaleAndOffset>): ImageInfo {
  const cs = window.getComputedStyle(imgEl);
  const rawRect = imgEl.getBoundingClientRect();
  const rect = normalizeRect(rawRect, slideTransform);
  const borderRadius = extractBorderRadius(cs, rect.w, rect.h);

  return {
    src: imgEl.currentSrc || imgEl.src,  // currentSrc handles <picture>/srcset
    naturalWidth: imgEl.naturalWidth,
    naturalHeight: imgEl.naturalHeight,
    objectFit: cs.objectFit || 'fill',
    borderRadius,
    rect,
  };
}
```

**`object-fit: contain` → pptxgenjs `sizing: {type:'contain'}`** — pptxgenjs letterboxes
the image within the target rect; matches CSS behavior exactly.

**`object-fit: cover` → pptxgenjs `sizing: {type:'cover'}`** — pptxgenjs crops the
image centered; matches CSS behavior exactly.

**Image clipped by a rounded parent** (NBG `.cover-photo`): `<img>` inside a div with
`overflow:hidden` and `border-radius:26px`. The measured rect of the `<img>` tag itself
is the full 760×900 box. The rounding is applied by the parent's `overflow:hidden`. In
PPTX, pptxgenjs supports `rounding: true` on `addImage()` (full round — ellipse shape
mask only). For the 26px partial round, the closest approximation is:
1. Emit the image with `sizing:{type:'cover'}` and NO rounding.
2. Overlay a rounded shape with `fill: {color: slideBackground, transparency: 0}` at the
   corners to mask — native, no raster.
3. Or accept square corners (documented approximation for v1).

#### 6.2 Background-image url() elements

When `getBackgroundImageType()` returns `'url'`, extract the URL from the CSS value:

```typescript
function extractBgImageUrl(bgImage: string): string | null {
  const m = bgImage.match(/url\(["']?([^"')]+)["']?\)/);
  return m ? m[1] : null;
}
```

Resolve this relative URL the same way as `<img>` src (using the HTML file's base URL).

---

### 7. Slide Iteration Modes

#### 7.1 Mode A: Multiple containers simultaneously in DOM

The generic sample has `querySelectorAll('.slide')` returning 3 elements, all simultaneously
in the DOM and visible. Walk them in order.

```typescript
const slideContainers = Array.from(
  document.querySelectorAll(slideSelector)  // e.g. '.slide', 'section.slide'
);
// Filter for visible ones (in case some are display:none from CSS)
const visibleSlides = slideContainers.filter(
  (el) => window.getComputedStyle(el).display !== 'none'
);
```

#### 7.2 Mode B: Single mutable container — JS-driven slideshow (NBG)

The NBG sample exposes a global `show(i)` function and a `slides` array. The URL parameter
`?slide=N` (1-indexed) navigates to slide N at load time. The container is `#stage` whose
`innerHTML` is replaced on each navigation.

**Generic detection heuristic:**
```typescript
function detectSlideMode(slideSelector: string): 'dom' | 'stepped' {
  const matches = document.querySelectorAll(slideSelector);
  if (matches.length > 1) return 'dom';
  // Single match — check if there are more slides accessible via navigation
  // Heuristic: check if a global 'slides' array exists with length > 1
  const slidesArr = (window as any).slides;
  if (Array.isArray(slidesArr) && slidesArr.length > 1) return 'stepped';
  return 'dom'; // single slide or unknown
}

function getSlideCount(slideSelector: string): number {
  const domCount = document.querySelectorAll(slideSelector).length;
  const jsSlides = (window as any).slides;
  if (Array.isArray(jsSlides)) return jsSlides.length;
  return domCount;
}
```

**Stepping strategy — URL parameter approach (recommended for NBG):**

Since the page respects `?slide=N`, reload the page for each slide index (or navigate
within a single page instance using `page.goto` with the same URL + different query param).
This is the most robust method — it does not require page-specific JS API knowledge.

```typescript
// In the Playwright orchestrator (outside page.evaluate):
async function iterateSlidesStepped(
  page: Page,
  htmlUrl: string,
  slideCount: number,
  selector: string
): Promise<SceneGraph[]> {
  const scenes: SceneGraph[] = [];
  for (let i = 1; i <= slideCount; i++) {
    await page.goto(`${htmlUrl}?slide=${i}`);
    await page.evaluate(() => document.fonts.ready);
    const scene = await page.evaluate(extractSlideScene, { selector });
    scenes.push(scene);
  }
  return scenes;
}
```

**Alternative: call the page's `show()` function directly** (if `?slide=N` is not supported):

```typescript
async function iterateSlidesByShowFn(page: Page, slideCount: number): Promise<SceneGraph[]> {
  const scenes: SceneGraph[] = [];
  for (let i = 0; i < slideCount; i++) {
    await page.evaluate((idx) => {
      const showFn = (window as any).show;
      if (typeof showFn === 'function') showFn(idx, false);
      // 'false' prevents history.replaceState from interfering
    }, i);
    // Wait for layout to stabilize after innerHTML replacement
    await page.waitForFunction(() => document.fonts.ready);
    const scene = await page.evaluate(extractSlideScene, { selector: '.slide' });
    scenes.push(scene);
  }
  return scenes;
}
```

**Generic approach for unknown slideshows — CLI `--slides-mode`:**

| Mode | When to use |
|---|---|
| `auto` (default) | Detect automatically: multiple DOM containers → `dom` mode; single container + global `slides` array → `stepped` + URL param |
| `dom` | Force DOM-walk of all matching containers simultaneously present |
| `stepped` | Step through slides one at a time; requires `--step-action` |
| `stepped --step-action key:ArrowRight` | Simulate right-arrow key press between slides |
| `stepped --step-action url:?slide={n}` | Reload with URL parameter (recommended) |
| `stepped --step-action js:show({n-1})` | Call a named JS function with 0-based index |
| `stepped --slide-count N` | Override detected count |

**Detecting recurrence (loop guard):** After each step, hash the slide's inner HTML. If the
new hash matches the first slide's hash, stop (full rotation detected).

#### 7.3 Neutralizing the `#stage` scale transform during measurement

For the NBG sample, the viewport is smaller than 1920×1080 on most machines, causing
`#stage` to be scaled down. The extractor must measure at the LOGICAL (pre-scale) coordinates.
Set the Playwright viewport to `{width:1920, height:1080}` before loading so `#stage`'s
transform is `scale(1)` and no normalization is needed. This is the simplest approach.

If setting a large viewport is undesirable, use the scale normalization formulas in
Section 4.1.

---

### 8. Font Detection and Normalization

#### 8.1 Fonts used vs available

```typescript
// Check if a font is actually loaded (not substituted)
async function isFontLoaded(fontFamily: string, fontSize: string = '16px'): Promise<boolean> {
  return document.fonts.check(`${fontSize} "${fontFamily}"`);
}

// Get all font families actually rendered on the page
async function getRenderedFonts(): Promise<string[]> {
  const fonts = new Set<string>();
  await document.fonts.ready;
  document.fonts.forEach((face) => {
    if (face.status === 'loaded') fonts.add(face.family);
  });
  return Array.from(fonts);
}
```

#### 8.2 Font name normalization

pptxgenjs writes font names directly into the PPTX `<a:rPr typeface="..."/>` attribute.
PowerPoint resolves the name against fonts installed on the viewer's machine.

Normalization rules:
1. Strip surrounding quotes from `fontFamily` (Chromium may include them for multi-word names).
2. Normalize known substitutions: if `document.fonts.check()` returns false for the named
   font, append a note to the `--json` warnings but still write the name (per A-6).
3. Common dangerous substitutions to note in warnings:
   - `Aptos` → not installed on most non-Windows machines; PowerPoint substitutes Calibri
   - `-apple-system`, `BlinkMacSystemFont` → only valid in web browsers, never write to PPTX
   - `Inter` → widely available but may require installation

```typescript
// Sanitize for PPTX — remove CSS-only font names that are invalid in PPTX
function sanitizeFontForPptx(fontFamily: string): string {
  const cssOnlyFonts = new Set(['-apple-system', 'BlinkMacSystemFont', 'system-ui']);
  if (cssOnlyFonts.has(fontFamily)) return 'Arial';
  return fontFamily;
}
```

---

### 9. Element Screenshot Fallback

For elements with gradients or complex backgrounds that have no native PPTX equivalent,
use `elementHandle.screenshot()` as the fallback. The challenge: the screenshot captures
ALL children including text — to keep text native in PPTX, hide text descendants during
capture.

```typescript
// In the Playwright orchestrator (NOT inside page.evaluate — uses elementHandle API)
async function captureElementBackground(
  page: Page,
  elementSelector: string  // or use elementHandle directly
): Promise<Buffer> {
  // 1. Hide all text descendants temporarily using the `style` option of screenshot()
  //    The `style` parameter applies a stylesheet during capture — DOES NOT modify the DOM
  const screenshotBuffer = await page.locator(elementSelector).screenshot({
    type: 'png',
    omitBackground: false,  // keep background colors/gradients
    style: `
      * { visibility: hidden !important; }
      ${elementSelector} { visibility: visible !important; }
    `,
    // The above hides all descendants but keeps the element itself visible
    // This way gradients/backgrounds are captured but text is not
  });
  return screenshotBuffer;
}

// Alternative using evaluate to mutate and restore:
async function captureElementBackgroundEval(
  page: Page,
  elementHandle: ElementHandle
): Promise<Buffer> {
  // Save original visibility of all child elements
  const childVisibilities = await elementHandle.evaluate((el) => {
    const children = Array.from(el.querySelectorAll('*'));
    const saved = children.map((c) => (c as HTMLElement).style.visibility);
    children.forEach((c) => ((c as HTMLElement).style.visibility = 'hidden'));
    return saved;
  });

  const buffer = await elementHandle.screenshot({
    type: 'png',
    omitBackground: false,
  });

  // Restore
  await elementHandle.evaluate((el, visibilities) => {
    const children = Array.from(el.querySelectorAll('*'));
    children.forEach((c, i) => ((c as HTMLElement).style.visibility = visibilities[i]));
  }, childVisibilities);

  return buffer;
}
```

**Playwright `style` option for screenshots (preferred):** The `style` parameter (available
since Playwright ~1.25) applies a temporary stylesheet during screenshot capture without
mutating the DOM. This is cleaner and race-condition-free. Use
`* { visibility: hidden !important; } ${selector} { visibility: visible !important; }`
to hide descendants while keeping the element's own rendering.

**Resolution:** Element screenshots are captured at viewport scale. With
`deviceScaleFactor: 1` and the viewport set to at least the slide size, the bitmap is
1:1 with CSS px, matching the measured geometry. The element's `width/height` in CSS px
= the buffer's `width/height` in pixels.

**Raster fallback trigger conditions (emit warning):**
- `backgroundImage` is a `gradient` function
- Element has multiple `box-shadow` layers (pptxgenjs supports only one; second+ layers trigger raster or are dropped with warning)
- `filter` CSS property is set (blur, drop-shadow filter, etc.)

---

## Usage Examples

### Complete in-page extractor skeleton

```typescript
// This entire function is serialized and sent to page.evaluate()
// It must be self-contained — no external imports
interface SceneNode {
  kind: 'shape' | 'textbox' | 'image' | 'list';
  rect: { x: number; y: number; w: number; h: number };
  // shape-specific
  fillColor?: string;
  fillTransparency?: number;
  border?: { width: number; color: string; style: string };
  borderRadius?: number; // rectRadius 0..0.5
  shadow?: { color: string; opacity: number; blur: number; offset: number; angle: number };
  // text-specific
  runs?: Array<{
    text: string; fontFamily: string; fontSizePt: number;
    bold: boolean; italic: boolean; color: string;
    charSpacingPt: number; lineHeightPt: number; align: string;
  }>;
  isList?: boolean; listType?: 'bullet' | 'number'; listDepth?: number;
  // image-specific
  src?: string; naturalWidth?: number; naturalHeight?: number;
  objectFit?: string;
  // fallback
  rasterFallback?: boolean;
}

interface SlideScene {
  slideWidthPx: number;
  slideHeightPx: number;
  nodes: SceneNode[];
  warnings: string[];
}

async function extractSlideScene(args: { selector: string }): Promise<SlideScene> {
  // --- helper functions (inline because no imports) ---
  function pxToPt(px: number) { return px * 0.75; }
  function pxToIn(px: number) { return px / 96; }
  function rgbToHex(cssColor: string): string {
    const m = cssColor.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
    if (!m) return '000000';
    return [m[1], m[2], m[3]].map((v) => parseInt(v, 10).toString(16).padStart(2, '0')).join('');
  }
  function parseAlpha(cssColor: string): number {
    const m = cssColor.match(/rgba\([^,]+,[^,]+,[^,]+,\s*([\d.]+)\)/);
    return m ? parseFloat(m[1]) : 1;
  }
  function parsePrimaryFont(stack: string): string {
    const first = stack.split(',')[0].trim().replace(/^["']|["']$/g, '');
    const css = new Set(['serif','sans-serif','monospace','cursive','fantasy','system-ui','-apple-system','BlinkMacSystemFont']);
    return css.has(first.toLowerCase()) ? 'Arial' : first;
  }
  function resolveLineHeight(cs: CSSStyleDeclaration): number {
    const lh = cs.lineHeight;
    return lh === 'normal' ? parseFloat(cs.fontSize) * 1.2 : parseFloat(lh);
  }

  // --- find slide container ---
  const slideEl = document.querySelector(args.selector) as HTMLElement | null;
  if (!slideEl) throw new Error(`No element found for selector: ${args.selector}`);

  const slideRect = slideEl.getBoundingClientRect();
  const scaleX = slideRect.width / slideEl.offsetWidth;
  const scaleY = slideRect.height / slideEl.offsetHeight;

  const warnings: string[] = [];
  const nodes: SceneNode[] = [];

  // --- walk all descendants ---
  const walker = document.createTreeWalker(slideEl, NodeFilter.SHOW_ELEMENT);
  let el: Element | null = slideEl;

  while (el) {
    const htmlEl = el as HTMLElement;
    const cs = window.getComputedStyle(htmlEl);

    // Skip invisible
    if (cs.display === 'none') { el = walker.nextNode() as Element; continue; }
    if (cs.visibility === 'hidden') { el = walker.nextNode() as Element; continue; }
    if (parseFloat(cs.opacity) === 0) { el = walker.nextNode() as Element; continue; }

    const rawRect = htmlEl.getBoundingClientRect();
    if (rawRect.width === 0 && rawRect.height === 0) { el = walker.nextNode() as Element; continue; }

    // Normalize to slide coords
    const normRect = {
      x: (rawRect.left - slideRect.left) / scaleX,
      y: (rawRect.top - slideRect.top) / scaleY,
      w: rawRect.width / scaleX,
      h: rawRect.height / scaleY,
    };

    const tag = htmlEl.tagName.toLowerCase();

    if (tag === 'img') {
      const img = htmlEl as HTMLImageElement;
      nodes.push({
        kind: 'image',
        rect: normRect,
        src: img.currentSrc || img.src,
        naturalWidth: img.naturalWidth,
        naturalHeight: img.naturalHeight,
        objectFit: cs.objectFit || 'fill',
      });
    } else {
      // Check for raster-needed backgrounds
      const bgImage = cs.backgroundImage;
      if (bgImage !== 'none' && bgImage.includes('gradient')) {
        warnings.push(`Gradient background on <${tag}>: raster fallback needed`);
        nodes.push({ kind: 'shape', rect: normRect, rasterFallback: true });
        el = walker.nextNode() as Element;
        continue;
      }

      // Shape properties
      const bgColor = cs.backgroundColor;
      const hasBg = bgColor !== '' && bgColor !== 'rgba(0, 0, 0, 0)' && bgColor !== 'transparent';
      const borderW = parseFloat(cs.borderTopWidth);
      const hasBorder = borderW > 0 && cs.borderTopStyle !== 'none';
      const shadow = cs.boxShadow;
      const hasShadow = shadow !== 'none' && shadow !== '';

      if (hasBg || hasBorder || hasShadow) {
        const borderRadius = Math.min(parseFloat(cs.borderTopLeftRadius) || 0,
          Math.min(normRect.w, normRect.h) / 2);
        const pptxRadius = normRect.w > 0 && normRect.h > 0
          ? Math.min(borderRadius / Math.min(normRect.w, normRect.h), 0.5)
          : 0;

        const node: SceneNode = {
          kind: 'shape',
          rect: normRect,
          fillColor: hasBg ? rgbToHex(bgColor) : undefined,
          fillTransparency: hasBg ? Math.round((1 - parseAlpha(bgColor)) * 100) : undefined,
          borderRadius: pptxRadius,
        };
        if (hasBorder) {
          node.border = {
            width: pxToPt(borderW),
            color: rgbToHex(cs.borderTopColor),
            style: cs.borderTopStyle,
          };
        }
        nodes.push(node);
      }

      // Text extraction
      const textNodes = Array.from(htmlEl.childNodes).filter(
        (n) => n.nodeType === Node.TEXT_NODE && (n.textContent || '').trim().length > 0
      );
      if (textNodes.length > 0) {
        const transform = cs.textTransform;
        let text = htmlEl.innerText.trim();
        if (transform === 'uppercase') text = text.toUpperCase();
        else if (transform === 'lowercase') text = text.toLowerCase();

        const isLi = cs.display === 'list-item';
        const listParent = htmlEl.closest('ol, ul');
        const listType = listParent?.tagName.toLowerCase() === 'ol' ? 'number' : 'bullet';
        let listDepth = 0;
        if (isLi) {
          let p = htmlEl.parentElement;
          while (p) { if (p.tagName === 'UL' || p.tagName === 'OL') listDepth++; p = p.parentElement; }
        }

        nodes.push({
          kind: isLi ? 'list' : 'textbox',
          rect: normRect,
          runs: [{
            text,
            fontFamily: parsePrimaryFont(cs.fontFamily),
            fontSizePt: pxToPt(parseFloat(cs.fontSize)),
            bold: parseInt(cs.fontWeight, 10) >= 600,
            italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
            color: rgbToHex(cs.color),
            charSpacingPt: pxToPt(parseFloat(cs.letterSpacing) || 0),
            lineHeightPt: pxToPt(resolveLineHeight(cs)),
            align: cs.textAlign,
          }],
          isList: isLi,
          listType: isLi ? listType : undefined,
          listDepth: isLi ? Math.max(0, listDepth - 1) : undefined,
        });
      }
    }

    el = walker.nextNode() as Element;
  }

  return {
    slideWidthPx: slideEl.offsetWidth,
    slideHeightPx: slideEl.offsetHeight,
    nodes,
    warnings,
  };
}
```

---

## Best Practices

1. **Always await `document.fonts.ready` before any measurement.** Font loading changes
   element dimensions (especially when custom fonts like `Aptos` are used). Without this
   wait, measurements may be taken against the fallback font's metrics.

2. **Set viewport ≥ slide size before loading.** For NBG's 1920×1080 slides, set
   `page.setViewportSize({width:1920, height:1080})`. This ensures the `#stage` scale
   transform is `scale(1)` and no normalization code is needed.

3. **Use `deviceScaleFactor: 1` at browser launch.** This prevents element screenshots
   from being 2× the DOM pixel size on HiDPI machines.

4. **Whitelist the properties you read in `getComputedStyle`.** Reading a full
   `CSSStyleDeclaration` in a loop is slow. Access named properties
   (`cs.backgroundColor`, `cs.fontSize`) rather than iterating the whole declaration.

5. **Do not parse `transform` CSS strings.** The `transform` value is a `matrix(...)` or
   `matrix3d(...)` in computed style — parsing is error-prone. The `rect.width /
   offsetWidth` ratio reliably extracts the effective scale without needing matrix math.

6. **Text extraction: prefer `innerText` over `textContent` for the displayed text.** 
   `innerText` applies CSS visibility (skips hidden elements) and normalizes whitespace
   according to the element's CSS layout. `textContent` returns raw DOM text including
   hidden children and unrendered whitespace.

7. **Emit shape + text as two separate PPTX primitives in z-order.** When a `<div class="card">`
   has both a background fill and text children, emit the shape first, then the text box on
   top. In pptxgenjs, insertion order = z-order (shape first means it is behind the text).

8. **For the NBG `#stage` slide iterator, `?slide=N` + page reload is more robust than
   calling `show()`.** The URL parameter approach is generic — it works even if the JS
   `show()` function has side effects (like history.replaceState) that could interfere.

9. **Handle `letter-spacing: normal` gracefully.** Chromium resolves `letter-spacing:
   normal` as `0px` in `getComputedStyle`. Do not add `charSpacing` to the pptxgenjs run
   if `charSpacingPt === 0`.

10. **Cap `box-shadow` blur and offset for pptxgenjs.** pptxgenjs does not document
    explicit limits for shadow blur but empirically large values (>100pt) may produce
    invalid OOXML in some viewers. Cap at 100pt with a warning.

---

## Common Pitfalls

### Pitfall 1: `getBoundingClientRect()` returns viewport-relative coords, not document-relative

In a scrollable page (generic sample), `getBoundingClientRect()` changes as the page
scrolls. Before measuring, scroll to the element or ensure the page is not scrolled
(`page.evaluate(() => window.scrollTo(0, 0))`). For fixed-size slide containers with
`overflow: hidden`, scrolling inside the slide is not possible, so this only matters for
the document scroll position.

### Pitfall 2: `getComputedStyle` on display:none elements

Elements with `display:none` return empty strings for layout-dependent properties like
`width`, `height` via `getComputedStyle`. Use `getBoundingClientRect()` to detect
hidden-ness (zero-size rect) before reading styles. For elements hidden via the JS
slideshow (NBG hidden slides), make them visible first (step to their index) before
measuring.

### Pitfall 3: `innerText` vs `textContent` for text-transformed text

`textContent` returns the raw DOM text — `text-transform: uppercase` is NOT applied.
`innerText` does apply CSS text transforms but triggers layout. For the extractor,
manually apply `text-transform` from `getComputedStyle(el).textTransform` to the
`textContent` value (faster than `innerText` in a tight loop).

### Pitfall 4: `letter-spacing` on `getComputedStyle` returns `normal` string

When `letter-spacing` is set to `normal` (the default), Chromium returns the string
`"normal"` from `getComputedStyle`, NOT `"0px"`. Guard with:
```typescript
const ls = cs.letterSpacing;
const letterSpacingPx = ls === 'normal' ? 0 : parseFloat(ls);
```

### Pitfall 5: Negative letter-spacing

pptxgenjs `charSpacing` is documented as points (positive values space out characters,
negative values tighten them). This maps directly — test with the NBG `.section-number`
element which uses `letter-spacing: -8px` (= -6pt).

### Pitfall 6: `border-radius` shorthand vs longhand in `getComputedStyle`

Reading `cs.borderRadius` (shorthand) may return an empty string if the four corners
differ. Always read the four longhand properties individually:
`borderTopLeftRadius`, `borderTopRightRadius`, `borderBottomRightRadius`, `borderBottomLeftRadius`.

### Pitfall 7: `box-shadow` with multiple layers

`box-shadow: 0 14px 30px rgba(18,59,64,.14), 0 4px 8px rgba(18,59,64,.07)` — pptxgenjs
supports only one outer shadow. Use the first non-`inset` layer and emit a warning for
dropped layers.

### Pitfall 8: CSS custom properties (variables) are already resolved

`getComputedStyle` resolves CSS variables. Reading `cs.backgroundColor` on an element
styled with `background: var(--cream)` returns the resolved RGB value, not the variable
string. No variable resolution needed in the extractor.

### Pitfall 9: Element screenshots of children of scaled containers

When `#stage` is scaled (e.g. 0.6× for small viewports), element screenshots of children
are captured at the scaled pixel size. Setting the viewport to 1920×1080 avoids this —
but if that is impractical, capture at the scaled size and scale the coordinates
accordingly (the measured rect already uses the same scale as the bitmap).

### Pitfall 10: `page.evaluate` serialization constraints

The return value of `page.evaluate()` must be JSON-serializable (structured-clone safe).
- `DOMRect` objects serialize as `{x, y, width, height, top, right, bottom, left}` — safe.
- Element references, functions, and Symbols cannot be returned. Only plain JS objects,
  arrays, strings, numbers, booleans, and `null`.
- Large return values (full scene graphs of 20 slides × ~100 nodes) are well within
  practical limits but be mindful of nesting depth.

---

## Advanced Topics

### A. Detecting pseudo-element `::marker` content

For custom list markers (e.g., the checkmark `✓` in the NBG checklist slide, which is
NOT a `<li>` but a manually styled `<div>`):

```typescript
const markerContent = window.getComputedStyle(el, '::marker').content;
// Returns e.g. '"✓ "' or 'none'
// If 'none', the element is not a real list item by CSS
```

### B. Reading CSS custom properties (variables) inside page.evaluate

```typescript
function getCssVar(el: Element, varName: string): string {
  return getComputedStyle(el).getPropertyValue(varName).trim();
  // e.g. getCssVar(el, '--teal') → '#007B85'
}
```

### C. Detecting the effective scale of `#stage` from the CSS `transform` string

As an alternative to the `rect/offsetWidth` ratio, parse the transform matrix directly
(useful if you need the translation component too):

```typescript
function parseTransformMatrix(el: Element): {scaleX: number; scaleY: number; tx: number; ty: number} {
  const t = window.getComputedStyle(el).transform;
  if (t === 'none') return {scaleX: 1, scaleY: 1, tx: 0, ty: 0};
  // matrix(a, b, c, d, tx, ty) for 2D transforms
  const m = t.match(/matrix\(([^)]+)\)/);
  if (!m) return {scaleX: 1, scaleY: 1, tx: 0, ty: 0};
  const [a, b, c, d, tx, ty] = m[1].split(',').map(Number);
  // scaleX = sqrt(a² + b²), scaleY = sqrt(c² + d²) for non-rotated transforms
  return {
    scaleX: Math.sqrt(a * a + b * b),
    scaleY: Math.sqrt(c * c + d * d),
    tx,
    ty,
  };
}
```

The `rect.width / offsetWidth` ratio is simpler and more reliable for pure-scale transforms.
Use the matrix approach only if you need the translation values for coordinate origin
adjustment beyond what the rect provides.

### D. Font-availability probing before measurement

```typescript
// Call inside page.evaluate
async function probeFont(family: string): Promise<boolean> {
  await document.fonts.ready;
  return document.fonts.check(`16px "${family}"`);
}
// If false, the browser is using a fallback font → metrics differ from PowerPoint
```

### E. Handling `addInitScript` to freeze the slideshow before loading

To prevent the NBG slideshow from auto-advancing or running JS that hides slides before
measurement, inject a script that intercepts `show()` and freezes it at the target index:

```typescript
// Before page.goto()
await page.addInitScript((targetIndex: number) => {
  // Intercept the global show() function before the page script defines it
  Object.defineProperty(window, 'show', {
    set(fn) {
      // Replace with a version that only shows the target slide
      (window as any).__originalShow = fn;
      (window as any).__frozenShow = (i: number) => fn(targetIndex, false);
    },
    get() { return (window as any).__frozenShow || undefined; },
    configurable: true,
  });
}, targetSlideIndex);
```

For the `?slide=N` approach, `addInitScript` is not needed — the URL parameter is
read synchronously at page init before any animation or auto-advance.

---

## Assumptions & Scope

| Assumption | Confidence | Impact if Wrong |
|---|---|---|
| Chromium resolves `getComputedStyle` values to px (not `em`, `rem`, `%`) | HIGH | Conversion arithmetic would need to handle multiple units |
| `box-sizing: border-box` is set globally (both samples confirm `* { box-sizing: border-box }`) | HIGH — confirmed in both samples | PPTX shape geometry would need to subtract border width from bounding rect |
| CSS variables are resolved by `getComputedStyle` (NBG uses `--teal`, `--bright`, etc.) | HIGH — standard Chromium behavior | Variable values would need a separate resolution pass |
| `getComputedStyle(el).borderRadius` longhand properties return px values (not %) | HIGH — Chromium resolves percentages | Percentage-based radii would need explicit resolution |
| The NBG `show()` function and `slides` array are always accessible as global `window.show` and `window.slides` | MEDIUM — specific to this sample | A different slideshow library might hide these globals |
| `letter-spacing: normal` serializes as `"normal"` (not `"0px"`) in Chromium `getComputedStyle` | HIGH — confirmed behavior | Guard code in Section 3.5 would need to be removed |
| `pxToPt` factor = 0.75 (96 dpi / 72 pt/in) | HIGH — industry standard | All font sizes, charSpacing, lineSpacing values would be wrong |
| `deviceScaleFactor: 1` prevents HiDPI bitmap doubling | HIGH — Playwright documented behavior | Element screenshots would be 2× the measured rect dimensions |

### What is explicitly OUT of scope

- Parsing `@keyframes` / CSS animations (measurements are taken at rest state)
- SVG elements (treat as raster fallback or skip)
- Canvas / WebGL (treat as raster fallback)
- Iframes (out of scope per refined request)
- CSS `filter` property effects (blur, saturate, etc.) — flag as raster fallback
- CSS `clip-path` (complex clipping beyond `overflow:hidden` — flag as raster fallback)
- Resolving `em`/`rem` font sizes (Chromium already resolves them to px in `getComputedStyle`)
- `@font-face` weight variation / variable fonts (mapped to bold/regular binary)

### Uncertainties & Gaps

1. **`border-radius` percentage resolution for non-square elements:** The CSS spec defines
   the horizontal radius as a % of the element's **width** and the vertical radius as a %
   of the element's **height**. Chromium's `getComputedStyle` may return the resolved px
   values already (confirmed for `border-radius: 50%` → width/2 px and height/2 px) — but
   this should be verified in the harness with a synthetic fixture.

2. **Multiple `box-shadow` layers:** The extractor uses only the first non-inset layer.
   For elements like NBG `.card` (`0 18px 45px -34px rgba(0,56,65,.55)`) with one layer,
   this is fine. If future slides have multi-layer shadows, a warning is emitted.

3. **`text-align: justify`** is rare in presentation slides; pptxgenjs supports it
   (`align: 'justify'`). The main risk is that justified text in PPTX reflowss differently
   than the browser's rendering, but this is within the documented tolerance.

4. **`white-space: nowrap` / `pre`**: Elements with `white-space: nowrap` may have text
   that overflows their bounding box. The extractor uses the element's bounding rect, not
   the text's actual overflow extent. PPTX will wrap or clip based on the box size.
   For the project samples, all text is wrappable.

5. **Negative `letter-spacing` in pptxgenjs**: pptxgenjs `charSpacing` accepts negative
   values (documented behavior based on source inspection) but this has not been verified
   empirically against all PPTX viewers. The NBG sample uses `-8px` on `.section-number`
   (= `-6pt`) — include in the harness assertions.

---

## References

| # | Source | URL | Information Gathered |
|---|---|---|---|
| 1 | MDN — `Range.getClientRects()` | https://developer.mozilla.org/en-US/docs/Web/API/Range/getClientRects | API spec; returns one DOMRect per line box; CSSOM View Module spec link |
| 2 | MDN — `Element.getBoundingClientRect()` | https://developer.mozilla.org/en-US/docs/Web/API/Element/getBoundingClientRect | Returns border-box including padding+border; viewport-relative; post-transform |
| 3 | MDN — `Window.getComputedStyle()` | https://developer.mozilla.org/en-US/docs/Web/API/Window/getComputedStyle | Resolves CSS variables, unitless→px; color always rgb()/rgba(); pseudo-elements via 2nd arg |
| 4 | MDN — `CSSStyleDeclaration.getPropertyValue()` | https://developer.mozilla.org/en-US/docs/Web/API/CSSStyleDeclaration/getPropertyValue | Shorthand → longhand expansion; canonical color format |
| 5 | MDN — `Document.fonts` / FontFaceSet | https://developer.mozilla.org/en-US/docs/Web/API/Document/fonts | `document.fonts.ready` Promise; `fonts.check()` for availability probing |
| 6 | MDN — `HTMLElement.offsetWidth` | https://developer.mozilla.org/en-US/docs/Web/API/HTMLElement/offsetWidth | Layout width unaffected by transforms; returns 0 for display:none |
| 7 | MDN — Determining element dimensions | https://developer.mozilla.org/en-US/docs/Web/API/CSS_Object_Model/Determining_the_dimensions_of_elements | offsetWidth vs getBoundingClientRect for transform scale detection |
| 8 | MDN — `box-shadow` | https://developer.mozilla.org/en-US/docs/Web/CSS/box-shadow | Full syntax: offset-x, offset-y, blur, spread, color; inset keyword; comma-separated layers |
| 9 | MDN — `border-radius` | https://developer.mozilla.org/en-US/docs/Web/CSS/border-radius | Constituent properties; % resolution; per-corner longhand names |
| 10 | MDN — `line-height` | https://developer.mozilla.org/en-US/docs/Web/CSS/line-height | `normal` = ~1.2; unitless resolved to px via fontSize; % resolved to px |
| 11 | MDN — `object-fit` | https://developer.mozilla.org/en-US/docs/Web/CSS/object-fit | contain/cover/fill/none/scale-down semantics → pptxgenjs sizing mapping |
| 12 | MDN — `HTMLImageElement.currentSrc` | https://developer.mozilla.org/en-US/docs/Web/API/HTMLImageElement/currentSrc | Resolved URL after srcset selection; use over `.src` for accuracy |
| 13 | MDN — `TreeWalker` | https://developer.mozilla.org/en-US/docs/Web/API/TreeWalker | NodeFilter.SHOW_TEXT / SHOW_ELEMENT; createTreeWalker API |
| 14 | MDN — CSS Typed OM (computedStyleMap) | https://developer.mozilla.org/en-US/docs/Web/API/CSS_Typed_OM_API/Guide | Alternative to getComputedStyle; not used (compatibility concern) |
| 15 | MDN — CSS box model | https://developer.mozilla.org/en-US/docs/Web/CSS/CSS_box_model/Introduction_to_the_CSS_box_model | border-box model; offsetWidth = padding + border + content |
| 16 | Playwright docs (Context7 `/microsoft/playwright.dev`) | Context7 query 2026-06-09 | `page.evaluate`, elementHandle.screenshot `style` option, `omitBackground`, `boundingBox`, `addInitScript` |
| 17 | Project samples (read 2026-06-09) | `samples/generic-dom-sample.html`, `samples/nbg-bank-results-public-presentation.html` | Confirmed: `box-sizing: border-box` global; CSS variables resolved; NBG `slides` array length 20; `show()` + `?slide=N` API; specific shadow/radius values for validation |
| 18 | Investigation doc | `docs/reference/investigation-html2pptx-converter.md` | Decision C rationale; shadow mapping formula; transform normalization approach; sample ground truth |

### Recommended for Deep Reading

- **MDN `getBoundingClientRect`** (Ref #2): The key API — its relationship to `offsetWidth`
  for transform normalization is subtle but fundamental to the geometry section.
- **MDN `getComputedStyle`** (Ref #3): Color serialization format, resolved values vs
  computed values distinction, and pseudo-element access (`::marker`) are all needed.
- **Playwright docs `elementHandle.screenshot`** (Ref #16): The `style` parameter for
  temporary stylesheet injection during capture (cleaner than DOM mutation).
- **Project samples** (Ref #17): The NBG sample's `show()`, `?slide=N`, and `slides`
  array structure should be read directly before implementing the stepped iterator.

---

## Clarifying Questions for Follow-up

1. Should the extractor attempt per-line text measurement (via `Range.getClientRects()` for
   individual text nodes) to detect and split text that wraps across multiple PPTX
   paragraphs — or is one `addText()` call per block element with `wrap: true` sufficient?

2. For the `.callout` left-border-only case: is the "separate thin rectangle" approximation
   acceptable for v1, or should the OOXML `custGeom` escape hatch be implemented
   immediately?

3. Are there any additional CSS properties in the two samples not listed in the investigation's
   CSS-feature table that need special handling? (Specifically: CSS `filter`, `clip-path`,
   `mix-blend-mode` — none appear in the current samples but could appear in user-supplied
   presentations.)

4. Should `addInitScript` be used to freeze the NBG slideshow at each target index (to
   prevent race conditions during `page.goto(?slide=N)` + `document.fonts.ready` wait),
   or is the URL parameter approach reliable enough without it?
