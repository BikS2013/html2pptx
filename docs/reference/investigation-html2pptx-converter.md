# Investigation — Implementation Stack for html2pptx (HTML Presentation → PPTX Converter)

- **Date:** 2026-06-09
- **Refined request:** `docs/reference/refined-request-html2pptx-converter.md` (REFINED_REQUEST_FILE)
- **Status:** Authoritative options-and-recommendation document — do not edit during execution.
- **Verified on this machine:** both sample files read end-to-end; npm registry queried live (`npm view`); npm advisory bulk endpoint queried live (2026-06-09).

---

## Executive Summary

For a generic TypeScript converter that measures the rendered DOM in headless Chromium and emits native, editable PPTX objects, the recommended stack is:

| Decision | Recommendation |
|---|---|
| **A. Browser automation** | **Playwright `^1.60.0`** (Apache-2.0, advisory-clean as of 2026-06-09) with the `chromium` browser installed via `npx playwright install chromium --with-deps` |
| **B. PPTX generation** | **pptxgenjs `^4.0.1`** (MIT, bundled TS types, advisory-clean), with the option to post-process the OOXML via its `jszip` dependency only if a gap is hit |
| **C. Geometry/style extraction** | **In-page `page.evaluate()`** walking the DOM (`getBoundingClientRect` + `getComputedStyle` + `TreeWalker`/`Range.getClientRects` for text), NOT CDP `DOMSnapshot` |
| **D. Raster fallback** | **`elementHandle.screenshot()` per element** (Playwright built-in), with children temporarily hidden so text stays native; every occurrence logged as a warning per FR-6 |

**Critical finding from sample verification:** the refined request states the NBG sample has "eleven `.slide` divs stacked with `position:absolute`". This is **factually wrong**. The NBG sample (`samples/nbg-bank-results-public-presentation.html`, 187 lines) defines a JS `slides` array with **20 entries** (lines 118–139) and renders **exactly one** `.slide` element at a time via `stage.innerHTML = renderSlide(...)` (line 174). Slide navigation is `show(i)` driven by buttons/keyboard, and the page honors a **`?slide=N` URL parameter** (line 164). This changes both the slide-iteration design (Section "Implementation Considerations" → Slide iteration) and the harness's expected slide count (20, not 11). The planner must reconcile AC-2 (re-run the refiner or document the deviation); the engine design below covers both DOM patterns generically.

No gradients exist **inside** any slide in either sample (the only `radial-gradient` is on `#viewport`, outside the slide containers), so the raster fallback path is expected to be exercised rarely or never on the shipped samples — but it must still exist and be tested via a synthetic fixture (AC-8).

---

## Context

- **Project:** greenfield TypeScript CLI at `/Users/giorgosmarinos/office-and-personal/html2pptx` (only `docs/` and `samples/` exist).
- **Objective (from refined request):** measurement-driven conversion — load HTML in headless Chromium, measure laid-out geometry + computed styles, emit native editable PPTX text boxes / shapes / pictures; element-level rasterization is the only permitted raster fallback (FR-6); no full-slide screenshots (AC-5).
- **Hard constraints relevant to this investigation:**
  - NFR-1: everything TypeScript.
  - NFR-3: dependency vetting mandatory; puppeteer/playwright are explicitly on the fast-CVE list.
  - NFR-4: NBG sample must convert in well under a minute.
  - AC-10: zero HIGH+ advisories at delivery.

### Ground truth from the samples (read 2026-06-09)

**`samples/generic-dom-sample.html`** — 3 × `<section class="slide">` at 1280×720, in normal document flow, all simultaneously present in the DOM. CSS features used: absolute positioning, `border-radius` (18px cards, 5px rule), `box-shadow` (`0 14px 30px rgba(...)`), `rgba()` colors, `letter-spacing: 2px`, `text-transform: uppercase`, font weights 250/300/700, `line-height` (unitless 1.02–1.35), `object-fit: contain` on one `<img>` (`logo-small.png`), one `<ul>` list, inline `style` overrides (`left:70px` per card).

**`samples/nbg-bank-results-public-presentation.html`** — single `#stage` (1920×1080) inside `#viewport`, scaled to the window via `transform: translate(...) scale(...)` with `transform-origin: 0 0` (lines 24–32, 166–171). One `.slide` rendered at a time from a 20-entry `slides` array. CSS features used **inside slides**: CSS variables (`--ink`, `--teal`, …), CSS **grid** (`cols2/3/4`, `comparison-matrix`, `bank-grid`, `definition-row`), flexbox (footer, checklist rows, metric stacks), `border-radius` incl. `999px` pills, `50%` circles, and one **asymmetric** radius (`.callout`: `0 18px 18px 0`), `box-shadow` (cards, cover photo), `border-left: 7px solid` (callout), 1px hairline borders, `rgba()`/alpha colors everywhere, negative `letter-spacing` (−8px to −0.3px), font weights 200–700, `object-fit: cover` images **clipped by a rounded parent** (`.cover-photo`, radius 26px), an HTML `<table class="mini-table">`, `text-transform: uppercase`, a progress bar div, and a fixed `.nav` overlay (outside `#stage`, must be excluded). The `radial-gradient` is on `#viewport` only — **not** inside any slide.

### CSS-feature → PPTX mapping (grounded in the samples)

| CSS feature (observed) | Native PPTX mapping | Fallback needed? |
|---|---|---|
| Absolute/grid/flex layout | None needed — geometry is *measured*, layout engine irrelevant | No |
| Solid/rgba background-color | Shape `fill` + `transparency` (alpha → transparency %) | No |
| `border` (uniform) | Shape `line` (color/width) | No |
| `border-left` only (callout) | Approximate: thin filled rectangle + main shape, or uniform line | Minor approximation |
| `border-radius` uniform (incl. 999px/50%) | `ROUNDED_RECTANGLE` + `rectRadius`; full-round → `OVAL`/pill | No |
| `border-radius` asymmetric (`0 18px 18px 0`) | Not supported by pptxgenjs per-corner → uniform-radius or square approximation (or raw-XML `custGeom` later) | Documented approximation |
| `box-shadow` (single outer) | Shape/image `shadow: {type:'outer', color, blur, offset, angle, opacity}` | No (approximation by design, per scope) |
| Text: font family/size/weight/style/color | Text run `fontFace/fontSize/bold/italic/color`; weights 200–350 → regular, ≥600 → bold (documented mapping) | Weight quantization |
| `letter-spacing` (incl. negative) | Run `charSpacing` (points) | No |
| `line-height` | `lineSpacing` (pt) or `lineSpacingMultiple` | No |
| `text-transform: uppercase` | Bake transformed text into the run (measure `innerText` which is NOT transformed — must apply transform from computed style) | Handled in extractor |
| `ul`/`ol` | `bullet: true` / `bullet:{type:'number'}` + `indentLevel` | No |
| `<img>` + `object-fit: contain/cover` | `addImage` with `sizing: {type:'contain'|'cover'}` — direct 1:1 mapping | No |
| Image clipped by rounded parent (`.cover-photo`) | `addImage` + `sizing:'cover'`; corner rounding only via `rounding:true` (full) → accept square corners or rounded approximation | Minor approximation |
| `<table>` | Measured generically as bordered cells (shapes/text) — no need for `addTable` in v1 | No |
| Gradients inside slides | **None present in samples**; if encountered → element-level raster (Decision D) | Yes (rare) |
| Ancestor `transform: scale()` on `#stage` | Neutralize by normalizing measured coords by the slide container's own rect & scale ratio | Handled in extractor |

---

## Options Identified

### Decision A — Browser automation

**A1. Playwright (`playwright` 1.60.0, latest stable; Apache-2.0).**
Single runtime dep (`playwright-core`). Browsers are versioned, hermetic builds installed explicitly (`npx playwright install chromium`); a smaller `chromium-headless-shell` variant exists. API surface relevant here: `page.evaluate()` with structured-clone args/results, `locator`/`elementHandle.evaluate`, `elementHandle.screenshot()` (auto-scroll, `omitBackground`), `page.addInitScript()` (run JS before page scripts — useful for neutralizing slide-hiding mechanics), `page.emulateMedia()`, `page.setViewportSize()`, full CDP access via `page.context().newCDPSession()` if ever needed. New headless mode (real Chrome headless) is the default; very stable on macOS arm64. Advisory check 2026-06-09: **clean** (npm bulk advisory endpoint returned no advisories for 1.60.0). Past CVE history: rare (one 2024 advisory in old versions); far fewer advisories than the puppeteer ecosystem's transitive chains.

**A2. Puppeteer (`puppeteer` 25.1.0, latest stable; Apache-2.0).**
Equivalent core capability (`page.evaluate`, `elementHandle.screenshot`, `page.evaluateOnNewDocument`). Heavier dependency tree (`@puppeteer/browsers`, `chromium-bidi`, `devtools-protocol`, `lilconfig`, `typed-query-selector`). Downloads Chrome-for-Testing via postinstall by default. Advisory check 2026-06-09: **clean** for 25.1.0. Historically more transitive advisories (`tar-fs`, `ws` CVEs hit puppeteer repeatedly in 2024–2025). API is Chromium-only (fine here) but auto-waiting/locator ergonomics are weaker.

**A3. puppeteer-core + system Chrome.**
Zero browser download, smallest install. But: converter output now depends on whatever Chrome version the machine has (non-hermetic measurements → harness tolerances can drift), requires Chrome present (error path per NFR-5), and channel discovery adds code. Rejected for a tool whose validation harness asserts pixel-derived geometry.

### Decision B — PPTX generation

**B1. pptxgenjs 4.0.1** (MIT; published 2025-06; bundled TypeScript types; deps: `jszip ^3.10.1`, `image-size ^1.2.1` — both advisory-clean at these versions, `image-size` DoS CVE was fixed in 1.2.1).
Capability check against requirements (verified via Context7 docs 2026-06-09):
- Shapes: `RECTANGLE`, `OVAL`, `ROUNDED_RECTANGLE` with `rectRadius` (uniform only — **no per-corner radius**), `CUSTOM_GEOMETRY` with point paths; `fill {color, transparency}`, `line {color, width, dashType}`, `shadow {type:'outer', color, blur, offset, angle, opacity}`. **Gradient fills not supported** (long-standing gap) → covered by Decision D fallback; samples don't need it.
- Text: run-level arrays with `fontFace`, `fontSize` (pt), `bold`, `italic`, `color`, `charSpacing` (letter-spacing), `lineSpacing`/`lineSpacingMultiple`, `align`/`valign`, paragraph `bullet` (boolean, `{type:'number', style}`, custom `code`), `indentLevel`, `breakLine`, inset margins, `wrap`, `fit`.
- Images: `addImage {path|data, x,y,w,h, sizing:{type:'contain'|'cover'|'crop', …}, rounding, shadow, altText}` — `sizing` maps 1:1 to `object-fit`.
- Page size: `defineLayout({name, width, height})` in inches → px→inch at 96 px/in gives exact 13.33×7.5in (1280×720) and 20×11.25in (1920×1080).
- Coordinates: inches (or %) — single documented conversion `EMU = px × 9525` ⇔ `in = px / 96`.
- z-order = insertion order (shape first, then its text) — sufficient for FR-5.

**B2. Hand-built OOXML (jszip + XML templating).**
Total control (per-corner radii via `custGeom`, gradient fills, exact EMU). But: must implement `[Content_Types].xml`, rels, theme, slide masters/layouts, run/paragraph property serialization, image part management, and validity across PowerPoint/Keynote — weeks of effort and the main source of "needs repair" bugs. Keep only as a *surgical post-processing escape hatch* (unzip with jszip, patch one element, re-zip) if a specific gap ever blocks an acceptance criterion.

**B3. docxtemplater (+ paid pptx module).**
Template-driven: fills placeholders inside an *existing* .pptx. Wrong paradigm — we generate arbitrary geometry from scratch; also the pptx module is commercial. Rejected.

**B4. officegen 0.6.5.**
Unmaintained (last publish **2022-06**), no TS types, far weaker shape/text model (no per-run charSpacing, weak shadows), known output-validity issues. Rejected.

### Decision C — Geometry/style extraction strategy

**C1. In-page `page.evaluate()` DOM walk.**
One injected script walks each slide subtree: elements → `getBoundingClientRect()` + `getComputedStyle()` (whitelisted properties); text → `TreeWalker(NODE_TEXT)` + `Range.getClientRects()` for per-line/run geometry; visibility checks (`display/visibility/opacity`, zero-size); coordinates normalized to the slide container's rect and divided by the effective scale (`slideRect.width / slide.offsetWidth`) — this **generically neutralizes the `#stage` scale transform** without page-specific CSS. Returns a plain JSON scene graph. Full control of fidelity; debuggable (the script is plain TS compiled to a string); ~1–5 ms per slide at this scale.

**C2. CDP `DOMSnapshot.captureSnapshot`.**
One call returns flattened DOM + layout + a *pre-declared* computed-style whitelist for the whole page. Faster for thousands of nodes, but: string-table/index decoding is genuinely fiddly; text geometry comes as layout text boxes that must be re-associated with nodes; capturing *hidden-then-shown* slides still requires page mutation between snapshots, erasing the one-shot advantage; harder to unit test. Overkill for ≤20 slides × ~100 nodes.

### Decision D — Element rasterization fallback

**D1. `elementHandle.screenshot()` (Playwright).** Scrolls element into view, captures only its box; `omitBackground` available; PNG buffer feeds straight into `addImage({data})`. Constraints to design around: (1) the screenshot includes descendants — so before capturing a gradient/complex *background*, temporarily set descendants `visibility:hidden` via `evaluate`, capture, restore — text remains native; (2) on the NBG page the element is inside a scaled `#stage`, so the bitmap is captured at on-screen scale — set a viewport ≥ slide size (or `deviceScaleFactor` ≥ 1/scale) so the raster is captured at ≥ native resolution; (3) each capture must emit a structured warning into the `--json` report (FR-6/AC-7). Full-slide screenshots remain forbidden; the harness asserts no picture ≥ ~95% slide area (AC-5).

---

## Comparison Matrix

### A. Browser automation

| Criterion (weight) | Playwright 1.60.0 | Puppeteer 25.1.0 | puppeteer-core + system Chrome |
|---|---|---|---|
| Computed-style/geometry API | ✅ `evaluate`, locators, CDP if needed | ✅ equivalent `evaluate` | ✅ same as puppeteer |
| Element screenshot quality | ✅ auto-scroll, `omitBackground`, masking | ✅ good | ✅ good |
| Pre-page-script injection (neutralize JS hiding) | ✅ `addInitScript` | ✅ `evaluateOnNewDocument` | ✅ |
| Hermetic, reproducible browser | ✅ pinned Playwright build | ✅ Chrome for Testing | ❌ whatever Chrome is installed |
| Install footprint | ~3 MB pkg + ~160 MB chromium (or smaller headless-shell) | ~150 MB pkg tree + ~170 MB CfT | smallest (no browser) |
| Runtime dep tree | 1 (playwright-core) | 6 direct (incl. chromium-bidi, devtools-protocol) | 5 |
| Advisory status (checked 2026-06-09, npm bulk endpoint) | ✅ clean @1.60.0 | ✅ clean @25.1.0 | ✅ clean @25.1.0 |
| Historical CVE noise (fast-CVE list concern) | Low — few advisories ever | Higher — repeated transitive hits (`ws`, `tar-fs`) | same as puppeteer-core |
| Headless stability on macOS arm64 | ✅ excellent (new headless default) | ✅ good | ⚠️ depends on local Chrome |
| License | Apache-2.0 | Apache-2.0 | Apache-2.0 |
| **Verdict** | **Recommended** | Viable runner-up | Rejected (non-hermetic) |

### B. PPTX generation

| Criterion | pptxgenjs 4.0.1 | Raw OOXML (jszip) | docxtemplater+pptx | officegen 0.6.5 |
|---|---|---|---|---|
| Rounded rect (uniform radius) | ✅ `rectRadius` | ✅ (manual) | ❌ template-bound | ⚠️ weak |
| Per-corner radius | ❌ (approximate / custGeom escape hatch) | ✅ | ❌ | ❌ |
| Fill + alpha transparency | ✅ | ✅ | ❌ | ⚠️ |
| Line/border, dash | ✅ | ✅ | ❌ | ⚠️ |
| Outer shadow (color/blur/offset/angle/opacity) | ✅ | ✅ | ❌ | ❌ |
| Text runs: font/size/bold/italic/color | ✅ | ✅ | partial | ⚠️ |
| `charSpacing` (letter-spacing) / `lineSpacing` | ✅ / ✅ | ✅ | ❌ | ❌ |
| Bullets & numbered lists, indent levels | ✅ | ✅ | ❌ | ⚠️ |
| Image placement + `object-fit` equivalent | ✅ `sizing: contain/cover/crop` | ✅ (manual srcRect) | ❌ | ⚠️ |
| Gradient fills | ❌ → raster fallback | ✅ | ❌ | ❌ |
| Custom page size (px→in) | ✅ `defineLayout` | ✅ | ❌ | ✅ |
| Coordinate model | inches/% (document px/96) | EMU direct | n/a | inches |
| TypeScript types | ✅ bundled | n/a | partial | ❌ |
| Maintenance (last publish) | 2025-06 (v4) | n/a | 2026-05 (but wrong paradigm + paid module) | **2022-06, stale** |
| Advisory status 2026-06-09 | ✅ clean (incl. jszip 3.10.1, image-size ≥1.2.1) | ✅ jszip clean | ✅ | ✅ (but stale) |
| Effort to valid .pptx | Low | Very high | Medium + license cost | Medium, risky output |
| **Verdict** | **Recommended** | Escape hatch only | Rejected | Rejected |

### C. Extraction strategy

| Criterion | C1 `page.evaluate` walk | C2 CDP DOMSnapshot |
|---|---|---|
| Fidelity control (text runs, visibility, transforms) | ✅ full, explicit | ⚠️ indirect (layout text boxes, style whitelist) |
| Complexity | Low–medium (plain DOM APIs) | High (string tables, index decoding) |
| Handles per-slide show/hide iteration | ✅ natural (evaluate after each mutation) | ⚠️ snapshot per state anyway |
| Performance at ≤20 slides | More than sufficient (NFR-4 easily met) | Faster, irrelevant at this scale |
| Testability | ✅ extractor is a pure TS module | ❌ tied to CDP wire format |
| **Verdict** | **Recommended** | Not justified |

---

## Recommendation

1. **Playwright `^1.60.0`** for browser automation. Both candidates are advisory-clean today, but Playwright wins on dependency-tree size (1 vs 6 runtime deps → smaller transitive CVE surface, which matters given the fast-CVE-list rule), hermetic pinned Chromium for reproducible harness tolerances, `addInitScript` for neutralizing slide-hiding JS, and first-class element screenshots. Vet again at install time (`npm audit`, record date in `Issues - Pending Items.md`).
2. **pptxgenjs `^4.0.1`** for PPTX output. It natively covers every primitive the two samples actually need (uniform rounded rects, alpha fills, borders, outer shadows, charSpacing/lineSpacing, bullets, `sizing: cover/contain` images, custom layouts). Known gaps — per-corner radius, gradient fills — are either absent from the samples or explicitly served by the raster fallback; keep jszip-based OOXML post-processing as a documented escape hatch, not a plan-of-record.
3. **In-page `page.evaluate` scene-graph extraction** (C1), normalizing all coordinates to the slide container's rect and dividing by the measured scale ratio — this neutralizes the NBG `#stage` transform generically (FR-3) with zero page-specific code.
4. **`elementHandle.screenshot()` per element** as the sole raster fallback (D1), hiding descendants during capture so text stays native, at ≥ native resolution, with a mandatory warning entry in the `--json` report.
5. **Process the discrepancy:** NBG sample = **20 slides rendered one-at-a-time** (not 11 stacked divs). Slide iteration must support two generic modes: (a) all matched containers present in DOM (generic sample), and (b) single mutable container driven through states — generically implementable by replaying a navigation action (configurable key/`?slide=N` pattern) until the first state recurs, or via an explicit `--slide-count`/`--navigate` flag. AC-2's "exactly 11" must be corrected to 20 (refiner re-run or documented deviation) before the harness is written.

**Px→EMU model:** standardize on CSS px at 96 dpi → inches (`px/96`) for pptxgenjs, equivalent to `EMU = px × 9525`; document in the tool docs (FR/page-geometry requirement). Fonts: write measured first available `font-family` token (e.g. "Aptos") and let PowerPoint resolve (A-6).

## Technical Research Guidance

**Research needed: Yes.** Topics for `technical-researcher` (parallelizable, save under `docs/research/`):

1. **`pptxgenjs-shapes-text-images.md`** — Deep dive on pptxgenjs 4.x: exact option schemas for `addShape`/`addText`/`addImage` (shadow angle/offset semantics vs CSS box-shadow x/y, `rectRadius` units and clamping, `charSpacing` units, `lineSpacing` vs `lineSpacingMultiple`, bullet/indent details, `sizing.crop` srcRect math, `defineLayout` limits, `write({outputType})` for tests), plus z-order rules and any v4 breaking changes vs v3 docs. Depth: implementation-level, with code samples.
2. **`dom-measurement-extraction.md`** — Patterns for the in-page extractor: `Range.getClientRects()` for text-run line boxes, mapping `getComputedStyle` font shorthand to family/weight/style, detecting effective visibility (incl. `opacity:0`, clipped overflow, zero-size), computed `line-height: normal` resolution, reading `text-transform`ed rendered text, robust ancestor-scale normalization (`rect.width / offsetWidth`), and bullet-list structure detection from `display:list-item`/markers. Depth: implementation-level.
3. *(Optional, lower priority)* **`playwright-headless-capture.md`** — `addInitScript` patterns to freeze JS-driven slideshows, `deviceScaleFactor`/viewport interplay for element screenshots inside scaled containers, and deterministic font loading (`document.fonts.ready`) before measurement. Only if topics 1–2 leave gaps.

## Implementation Considerations

- **Slide iteration (the NBG discrepancy, concretely):** Engine flow per mode — Mode A: `document.querySelectorAll(selector).length > 1` → measure each in place. Mode B: exactly one match + a `--navigate` mechanism (e.g. `key:ArrowRight`, or URL template `?slide={n}` with `--slide-count`) → step, wait for stability (`document.fonts.ready` + rAF), re-measure, stop on state recurrence or count. Keep both behind the same scene-graph output so the PPTX writer is mode-agnostic (NFR-2).
- **Exclude non-slide chrome:** measure only within the matched slide subtree — the NBG `.nav` overlay and `#viewport` background fall outside automatically.
- **Font weight quantization:** PPTX runs are effectively regular/bold; map measured weight (200–700 observed) with a documented threshold (≥600 → bold) and record the original weight in the `--json` report.
- **Shadow mapping:** CSS `box-shadow: x y blur color` → pptxgenjs `{offset: hypot(x,y) (pt), angle: atan2(y,x)°, blur, color, opacity from alpha}`; cap blur at pptxgenjs limits; one shadow only (drop additional layers, warn).
- **`.callout` asymmetric radius + `border-left`:** approximate as uniform-rounded (or square) shape + a separate thin accent bar shape — both native; no raster needed.
- **Image resolution:** resolve `img.src` relative to the HTML file (C-6 keeps the asset folder's relative position); missing local asset → actionable error (NFR-5); remote URL → warn + skip/element-snapshot (out of scope rule).
- **Install/vetting sequence (NFR-3/AC-10):** `npm view` latest → bulk-advisory check (already clean today for playwright 1.60.0, pptxgenjs 4.0.1) → pin caret on clean version → `npm install` → `npx playwright install chromium` → `npm audit` zero-HIGH gate → log vetted-on date 2026-06-09 in `Issues - Pending Items.md`.
- **Harness inspection:** unzip the produced .pptx with the already-present `jszip` (transitive of pptxgenjs — add as direct devDependency for the tests) and assert XML facts: slide count, `<a:t>` strings, `<p:sp>`/`<p:pic>` presence, `p:sldSz` EMU, position tolerances (AC-1..AC-7), no picture covering ≥95% slide area (AC-5).
- **Performance:** one browser launch, one page, sequential slide stepping; 20 slides + 6 images well under NFR-4's minute.
- **Determinism for tolerances:** fixed viewport (≥ slide size), `deviceScaleFactor: 1`, wait for `document.fonts.ready`; note that Aptos may be unavailable to Chromium on this Mac → fallback font metrics differ from PowerPoint's; tolerances (≤2% of slide dimension, AC-4) absorb this.

## References

- Refined request: `/Users/giorgosmarinos/office-and-personal/html2pptx/docs/reference/refined-request-html2pptx-converter.md`
- Samples (read in full, 2026-06-09): `samples/generic-dom-sample.html` (146 lines), `samples/nbg-bank-results-public-presentation.html` (187 lines; `slides` array lines 118–139 = 20 entries; `show()` line 172; `?slide=N` line 164)
- npm registry (queried 2026-06-09 via `npm view`): playwright 1.60.0 (Apache-2.0, dep: playwright-core only); puppeteer/puppeteer-core 25.1.0 (Apache-2.0, 6 deps); pptxgenjs 4.0.1 (MIT, modified 2025-06-26, deps jszip ^3.10.1 + image-size ^1.2.1, bundled types); officegen 0.6.5 (last modified 2022-06-22); docxtemplater 3.68.7; jszip 3.10.1
- npm security advisories (bulk endpoint `registry.npmjs.org/-/npm/v1/security/advisories/bulk`, POST 2026-06-09): **no advisories** for playwright@1.60.0, puppeteer@25.1.0, puppeteer-core@25.1.0, pptxgenjs@4.0.1, jszip@3.10.1, docxtemplater@3.68.7, officegen@0.6.5
- pptxgenjs API capabilities verified via Context7 (`/gitbrent/pptxgenjs`, 2026-06-09): ROUNDED_RECTANGLE/rectRadius, fill transparency, line, outer shadow, run-level text options, bullets/indentLevel, addImage sizing contain/cover/crop + rounding + shadow, defineLayout custom inches

## Original Request

> Choose the implementation stack for a generic TypeScript HTML-presentation→PPTX converter that measures the rendered DOM in headless Chromium and emits native editable PPTX objects. Decisions: (A) Playwright vs Puppeteer vs puppeteer-core+system Chrome; (B) pptxgenjs vs docxtemplater-pptx vs hand-built OOXML vs officegen; (C) in-page evaluate DOM walk vs CDP DOMSnapshot; (D) element-level rasterization fallback constraints. Verify the sample files on this machine to ground feature requirements.
