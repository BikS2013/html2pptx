---
language: typescript
framework: none
package_manager: npm
build_command: "npm run build"
test_command: "npm run harness"
lint_command: null
entry_points:
  - src/index.ts
  - src/extract.ts
  - src/convert.ts
last_scanned_commit: 254c701993ec97eb2224c0a74b4d1748dcc5e7b8
scanned_for_request: upstream-translator-fixes
scanned_at: "2026-06-10T00:00:00Z"
---

# Codebase Scan — html2pptx

## 1. Project Overview

TypeScript/Node ≥ 20 CLI tool (`html2pptx`) that converts HTML slide presentations to
native-editable PPTX. The pipeline is: Playwright headless Chromium → in-page DOM
extractor (`src/extract.ts`) → Intermediate Representation (IR) → pptxgenjs writer
(`src/convert.ts`) → `.pptx` file. Build system is the TypeScript compiler (`tsc`);
`dist/` is the compiled output. The harness (`test_scripts/run-harness.ts`) converts four
fixtures and validates PPTX structure using jszip (currently a devDependency).

---

## 2. Module Map

| Path | Purpose | Representative Symbols |
|---|---|---|
| `src/types.ts` | All shared IR type definitions (extractor ↔ converter boundary) | `ShapeIR`, `TextRunIR`, `ImageIR`, `SlideIR`, `ConvertOptions` |
| `src/index.ts` | CLI entry point + programmatic `runConversion` API; arg parsing | `runConversion`, `parseArgs`, `main` |
| `src/extract.ts` | In-page DOM extractor (serialized into Chromium via `page.evaluate`). Walks the DOM, collects shapes, text runs, images, raster fallbacks | `extractSlide`, `collectRuns`, `parseBoxShadow`, `normRect` |
| `src/convert.ts` | IR → pptxgenjs writer; font weight logic, shadow/radius tuning constants | `buildPptx`, `addShape`, `addText`, `addImage`, `resolveImageData` |
| `src/iterate.ts` | Slide iteration: auto/static/stepped mode detection, per-slide extraction loop, raster capture coordination | `iterateSlides`, `extractWithRasters`, `isolateSlide`, `probePage` |
| `src/browser.ts` | Playwright Chromium lifecycle helpers | `openBrowser`, `closeBrowser`, `loadAndSettle` |
| `src/raster.ts` | Element-level PNG raster capture (gradient fallback only) | `captureElementBackground` |
| `src/warn.ts` | Warning aggregation across extractor and converter | `WarningCollector` |
| `test_scripts/run-harness.ts` | Harness: converts 4 fixtures (generic, nbg, synthetic, synthetic-hidden), calls `validatePptx` per case | `main`, `CASES`, `HarnessCase` |
| `test_scripts/validate-pptx.ts` | PPTX structural validator using jszip: slide count, native text, fills, pics, geometry sanity, anti-screenshot | `validatePptx`, `Expectation`, `CheckResult` |
| `test_scripts/fixtures/` | `synthetic.html`, `synthetic-hidden.html` — synthetic harness inputs | (HTML data) |
| `samples/` | `generic-dom-sample.html`, `nbg-bank-results-public-presentation.html` — real-world conversion targets | (HTML data) |
| `docs/design/` | Plan, project-design, project-functions documents | (markdown) |
| `docs/reference/` | Reference artifacts: investigation, refined-requests, scan outputs | (markdown) |
| `docs/research/` | Technical research notes (pptxgenjs API, etc.) | (markdown) |

---

## 3. Conventions

- **Import style — named ES module imports with `.js` extensions** (`src/index.ts:15-22`): all inter-module imports use named exports and explicit `.js` suffixes (e.g. `import { buildPptx } from './convert.js'`). Module resolution is `NodeNext` (`tsconfig.json:7`); no default exports anywhere in the project.

- **Self-contained in-page code** (`src/extract.ts:1-9`): `extractSlide` is serialized into Chromium via `page.evaluate`. All helpers (`parseRgb`, `collectRuns`, `parseBoxShadow`, etc.) are declared as nested functions inside the exported function body. No closure references to module scope; only erased type imports are allowed at the top level of the file.

- **IR as pure data** (`src/types.ts`): the extractor produces plain JSON-serializable objects matching the IR interfaces. No class instances cross the `page.evaluate` boundary. All geometry is in CSS pixels, normalized to slide-container coordinates.

- **Named tuning constants at module top** (`src/convert.ts:28-33`): calibration values (`SHADOW_OPACITY = 0.1`, `RADIUS_SCALE = 1.8`, `LIGHT_WEIGHT_MAX = 300`) are declared as named `const` at the top of `convert.ts`, not scattered inline. New calibration factors (R7 blur/spread factors, R2 face map) should follow the same pattern.

- **WarningCollector threading** (`src/index.ts:37`, `src/iterate.ts:77`, `src/convert.ts:55`): a single `WarningCollector` instance is created in `runConversion` and passed through the entire pipeline. Both extractor warnings (forwarded from `ir.warnings`) and converter warnings are collected via `warn.addForSlide(slideNumber, msg)` or `warn.add(msg)`. New modules must accept and use the same `warn` reference — do not `throw` for recoverable situations; emit a warning and degrade gracefully.

- **Error vs. warning discipline** (`src/index.ts:28-35`, `src/convert.ts:223`): missing required inputs (`inputHtmlPath`, zero slides) throw; degraded-quality situations (unsupported image type, remote image, non-uniform border) warn. The configuration rule (no fallbacks; missing required config throws, optional override absence uses built-in default) is already established for CLI args.

---

## 4. Integration Points

### R1 — Freeze browser line breaks

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/extract.ts` | 89–143 (`collectRuns`), 126 (`breakLine` on `<BR>` only) | **Primary change site.** Replace `<BR>`-only break detection with `Range.getClientRects()` line grouping; emit one run per rendered line with `breakLine: true` on the line's last run. Must preserve style-boundary run splits within a line. |
| `src/convert.ts` | 136–175 (`addText`), 158 (`wrap: true`) | **Secondary change site.** Accept a new `frozenLines` flag on `TextIR` (or derive from run structure) and emit `wrap: false` when lines are frozen. |
| `src/types.ts` | 53–67 (`TextRunIR`), 69–82 (`TextIR`) | **IR extension.** Add `frozenLines?: boolean` to `TextIR` so the converter knows to suppress re-wrapping. The existing `breakLine?: boolean` on `TextRunIR` (line 66) is reused for per-run break markers; no removal needed. |

**New harness checks needed:** `wrap="0"` present on frozen text boxes; each rendered line yields exactly one run group per Chromium line.

---

### R2 — Full font weight→face map

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/convert.ts` | 139 (`fontFace: r.weightNum <= LIGHT_WEIGHT_MAX ? ...`), 31 (`LIGHT_WEIGHT_MAX`) | **Primary change site.** Replace the two-branch weight→face logic with a lookup into a `DEFAULT_FACE_MAP` constant (covering ≥9 families, all weight grades including 600/SemiBold). |
| `src/index.ts` | 56–143 (`parseArgs`, `usage`, `ConvertOptions`) | **CLI extension.** Add `--face-map <file.json>` option. Parse and validate (file must exist and be valid JSON when provided; absence is not an error). Thread the loaded map into `ConvertOptions` → `buildPptx`. |
| `src/types.ts` | 137–144 (`ConvertOptions`) | **IR extension.** Add optional `faceMap?: Record<string, Record<number, string>>` to `ConvertOptions`. |

**New harness checks needed:** weight-600 text carries the family's SemiBold face name in OOXML `<a:latin typeface="..."/>`; `--face-map` override overrides a default entry; invalid file path aborts.

---

### R3 — Visible ::before/::after pseudo-elements

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/extract.ts` | 228–456 (main DOM walk loop) | **Primary change site.** After processing each `el`, query `getComputedStyle(el, '::before')` and `getComputedStyle(el, '::after')`; detect painted pseudo-elements; approximate rect from host rect + pseudo positioning; push as `ShapeIR`. Must remain inside `extractSlide` (self-contained serialized code). |
| `src/types.ts` | 41–51 (`ShapeIR`) | No type changes needed — pseudo-elements emit standard `ShapeIR` objects. |

**Caution:** the pseudo-element detection logic must be declared as an additional nested helper inside `extractSlide` to satisfy the self-containment constraint.

---

### R4 — Exact object-fit: cover crops

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/extract.ts` | 263–285 (image extraction block) | **Primary change site (if crop computed at extraction time).** For `objectFit === 'cover'`, compute `srcRect` crop percentages using `naturalWidth`/`naturalHeight` and `rect`; store on `ImageIR`. |
| `src/types.ts` | 84–95 (`ImageIR`) | **IR extension.** Add optional `srcRect?: { left: number; right: number; top: number; bottom: number }` (0–100 percentages) to `ImageIR`. |
| `src/convert.ts` | 177–215 (`addImage`) | **Secondary change site.** Use `ImageIR.srcRect` when present to set `sizing: { type: 'crop', ... }` with exact percentages instead of the current generic `'cover'`. |

**Alternative route (R6 OOXML pass):** if `pptxgenjs sizing: 'crop'` does not expose exact `srcRect` values, the R6 patch module becomes the landing site for this fix; `ImageIR` still carries the computed crop data for the patcher to use.

---

### R5 — Pre-composite alpha fills under shadows

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/convert.ts` | 92–133 (`addShape`), 99–102 (fill application) | **Primary change site.** Before emitting a shape's fill, detect `fill.transparency > 0` AND `shadow` present AND slide background is solid; alpha-composite and emit opaque fill. |
| `src/types.ts` | 109–118 (`SlideBackgroundIR`) | **Read-only access.** `background.fill` (line 111) holds the solid slide background color; `background.needsRaster` (line 113) indicates non-solid — skip compositing when `needsRaster` is true. |

`buildPptx` already has access to `slideIR.background` at the loop level (`src/convert.ts:236`); thread the background color down into `addShape` as a parameter.

---

### R6 — Post-OOXML patch pass (New Integration Point)

| File | Lines | Role |
|---|---|---|
| `src/convert.ts` | 289–294 (file write at end of `buildPptx`) | **Hook site.** After `fs.writeFileSync(outputPath, buffer)`, call the new OOXML patcher (if any shapes with rounded-image or per-corner radii are present). |
| `package.json` | 24–27 (`devDependencies`) | **Dependency promotion.** Move `jszip` from `devDependencies` to `dependencies` following the project vetting procedure. |
| **`src/patch-ooxml.ts`** | — | **New module (New Integration Point).** Does not yet exist. Recommended landing: `src/patch-ooxml.ts`, consistent with the flat `src/` convention. Exports `patchOoxml(outputPath: string, targets: PatchTarget[]): Promise<void>` where `PatchTarget` carries shape name/ID plus the patch type (`roundedImageMask`, `perCornerRadius`). |
| `src/types.ts` | — | **IR extension.** Add `shapeName?: string` to `ShapeIR` and `ImageIR` so the converter can assign deterministic names that the patcher uses to locate target elements in the XML. |
| `src/convert.ts` | 92–133 (`addShape`), 177–215 (`addImage`) | **Name assignment.** When emitting shapes/images that need OOXML patching, set `name:` on the pptxgenjs options so the OOXML `<p:cNvPr name="...">` is deterministic. |
| `test_scripts/validate-pptx.ts` | 57–177 (`validatePptx`) | **Harness extension.** Add checks: rounded-clipped images carry `prstGeom` with `prst="roundRect"` (or `custGeom`); per-corner-asymmetric shapes carry `custGeom`. |

**Patch 3 (R6.4 — corner-radius unit issue):** current scaling is at `src/convert.ts:128–130` (`rectRadius = r / min(w,h)`, capped 0.5). The R6 requirement is verify-then-fix; the verification step is read-only on the OOXML output and does not require a new module.

---

### R7 — Box-shadow spread compensation

**In Scope**

| File | Lines | Role |
|---|---|---|
| `src/extract.ts` | 153–181 (`parseBoxShadow`) | **Primary change site.** `lengths[3]` (spread, line 171 comment "ignored") must be captured and stored in `ShadowIR`. |
| `src/types.ts` | 31–39 (`ShadowIR`) | **IR extension.** Add `spreadPx: number` to `ShadowIR`. |
| `src/convert.ts` | 112–120 (`addShape`, shadow block), 28 (`SHADOW_OPACITY`), 29 (`RADIUS_SCALE`) | **Secondary change site.** Apply `blur' = blurFactor × (blur + spread)`, `dist' = distFactor × (blur + spread)`, `alpha' = alpha × alphaFactor` using the three named constants. Add `BLUR_FACTOR = 2.0`, `DIST_FACTOR = 1.0`, `ALPHA_FACTOR = 0.9` alongside existing tuning constants. |
| `src/index.ts` | 56–143 | **CLI extension (optional).** Add `--shadow-calibration <file.json>` override consistent with `--face-map` pattern if implementation phase adopts that mechanism. |

---

### Out of Scope for this request

| Module | Reason |
|---|---|
| `src/iterate.ts` | Slide iteration logic is unchanged; no new behaviors touch mode detection or the raster-capture loop. |
| `src/browser.ts` | Chromium lifecycle is unchanged. |
| `src/raster.ts` | Element-raster capture is unchanged (R3 pseudo-elements use `ShapeIR`, not rasters). |
| `test_scripts/fixtures/synthetic.html`, `synthetic-hidden.html` | Existing fixtures cover regression; new fixture content may be added for R1/R4 harness checks but the existing fixtures are not modified. |
| `docs/design/project-design.md`, `docs/design/project-functions.md` | Read-only for the scanner; must be updated per C4 post-implementation. |
| `samples/` | Read-only reference inputs; not modified by the converter. |
| `TranslatorHtmlPpt` project | Explicitly out of scope (refined request §Scope). |

---

## 5. Notes

- **jszip dual-role tension:** `jszip` is currently a `devDependency` used only in `test_scripts/validate-pptx.ts`. Promoting it to a runtime dependency (R6) is straightforward but must follow the project's dependency-vetting procedure (advisory check, pin against clean version, `npm audit` post-install, vetting-log entry in `Issues - Pending Items.md`). The existing pin `^3.10.1` has already been vetted (see the vetting log entry dated 2026-06-09); the promotion step needs a fresh audit run and a log update.

- **`extractSlide` self-containment constraint:** `src/extract.ts` is serialized verbatim into Chromium via `page.evaluate`. Any new logic for R1 (`Range.getClientRects`) and R3 (pseudo-element detection) must be added as nested function declarations *inside* `extractSlide`. Helper functions at module scope will not be available at runtime in the browser context — this is the most common pitfall for changes to this file.

- **`ShadowIR` spread field is a pure IR addition (R7):** `parseBoxShadow` currently discards `lengths[3]` with an explicit comment ("spread ... ignored", `src/extract.ts:171`). Adding `spreadPx` to `ShadowIR` and capturing it there is a minimal, non-breaking change — all existing harness cases will pass as long as `spreadPx = 0` does not alter the output formula when spread is absent (confirmed by R7.3's regression requirement).

- **Harness check count may grow past 24 (per A7):** the acceptance criteria require all pre-existing checks pass, not that the count stays at 24. The current harness runs 4 cases × 6 checks = 24 checks. New checks for R1 (`wrap:false`), R2 (face names), R4 (`srcRect`), and R6 (`prstGeom` swap) will increase this count; the harness exit code behavior (exit 1 on any failure) is correct and does not need to change.
