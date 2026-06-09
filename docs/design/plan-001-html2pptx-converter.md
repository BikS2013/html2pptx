# Plan 001 — html2pptx: generic HTML-presentation → PPTX converter

**Provenance chain:**
- REFINED_REQUEST_FILE: `docs/reference/refined-request-html2pptx-converter.md` (rev 2 — NBG = 20 slides, dual iteration modes)
- INVESTIGATION_FILE: `docs/reference/investigation-html2pptx-converter.md`
- TECHNICAL_RESEARCH_FILES: `docs/research/pptxgenjs-shapes-text-images.md`, `docs/research/dom-measurement-extraction.md`
- CODEBASE_SCAN_FILE: *(skipped — greenfield; samples/ are read-only fixtures)*

## Objective

TypeScript CLI that converts an HTML presentation (one DOM container per slide, fixed pixel geometry) into a **native, editable** PPTX: text → text boxes, fills/borders/radius/shadows → shapes, images → positioned pictures. Full-slide screenshots forbidden; element-level rasterization only as warned fallback (gradients, unsupported visuals).

## Stack (from investigation)

- **Playwright ^1.60** (hermetic Chromium, `deviceScaleFactor: 1`)
- **pptxgenjs ^4.0.1** (defineLayout inches, addText/addShape/addImage)
- In-page `page.evaluate` DOM walk → intermediate representation (IR) → pptxgenjs writer
- **jszip** (dev) for the PPTX validation harness

## Decisions on research open questions

1. **One `addText` per block element** (not per-line splitting) — PPTX re-wraps in a box of identical width; per-line splitting is a v2 refinement.
2. **Asymmetric radii / single-side borders** (NBG `.callout`): approximate — uniform `rectRadius` = average of corners; left-accent border becomes a separate thin accent rectangle. Warned in output.
3. **Stepped iteration via `?slide=N` page reload** per index + `document.fonts.ready` + 150 ms settle; no `addInitScript` freeze in v1.

## Module map

| File | Responsibility |
|---|---|
| `src/index.ts` | CLI: `html2pptx <input.html> [-o out.pptx] [--mode auto\|static\|stepped] [--slide-selector <css>] [--stage-selector <css>] [--max-slides N] [--json]`. Documented CLI defaults are interface behavior (per refined request carve-out), NOT config fallbacks. |
| `src/types.ts` | IR types: `SlideIR { width, height, background, elements: ElementIR[] }`; `ElementIR = ShapeIR \| TextIR \| ImageIR \| RasterIR` with px geometry + style fields |
| `src/browser.ts` | Playwright launch/teardown, page load (file:// URL), fonts.ready, viewport |
| `src/iterate.ts` | Mode auto-detect: ≥2 matches of slide selector in flow → static; else global `slides` array / single stage → stepped (`?slide=N` reload loop). Returns per-slide extraction results |
| `src/extract.ts` | The in-page evaluate function (serialized): DOM walk in document order (= paint order ≈ z-order), visibility guards (zero-rect, visibility, opacity), scale normalization (`rect.width / offsetWidth` of slide container), classification: bg/border/shadow → shape; direct text nodes → text (runs w/ computed styles, text-transform applied manually, letter-spacing `normal` guard, bullets from `ul/ol`); `img` → image (currentSrc, object-fit math); gradient background / unsupported → raster flag |
| `src/convert.ts` | IR → pptxgenjs: px→inch (/96), px→pt (×0.75), rgba→hex+transparency, weight≥600→bold, `rectRadius = r/min(w,h)` cap 0.5, shadow `{type:'outer', angle: atan2 CW-from-right, offset, blur, opacity}`, lineSpacing omitted when `normal`, image `sizing {type:'cover'\|'contain', …}`; insertion order = z-order |
| `src/raster.ts` | `elementHandle.screenshot({ style })` hiding text descendants, `omitBackground`, placed as image; emits warning |
| `src/warn.ts` | Warning collector; `--json` report (slide count, object counts, warnings) |
| `test_scripts/validate-pptx.ts` | Opens .pptx with jszip: asserts slide count, native `<a:t>` text presence, shape/pic presence, **no slide-sized single picture** (anti-screenshot rule), geometry sanity (objects within page bounds) |
| `test_scripts/run-harness.ts` | Converts generic (3 slides), NBG (20 slides), synthetic fixture (`test_scripts/fixtures/synthetic.html`) and runs all validations; exit non-zero on any failure |

## Key conversion table (from research — exact formulas)

| CSS | PPTX | Formula |
|---|---|---|
| px position/size | inches | `px / 96` |
| font-size px | pt | `px × 0.75` |
| letter-spacing px | charSpacing pt | `× 0.75`, guard `"normal"` |
| border-radius px | rectRadius | `r / min(w,h)`, cap 0.5, longhands only |
| box-shadow | shadow outer | first non-inset layer; angle = `atan2(dy,dx)` deg CW-from-right; opacity from alpha |
| rgba() | hex + transparency | regex parse; `transparency = (1−a)×100` |
| font-weight | bold | `≥600 → true` (thin weights documented approximation) |
| object-fit cover/contain | sizing | crop math from natural size vs box |
| gradient fill | — | NOT supported natively → raster fallback + warning |

## Steps

1. Scaffold (vetted pinned deps: playwright, pptxgenjs, jszip; tsc strict NodeNext; no ts-node).
2. `types.ts` → `extract.ts` (pure in-page fn, unit-testable string) → `browser.ts`/`iterate.ts`.
3. `convert.ts` + `raster.ts` + `warn.ts` + CLI.
4. Harness: synthetic fixture + `validate-pptx.ts` + `run-harness.ts`.
5. Run on both samples; iterate until all acceptance checks green; record vetting + pendings in Issues file.
6. Docs (README, project-design, project-functions, configuration-guide n/a — CLI flags documented in README) + `/tool-conventions scaffold html2pptx`.

## Out of scope (v1)

Per-line text splitting, multi-layer shadows (first layer only), per-corner radii (averaged), gradient native fills, fonts embedding, charts/SVG vectorization (raster fallback), animations/transitions.

## Acceptance

Per refined request rev 2: generic=3 slides, NBG=20 slides, native text/shape/image objects present, no full-slide screenshot, ≤2% geometric tolerance on spot-checked elements, harness one-command repeatable, third synthetic fixture proves genericity.
