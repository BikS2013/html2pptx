# Project Design — html2pptx

**Status:** v0.1.0 implemented & harness-validated (2026-06-09)

**Evidence chain:** `docs/reference/refined-request-html2pptx-converter.md` (rev 2) → `docs/reference/investigation-html2pptx-converter.md` → `docs/research/pptxgenjs-shapes-text-images.md` + `docs/research/dom-measurement-extraction.md` → `docs/design/plan-001-html2pptx-converter.md`

## Problem

Convert HTML presentations (one DOM container per slide, fixed pixel geometry) into **native, editable** PPTX — text as text boxes, styled containers as shapes, images as pictures — explicitly avoiding full-slide screenshots, so the output is editable in PowerPoint.

## Architecture

```
input.html ──► Playwright (headless Chromium, deviceScaleFactor:1)
                  │  load + document.fonts.ready + settle
                  ▼
            iterate.ts  ── mode auto-detect ──┬─ static: querySelectorAll(slideSelector) in flow
                  │                           └─ stepped: ?slide=N reload per index (JS slideshows)
                  ▼
            extract.ts (in-page evaluate, document order = z-order)
                  │  scale-normalized border-box rects + computed styles
                  ▼
            SlideIR  { background, elements: Shape | Text | Image | Raster }
                  ▼
            convert.ts ──► pptxgenjs (inches=px/96, pt=px×0.75) ──► .pptx
                  │
            raster.ts (element screenshot, text hidden — gradients only, warned)
```

### Key decisions (rationale in investigation/research docs)

| Decision | Rationale |
|---|---|
| Playwright ^1.60 hermetic Chromium | reproducible measurements; advisory-clean at vetting; deviceScaleFactor:1 keeps CSS px 1:1 |
| pptxgenjs ^4.0.1 | native rounded rects, alpha fills, outer shadows, charSpacing (incl. negative), bullets, image cover/contain crop |
| In-page DOM walk (not CDP snapshot) | simpler, sufficient at ≤20 slides; TreeWalker + getBoundingClientRect + getComputedStyle |
| Scale normalization `rect.width / offsetWidth` | generically neutralizes ancestor transforms (NBG #stage scale) without parsing transform strings |
| Stepped mode via `?slide=N` reload (1-indexed) | NBG-style JS slideshows materialize one slide at a time; URL param is the cleanest generic iterator |
| `slides` lexical-binding probe via `new Function` | NBG declares `const slides` (not window property) — discovered during harness iteration |
| Document order = insertion order = z-order | pptxgenjs has no reorder API; DOM paint order approximates stacking for these layouts |
| Element-level raster fallback ONLY (warned) | gradients/unsupported visuals; full-slide screenshots violate the core requirement |

### Documented v1 approximations (each emits a warning)

- Font weights → bold boolean (≥600); thin 200–300 render as regular.
- Asymmetric border-radius → averaged uniform radius; single-side borders → separate accent rectangle.
- box-shadow: first non-inset layer only.
- Rounded images placed rectangular (no rounded-rect mask in pptxgenjs).
- line-height `normal` → omitted (PowerPoint default).

## Validation harness (acceptance evidence)

`npm run harness` converts 3 fixtures (generic 3 slides, NBG 20 slides, synthetic 2 slides with `.page` selector) and asserts via jszip on the OOXML: slide counts, non-empty native `<a:t>` on every slide, expected shape/picture minimums, key source strings present as text, **anti-screenshot rule** (no picture ≥95% of page area), geometry within page bounds (2% tolerance). Result at v0.1.0: **24/24 PASS**; NBG = 284 text / 156 shapes / 21 images / 0 rasters.

## Module map

See `docs/design/plan-001-html2pptx-converter.md` §Module map — implemented 1:1 (src/index.ts, types.ts, browser.ts, iterate.ts, extract.ts, convert.ts, raster.ts, warn.ts; test_scripts/validate-pptx.ts, run-harness.ts, fixtures/synthetic.html).
