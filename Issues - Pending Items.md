# Issues - Pending Items

## Pending items

1. **[v2] Rounded-rect image masks** — images clipped by a rounded `overflow:hidden` parent
   (NBG `.cover-photo`, 26px radius) are placed with square corners and a warning. A v2
   could post-process the OOXML (jszip) to swap the pic `prstGeom` for a rounded geometry.
2. **[v2] Per-corner border-radius** — asymmetric radii (NBG `.callout`: `0 18px 18px 0`) are
   averaged to a uniform `rectRadius`. Exact rendering needs `custGeom` / `round2SameRect`
   post-processing.
3. **[v2] Per-line text splitting** — one text box per block element; PowerPoint re-wraps
   within the same box width. Long justified paragraphs may break lines slightly differently
   than Chromium.
4. **[v2] Numeric font weights** — CSS weights 200–300 (NBG thin headings) render as regular
   weight in PPTX (OOXML runs support only bold on/off).
5. **[v2] Remote image download** — http/https image sources are skipped with a warning;
   an opt-in `--fetch-remote` flag could download them.
6. **[v2] Multi-layer box-shadows** — only the first non-inset layer is converted.
7. **[low] pptxgenjs `margin` array order** — assumed `[top, right, bottom, left]` per the
   research notes; the library source has a long-standing units/order TODO. Paddings in both
   samples are near-symmetric so any mis-order is visually negligible; verify empirically if
   a future deck uses strongly asymmetric padding.
8. **[low] Stepped decks without `?slide=N` support** — the stepped iterator drives decks via
   the URL parameter only. Decks navigable solely by keyboard/JS API would need a
   `--step-action` mechanism (deferred; flagged in the design research).

## Dependency vetting log

| Date | Package | Version pinned | Vetting result |
|---|---|---|---|
| 2026-06-09 | playwright | ^1.60.0 | Latest stable (fast-CVE list package — pulled newest major/minor); `npm audit` after install: **0 vulnerabilities** |
| 2026-06-09 | pptxgenjs | ^4.0.1 | Latest stable on registry; no known advisories; audit clean |
| 2026-06-09 | jszip (dev) | ^3.10.1 | Latest stable; ≥3.8 fixes prior prototype-pollution/path advisories; audit clean |
| 2026-06-09 | typescript (dev) | ^6.0.3 | Latest stable; build-time only |
| 2026-06-09 | @types/node (dev) | ^25.9.2 | Types only |

`npm audit` at delivery: **found 0 vulnerabilities** (zero HIGH-or-above — AC-10 satisfied).

## Completed items

1. **NBG stepped-mode detection failure (fixed 2026-06-09)** — Initial auto-detection probed
   `window.slides`, but the NBG sample declares `const slides = [...]` at top level, which
   creates a *global lexical binding*, not a window property — detection fell back to static
   mode and converted only 1 of 20 slides. **Solution:** the probe now also evaluates
   `new Function('return typeof slides !== "undefined" ? slides : undefined')()` in the page,
   which sees the global lexical environment. Both binding styles are now detected
   (`src/iterate.ts`, `probePage`). Harness asserts NBG = 20 slides.
2. **Harness key-string expectation typo (fixed 2026-06-09)** — the NBG closing-slide
   expectation string omitted the `"Simple rule: "` prefix present in the source deck;
   corrected in `test_scripts/run-harness.ts` (converter output was correct).
