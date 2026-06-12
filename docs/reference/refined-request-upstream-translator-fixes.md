# Refined Request: Upstream 7 Fidelity Fixes from TranslatorHtmlPpt into the Converter

## Category
Development

## Objective
Upstream seven fidelity improvements — already proven in the sibling post-conversion corrector project `/Users/giorgosmarinos/contentwork/TranslatorHtmlPpt` — into the `html2pptx` converter (`/Users/giorgosmarinos/contentwork/html2pptx-converter-fable-5`), so that the converter produces visually correct, native-editable PPTX output at generation time instead of relying on post-hoc OOXML repair. Success means the converter's raw output for the two existing sample decks no longer triggers the corresponding translator fix rules, while the converter remains a generic, deck-agnostic tool and the existing validation harness continues to pass.

## Scope

### In scope
1. **R1 — Freeze browser line breaks** in the extractor/converter (per-line runs with forced breaks, `wrap: false`).
2. **R2 — Full font weight→face map** with a `--face-map <file.json>` CLI override.
3. **R3 — Extraction of visible `::before`/`::after` pseudo-elements** as ordinary shapes.
4. **R4 — Exact `object-fit: cover` crops** via computed `srcRect` crop percentages.
5. **R5 — Pre-compositing of semi-transparent fills when a box-shadow is present** (opaque composite over the solid slide background).
6. **R6 — Post-OOXML patch pass** (jszip): rounded-corner image masks, per-corner radii via `custGeom`, verification/fix of the pptxgenjs corner-radius unit issue.
7. **R7 — Box-shadow spread compensation** folded into the blur/offset approximation with overridable calibrated defaults.
- Promotion of `jszip` from devDependency to runtime dependency (subject to the project's dependency-vetting procedure).
- Harness coverage for the new behaviors where feasible (extending `test_scripts/run-harness.ts` and, if needed, the fixtures).
- Updating `Issues - Pending Items.md` (items closed: per-line text splitting, numeric font weights, rounded-rect image masks, per-corner border-radius) and the design/functions documentation per project conventions.

### Out of scope
- Any change to the TranslatorHtmlPpt project itself — it remains untouched and continues to serve as the downstream verification layer.
- Deck-specific (e.g., NBG-specific) hacks or hardcoded behavior in the converter; only generic logic with overridable calibration constants.
- Other pending items not listed above (remote image download, multi-layer box-shadows, `margin` array order, stepped decks without `?slide=N`).
- Visual-regression infrastructure beyond the existing harness (e.g., new pixel-diff pipelines) unless trivially reusable.
- Version-control operations (commits, branches, tags).

## Requirements

Reference implementation for every technique: the TranslatorHtmlPpt source at the cited locations. The converter must reproduce the *technique*, adapted to its IR/pipeline — not copy-paste translator code verbatim.

### R1 — Freeze browser line breaks
1.1. Replace the current break detection — `breakLine` set only on explicit `<br>` (`src/extract.ts:126`) — with rendered-line freezing: walk text content with `Range.getClientRects()`, group word rects into rendered lines by vertical position, and emit one text run per rendered line with a forced break (technique: `TranslatorHtmlPpt/src/truth.ts:175-191`).
1.2. Set `wrap: false` on text boxes whose lines are frozen (currently hardcoded `wrap: true` at `src/convert.ts:158`), so PowerPoint cannot re-wrap.
1.3. Per-line splitting must preserve all existing run-level styling boundaries (font, weight, color, italic, letter-spacing): a rendered line that crosses a style boundary must yield multiple runs on that line, with the forced break only on the line's last run.
1.4. Existing bullet/numbered-list handling and paragraph spacing must remain correct after splitting.
1.5. Closes pending item 3 ("Per-line text splitting") in `Issues - Pending Items.md`.

### R2 — Full font weight→face map
2.1. Replace the naive `weightNum <= 300 → "<Family> Light"` mapping (`src/convert.ts:139`) with a weight→face-name map per font family, ported from the translator's `DEFAULT_FACE_MAP` (`TranslatorHtmlPpt/src/util.ts:34-127`), covering at minimum: Aptos, Segoe UI, Roboto, Montserrat, Open Sans, Lato, Poppins, Inter, Helvetica Neue — including weight 600 (SemiBold) and other family-specific face names.
2.2. Add a `--face-map <file.json>` CLI option that overrides/extends the built-in defaults. The option is OPTIONAL: when absent, the built-in default map applies (this is an override, not a required configuration value — no exception raised when absent). When the flag IS provided but the file is missing or invalid JSON, raise an error (no silent fallback).
2.3. Families absent from the map keep current behavior (plain family name, `bold` flag from weight ≥ 600).
2.4. Closes pending item 4 ("Numeric font weights").

### R3 — Visible ::before/::after pseudo-elements
3.1. During extraction, for each element query `getComputedStyle(el, '::before')` and `getComputedStyle(el, '::after')`; detect pseudo-elements that paint visible content/background (technique: `TranslatorHtmlPpt/src/truth.ts:226-247` and `426-446`).
3.2. Approximate the pseudo-element rect from the host element's rect plus the pseudo's positioning/sizing styles, and emit it as an ordinary `ShapeIR` so it flows through the existing shape pipeline (fill, radius, shadow, z-order).
3.3. Pseudo-elements with `display: none`, `content: none`, zero-size, or fully transparent paint must be skipped.

### R4 — Exact object-fit: cover crops
4.1. For images with `object-fit: cover`, compute the exact CSS crop from the already-extracted `naturalWidth`/`naturalHeight` and the box rect, and emit precise `srcRect`-style crop percentages (technique: `TranslatorHtmlPpt/src/apply-fixes.ts:204-215`).
4.2. Implementation may use pptxgenjs `sizing: { type: 'crop', ... }` or the R6 post-OOXML pass — whichever yields exact `srcRect` values; the implementation phase decides.
4.3. Non-cover `object-fit` values keep their current handling.

### R5 — Pre-composite alpha fills under shadows
5.1. At conversion time, detect shapes that combine a semi-transparent (alpha < 1) fill with a box-shadow over a solid slide background, and replace the fill with the opaque color obtained by alpha-compositing the fill over that background color (purpose served by the translator's `set-fill` rule).
5.2. Apply only when the effective backdrop is a solid color that can be determined; otherwise leave the alpha fill untouched (PowerPoint's gray-tint artifact is preferable to a wrong composite).
5.3. Shapes with alpha fills but NO shadow keep their transparency.

### R6 — Post-OOXML patch pass
6.1. Add a pipeline step that runs after pptxgenjs writes the `.pptx`: re-open the file with `jszip`, apply targeted XML patches, and rewrite it in place.
6.2. Patch 1 — rounded-corner image masks: swap the `prstGeom` on `p:pic` elements for images clipped by a rounded `overflow:hidden` parent (technique: `TranslatorHtmlPpt/src/apply-fixes.ts:227-261`). Closes pending item 1.
6.3. Patch 2 — per-corner radii: emit `custGeom` (or `round2SameRect`-family geometry) for shapes with asymmetric border radii (technique: `apply-fixes.ts:280+`). Closes pending item 2.
6.4. Patch 3 — verify and, if confirmed, fix the pptxgenjs corner-radius unit issue (`rectRadius` scaling at `src/convert.ts:128-130`) so uniform radii are dimensionally exact in the OOXML.
6.5. The patched file must remain a valid PPTX: it must open without repair prompts in PowerPoint and continue to pass the harness's structural checks.
6.6. Promote `jszip` to a runtime dependency following the project's dependency-vetting procedure (advisory check, pin against the verified clean version, audit run, vetting-log entry in `Issues - Pending Items.md`).
6.7. The converter must associate the OOXML patch targets with the correct shapes/pictures deterministically (e.g., via shape names or IDs assigned at generation time), not by fragile positional matching.

### R7 — Box-shadow spread compensation
7.1. Fold the currently dropped `spread` parameter into the shadow approximation: `blur' = blurFactor × (blur + spread)`, `dist' = distFactor × (blur + spread)`, `alpha' = alpha × alphaFactor`, with defaults `blurFactor = 2.0`, `distFactor = 1.0`, `alphaFactor = 0.9` (calibrated values from `TranslatorHtmlPpt/profiles/nbg.json`).
7.2. The three factors are built-in defaults and must be overridable (mechanism decided at implementation time — e.g., CLI flags or an optional calibration JSON consistent with R2's override pattern). As with R2.2, the override is optional; only an explicitly provided but unreadable/invalid override file raises an error.
7.3. Shadows with `spread = 0` must render no differently than an equivalent calibration of today's output (no regression on decks without spread).

### Cross-cutting
C1. All new code in TypeScript, integrated into the existing module layout under `src/` (extractor logic in the page-evaluated extraction, conversion logic in `src/convert.ts`, new OOXML pass as its own module).
C2. The converter remains fully generic: no sample-/customer-specific branches; all calibration constants are defaults with override paths.
C3. `npm run harness` (4 fixtures, 24 checks, `test_scripts/run-harness.ts`) must keep passing; add harness checks covering the new behaviors where feasible (at minimum: frozen line breaks / `wrap:false`, face-map output for weight 600, presence of `srcRect` crop, post-OOXML `prstGeom` swap).
C4. Update `docs/design/project-design.md` and `docs/design/project-functions.md` per project conventions; move the four closed items in `Issues - Pending Items.md` to "Completed items" with their solutions documented.

## Constraints
- **Language/stack:** TypeScript, Node ≥ 20, existing pipeline (Playwright measurement → IR → pptxgenjs → new OOXML pass).
- **Reference authority:** `/Users/giorgosmarinos/contentwork/TranslatorHtmlPpt` is the authoritative reference implementation for every technique; it is read-only for this request.
- **Genericity:** no NBG-specific or deck-specific hacks; calibrated constants (R7 factors, R2 face map) ship as defaults and must be overridable.
- **Configuration rule:** no fallback values for missing *configuration*. The face-map file and calibration overrides are optional overrides, not required configuration — absence means "use built-in defaults"; an explicitly provided but unreadable/invalid override file must raise an error.
- **Dependency vetting:** promoting `jszip` to a runtime dependency must follow the project's dependency-vetting procedure (advisory check, clean-version pin, post-install audit with zero HIGH+ advisories, vetting-log entry).
- **No version-control operations.**
- **Verification layer:** TranslatorHtmlPpt remains downstream; it must still be able to process the converter's output (i.e., the output stays standard, repairable PPTX).

## Acceptance Criteria
- **AC-1 (translator-rule silence):** Running TranslatorHtmlPpt's defect detection on the converter's raw output for both sample decks (`samples/generic-dom-sample.html` and `samples/nbg-bank-results-public-presentation.html`) no longer triggers the fix rules corresponding to items R1–R7 (`freeze-lines`, face-map corrections, pseudo-element insertion, cover-crop fixes, `set-fill`, rounded-mask/`custGeom` patches, shadow recalibration). This is the per-item pass/fail gate.
- **AC-2 (harness):** `npm run build && npm run harness` passes with all pre-existing checks green plus the new checks added under C3.
- **AC-3 (valid PPTX):** Output files from both sample decks open in PowerPoint without a repair prompt after the post-OOXML pass.
- **AC-4 (line freezing):** For both samples, every multi-line paragraph in the output has one forced-break run group per Chromium-rendered line and its text box carries `wrap="0"`/`wrap:false`; reflowing cannot occur when the deck is opened in PowerPoint.
- **AC-5 (face map):** Weight-600 text in the samples renders with the family's SemiBold face name in the OOXML; a user-supplied `--face-map` file demonstrably overrides a default entry; a provided-but-invalid file aborts with a clear error.
- **AC-6 (cover crops):** Each `object-fit: cover` image in the samples carries a `srcRect` whose left/right/top/bottom percentages match the CSS-computed crop within rounding tolerance (≤ 0.1%).
- **AC-7 (OOXML patches):** Rounded-clipped images carry rounded `prstGeom`/`custGeom`; the NBG `.callout` asymmetric radii render per-corner-exact; the related conversion warnings are removed.
- **AC-8 (no regression):** Decks without spread shadows, without pseudo-elements, and without alpha-fill-plus-shadow combinations produce output equivalent to today's (verified via the existing harness fixtures).
- **AC-9 (dependency hygiene):** `npm audit` reports zero HIGH-or-above advisories after the jszip promotion, and the vetting log is updated.
- **AC-10 (documentation):** The four closed pending items are moved to "Completed items" with documented solutions; `project-design.md` and `project-functions.md` reflect the new behaviors.

## Assumptions
- **A1 — Translator availability for verification:** AC-1 assumes TranslatorHtmlPpt can be run locally against the converter's output during testing; basis: it is a sibling project in the same workspace, explicitly designated as the downstream verification layer.
- **A2 — `wrap:false` scope:** `wrap: false` is applied to text boxes whose lines were successfully frozen; if line freezing fails for a block (e.g., unmeasurable rects), that block keeps the current `wrap: true` behavior with a warning. Basis: safer degradation than emitting non-wrapping boxes with unfrozen lines.
- **A3 — Override mechanism for R7 factors:** the shadow calibration factors will be exposed through a CLI/JSON override consistent with the `--face-map` pattern; the exact flag shape is an implementation-phase decision. Basis: request says "defaults but should be overridable" without prescribing the mechanism.
- **A4 — R4 implementation route:** whether cover crops go through pptxgenjs `sizing: 'crop'` or the R6 OOXML pass is left to implementation; the acceptance criterion (exact `srcRect`, AC-6) is route-agnostic. Basis: the request explicitly offers both routes.
- **A5 — Pseudo-element fidelity bound:** R3 targets pseudo-elements that paint simple backgrounds/decorations (the translator's covered cases); pseudo-elements with complex generated `content` text or images are emitted best-effort or warned about, not pixel-perfect. Basis: translator technique approximates rects from host positioning.
- **A6 — Slide background solidity (R5):** "solid slide background" means the slide-level background ShapeIR/page background already extracted by the converter; gradient or image backdrops disable pre-compositing (per R5.2). Basis: alpha compositing is only well-defined over a single known color.
- **A7 — Harness check counts:** "24 checks" may grow; the criterion is that all pre-existing checks still pass, not that the count stays 24.
- **A8 — pptxgenjs corner-radius unit issue (R6.4):** the issue is suspected, not yet confirmed; the requirement is verify-then-fix. If verification shows current scaling is correct, R6.4 reduces to documenting the verification result.

## Open Questions
- None blocking. The only deferred decisions (R4 route, R7 override mechanism shape) are explicitly delegated to the implementation phase.

## Original Request
> Upstream 7 fidelity improvements from the translator into the converter, so the converter produces correct output at generation time instead of relying on post-hoc repair. The 7 items (already analyzed and agreed with the user):
>
> 1. **Freeze browser line breaks** (translator's `freeze-lines` rule). The converter's extractor only sets `breakLine` on explicit `<br>` (src/extract.ts:126), so PowerPoint re-wraps paragraphs. Adopt the translator's technique (TranslatorHtmlPpt/src/truth.ts:175-191): walk text with Range.getClientRects(), group word rects into rendered lines by vertical position, emit one run per rendered line with forced break, and set wrap:false on the text box (converter currently hardcodes wrap:true at src/convert.ts:158). Closes the existing "per-line text splitting" pending item.
>
> 2. **Full font weight→face map.** Converter currently does naive `weightNum <= 300 → "<Family> Light"` (src/convert.ts:139), missing weight 600 (SemiBold) and family-specific face names. Port the translator's DEFAULT_FACE_MAP (TranslatorHtmlPpt/src/util.ts:34-127; covers Aptos, Segoe UI, Roboto, Montserrat, Open Sans, Lato, Poppins, Inter, Helvetica Neue) and add a `--face-map <file.json>` CLI override. Closes the "numeric font weights" pending item.
>
> 3. **Extract visible ::before/::after pseudo-elements.** Converter's DOM walk misses them entirely. Adopt translator's approach (TranslatorHtmlPpt/src/truth.ts:226-247 and 426-446): getComputedStyle(el, '::before'), detect painted background, approximate rect from host element + pseudo positioning, emit as ordinary ShapeIR.
>
> 4. **Exact object-fit:cover crops.** Converter delegates cropping to pptxgenjs sizing; instead compute the exact CSS crop (naturalWidth/Height + box rect are already extracted) and emit precise srcRect crop percentages, as translator does in apply-fixes.ts:204-215 (either via pptxgenjs sizing type 'crop' or in the post-OOXML pass of item 6).
>
> 5. **Pre-composite semi-transparent fills when a shadow is present.** PowerPoint renders shadows through alpha fills causing gray tint (translator's `set-fill` exists for this). At conversion time, detect alpha fill + box-shadow over a solid slide background and composite the fill color opaque.
>
> 6. **Post-OOXML patch pass.** Add a step after pptxgenjs writes the file: re-open the .pptx with jszip (already a devDependency for the harness; promote to runtime dep — note: dependency-vetting rules apply) and apply XML patches pptxgenjs can't express: rounded-corner image masks (prstGeom swap on p:pic — translator apply-fixes.ts:227-261), per-corner radii via custGeom (apply-fixes.ts:280+), and verification/fix of the pptxgenjs corner-radius unit issue. Closes the "rounded-rect image masks" and "per-corner border-radius" pending items.
>
> 7. **Box-shadow spread compensation.** Converter drops the spread parameter; fold spread into the blur/offset approximation using the translator's calibrated factors as defaults (blur' = 2.0·(blur+spread), dist' = 1.0·(blur+spread), alpha ×0.9 — from TranslatorHtmlPpt/profiles/nbg.json).
>
> **Constraints/acceptance context to capture:**
> - The converter must remain a generic tool (no NBG-specific hacks); calibration constants may be defaults but should be overridable.
> - Existing validation harness (`npm run harness`, test_scripts/run-harness.ts, 4 fixtures, 24 checks) must keep passing; new behaviors should gain harness coverage where feasible.
> - No fallback values for missing *configuration*; the face-map file is an optional override, not required config.
> - TranslatorHtmlPpt itself is OUT of scope — no changes there.
> - The translator remains the downstream verification layer; acceptance for each item is that the converter's raw output no longer triggers the corresponding translator fix rule on the existing sample decks (samples/generic-dom-sample.html and samples/nbg-bank-results-public-presentation.html).
> - Don't perform version-control operations.
