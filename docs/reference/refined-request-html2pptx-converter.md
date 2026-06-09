# Refined Request — Generic HTML-Presentation → PPTX Converter

- **Date:** 2026-06-09
- **Project root:** `/Users/giorgosmarinos/office-and-personal/html2pptx`
- **Status:** Authoritative specification — do not edit during execution. If scope changes, re-run the request-refiner and produce a new version.

---

## Category

Tool development (TypeScript CLI) — greenfield project with design, implementation, and an automated quality-validation harness.

## Objective

Design and implement **html2pptx**, a generic command-line tool that converts an HTML presentation (one DOM container per slide, fixed pixel geometry) into a native, editable PowerPoint (`.pptx`) file — text as editable text boxes, styled boxes as native shapes, images as positioned picture objects — and validate conversion quality and accuracy automatically against the two sample presentations shipped in `samples/`.

## Scope

### In scope

1. **Conversion engine** (the tool itself):
   - Load an HTML presentation file in headless Chromium, render it, and **measure** the laid-out DOM (positions, sizes, computed styles) — conversion is measurement-driven, not HTML-parse-driven, so CSS (external `<style>`, inline, variables, grids, flex, absolute positioning) is honored exactly as the browser resolves it.
   - **Slide detection & iteration:** identify slide containers via a CSS selector (default documented as `.slide` / `section.slide`; overridable with `--slide-selector`). The converter must support **two slide-iteration modes**, selectable via a generic detection/configuration mechanism (CLI flag, e.g. `--mode static|stepped`, with documented auto-detection heuristics) — no sample-specific hacks:
     - **(a) Multi-container static DOM mode:** all slides simultaneously present in document flow (generic sample: three `<section class="slide">`, 1280×720) — measure each matched container in place.
     - **(b) Stepped / single-stage slideshow mode:** slides materialized **one at a time** by page JavaScript into a single stage container (NBG sample: a JS `slides` array of **20 slides** rendered into `#stage` via `stage.innerHTML`, 1920×1080, navigated by `show(i)` / keyboard / a `?slide=N` URL parameter). The converter must step through the deck (e.g., by driving the page's navigation generically — URL parameter, keyboard events, or a configurable step action) and measure the materialized slide at full geometry on each step, ignoring viewport-scaling transforms on ancestor containers.
   - **Page geometry:** derive the PPTX slide size from the measured slide-container pixel dimensions (px → EMU at a documented fixed ratio); allow explicit override via `--width` / `--height`.
   - **Element mapping (native objects, no full-slide screenshots):**
     - Visible text nodes → editable PPTX text boxes preserving position, size, font family/size/weight/style, color, alignment, line height (closest PPTX equivalent), and list structure (`ul`/`ol` → bulleted/numbered paragraphs).
     - Elements with background fill, border, border-radius, and/or box-shadow → native PPTX shapes (rounded/regular rectangles) with fill, outline, and a simple shadow approximation; correct z-order (shape behind its text).
     - `<img>` elements and local image assets → positioned PPTX picture objects, resolving relative paths against the HTML file location; honor `object-fit: contain/cover` by adjusting placement/crop to the closest PPTX equivalent.
     - Simple decorative divs (rules, accent bars) → filled shapes.
     - Gradients/backgrounds that have no reasonable native PPTX equivalent: rasterize **only that element** (element-level snapshot), never the whole slide.
   - **CLI interface:** `html2pptx <input.html> -o <output.pptx>` plus at minimum `--slide-selector`, `--width`, `--height`, `--scale`/unit options as designed, and `--json` diagnostics output of what was converted (slide count, object counts per type, warnings).
2. **Validation harness** (repeatable, not a one-off manual look):
   - Automated test scripts under `test_scripts/` that run the converter over **both** samples (`samples/generic-dom-sample.html`, `samples/nbg-bank-results-public-presentation.html`) and assert, by inspecting the produced `.pptx` (unzipping/reading the OOXML or via library introspection):
     - Expected slide count present (generic: 3; NBG: 20).
     - Native text bodies present on every slide (and key strings from the source HTML appear in the PPTX XML).
     - Native shapes and/or image objects present where the source has cards/rules/images.
     - Geometric sanity: slide size matches source container dimensions (within rounding tolerance); element positions/sizes within a documented tolerance of the Chromium-measured values.
     - No full-slide screenshot fallback (no single slide-sized picture covering an entire slide).
   - A summary pass/fail report per sample.
3. **Project scaffolding & documentation:**
   - TypeScript project under the project root (`src/`, `package.json`, `tsconfig.json`).
   - `docs/design/project-design.md`, plan file(s) `docs/design/plan-NNN-*.md`, `docs/design/project-functions.MD`, `Issues - Pending Items.md` (with dependency-vetting log entries).
   - Tool registration via `/tool-conventions scaffold html2pptx` at the end (produces `docs/tools/html2pptx.md` and the `~/.tool-agents/html2pptx/` config folder) and a "Tools" section entry in the project CLAUDE.md.

### Out of scope

- Converting animations, transitions, embedded video/audio, iframes, canvas/WebGL content, or speaker notes.
- Fetching remote (http/https) assets — local file assets only in v1 (remote images may be logged as warnings and skipped or element-snapshotted).
- Reverse conversion (PPTX → HTML), Google Slides output, or PDF output.
- Pixel-perfect typography replication (font substitution differences between browser and PowerPoint are accepted within documented tolerances).
- A GUI; the deliverable is a CLI tool.

## Requirements

### Functional

- **FR-1:** Convert an input HTML presentation file to a `.pptx` file at the path given by `-o/--output`.
- **FR-2:** Detect slides via a configurable CSS selector; error clearly if zero slides match.
- **FR-2b:** Support two slide-iteration modes via a generic CLI mechanism (e.g., `--mode static|stepped`): (a) **static** — all slide containers present in the DOM flow are enumerated and measured in place; (b) **stepped** — slides are materialized one at a time into a single stage container by page JS, and the converter drives the deck forward generically (URL parameter, keyboard/navigation events, or a configurable step action) until all slides are captured. Mode selection must be generic (flag and/or documented auto-detection), never sample-specific.
- **FR-3:** Measure all visible elements per slide in headless Chromium (bounding boxes + computed styles) at the slide's intrinsic pixel size, neutralizing ancestor scaling transforms; in stepped mode, measure each slide after it is materialized into the stage.
- **FR-4:** Emit editable native PPTX text for every visible text node, preserving measured typography and color as closely as PPTX allows.
- **FR-5:** Emit native PPTX shapes for fills/borders/radius/simple shadows; emit positioned picture objects for `<img>`/local images.
- **FR-6:** Never emit a full-slide screenshot; element-level rasterization is the only permitted raster fallback, and each occurrence must be reported as a warning.
- **FR-7:** Provide a machine-readable conversion report (`--json`): slides converted, objects per type, fallbacks/warnings.
- **FR-8:** The validation harness runs with a single command (e.g., `npm test` or a script in `test_scripts/`) and checks all acceptance criteria below against both samples.

### Non-functional

- **NFR-1:** Everything in TypeScript (user convention).
- **NFR-2:** GENERIC: no sample-specific selectors, colors, class names, or hard-coded geometry in the engine; both samples must pass through the same code path, differing only in CLI inputs.
- **NFR-3:** Dependency vetting per the global convention before pinning anything — **puppeteer/playwright are explicitly on the fast-CVE list**: pick the latest clean stable major, run `npm audit`, record the vetted-on date in `Issues - Pending Items.md`. Candidate libraries (subject to vetting/investigation): Playwright or Puppeteer for measurement; a PPTX writer (e.g., pptxgenjs) or direct OOXML generation.
- **NFR-4:** Conversion of the NBG sample (20 slides, ~6 image assets) should complete in well under a minute on the local machine.
- **NFR-5:** Clear, actionable error messages for: input file not found, unreadable HTML, zero slides matched, missing local image asset, output path not writable.

## Constraints

- **C-1 (no-fallback rule, applied):** Missing *required* runtime inputs must raise an error — never a silent substitute. Specifically: the input HTML path and output path are required. **Documented CLI parameter defaults are part of the tool's interface and are acceptable** (e.g., `--slide-selector` defaulting to `.slide`, slide size defaulting to the measured container size); these are interface behavior, not forbidden config fallbacks. The distinction must be stated in the tool docs.
- **C-2:** Test scripts live in `test_scripts/`; plans in `docs/design/`; reference material in `docs/reference/`; research in `docs/research/`.
- **C-3:** Tool documentation/config scaffolding only via `/tool-conventions scaffold html2pptx` — never hand-written.
- **C-4:** No version-control operations unless explicitly requested by the user.
- **C-5:** The user is reachable only via Telegram — downstream agents must not block on questions; record assumptions and proceed (see Open Questions handling below).
- **C-6:** Samples in `samples/` are read-only fixtures — never modify them; the asset folder `samples/nbg-bank-results-public-assets/` must keep its relative position to the NBG HTML file.

## Acceptance Criteria

- **AC-1:** Running the converter on `samples/generic-dom-sample.html` produces a valid `.pptx` (opens without repair in PowerPoint/Keynote-compatible validators) with **exactly 3 slides** sized 1280×720 px equivalent.
- **AC-2:** Running the converter on `samples/nbg-bank-results-public-presentation.html` produces a valid `.pptx` with **exactly 20 slides** sized 1920×1080 px equivalent, including slides that are **not present in the DOM at load time** (the page's JS materializes one slide at a time into `#stage`; the converter's stepped mode must capture all 20).
- **AC-3:** In both outputs, every slide contains at least one **native, editable text body**, and representative source strings (e.g., the generic sample's `"Measured DOM content becomes editable PowerPoint objects"`; the NBG hero title) are present as text, not pixels.
- **AC-4:** Cards/rules/accent bars appear as **native shapes** (fill/border/radius) and source images (`logo-small.png`, the NBG logos and cover photos) appear as **picture objects** at positions within a documented tolerance (target: ≤ 2% of slide dimension) of the Chromium-measured boxes.
- **AC-5:** **No slide is a full-slide screenshot**: no picture object whose bounds cover ≥ ~95% of the slide area exists in either output, and the harness asserts this.
- **AC-6:** The validation harness (`test_scripts/`) runs both samples end-to-end with one command and reports pass/fail per criterion; all checks pass.
- **AC-7:** `--json` diagnostics output is produced and includes slide count, per-type object counts, and any element-rasterization warnings.
- **AC-8:** A third, unseen HTML file following the same pattern (slide containers + fixed geometry) converts without code changes — demonstrated by the harness including at least one synthetic mini-fixture generated for the tests (kept in `test_scripts/fixtures/`), proving genericity beyond the two samples.
- **AC-9:** Project artefacts exist: `docs/design/project-design.md`, plan file, `docs/design/project-functions.MD`, `Issues - Pending Items.md` with the dependency-vetting log, and the tool is registered via `/tool-conventions scaffold html2pptx` with a "Tools" entry in CLAUDE.md.
- **AC-10:** `npm audit` (or `pnpm audit`) reports zero HIGH-or-above advisories at delivery.

## Assumptions

- **A-1:** The zip has already been extracted; its contents are the existing `samples/` folder (verified present: `generic-dom-sample.html`, `nbg-bank-results-public-presentation.html`, `nbg-bank-results-public-assets/` with 3 PNG logos + 3 JPEG photos). No further unzipping is needed.
- **A-2:** "Generic" means: works on any HTML presentation following the pattern *one DOM container per slide with fixed pixel geometry*, configurable via CLI flags — not a universal converter for arbitrary web pages.
- **A-3:** The conversion philosophy stated inside `generic-dom-sample.html` (measured text → editable PPTX text; fills/borders/radius/shadows → native shapes; local images → picture objects; no full-slide screenshots; the three listed acceptance checks) is intended by the user as requirements, and is adopted as such (FR-4..FR-6, AC-3..AC-5).
- **A-4:** Headless Chromium (via Playwright or Puppeteer, chosen after investigation + dependency vetting) is acceptable as a runtime dependency; the tool runs locally on macOS with Node.js.
- **A-5:** Quality validation is structural/geometric (XML-level assertions + measured-geometry tolerances), optionally supplemented by render-comparison screenshots for human review; pixel-diff scoring is not a hard acceptance gate.
- **A-6:** Fonts available in the browser may not exist in PowerPoint (e.g., Aptos fallback chains); writing the measured font-family name into the PPTX and letting PowerPoint resolve fallback is acceptable.
- **A-7:** CLI defaults documented in the tool's interface (slide selector, derived page size) do not violate the no-fallback configuration rule (per C-1).
- **A-8:** The npm package name/binary is `html2pptx` (matching the project folder); no registry publication is required — local tool usage only.

## Open Questions

*(Per C-5, none of these block execution; the listed assumption applies until the user overrides via Telegram.)*

1. Should JS-materialized slides (stepped slideshows) always be fully exported, or should there be a flag to export only the initially displayed one? → **Assumed:** always export the full deck — every slide in stepped mode and every matched container in static mode (AC-2); a `--only-visible` flag may be added later if asked.
2. Is pixel-diff visual scoring (e.g., rendered-slide vs. PPTX-render comparison) wanted as a hard gate? → **Assumed no** (A-5); structural + geometric assertions suffice for v1.
3. Should remote (http/https) images be downloaded? → **Assumed no** for v1 (out of scope); warn and skip/element-snapshot.
4. Preferred PPTX library vs. raw OOXML generation? → **Deferred to the investigation phase** (investigator + dependency vetting decide).

## Original Request

> (User, translated from Greek) "Take this zip file, unzip it and place it in a folder. That folder will be the project for a GENERIC converter from HTML presentation to PPTX presentation. I want you to design and implement a tool that performs this kind of conversion, using the sample HTML presentations inside the zip to test and validate the quality and accuracy of the conversion."

**Verified context at refinement time (corrected rev 2):** samples already unzipped at `samples/`; generic sample = 3 slides @1280×720 in document flow; NBG sample = a JS-driven slideshow with a 20-entry `slides` array @1920×1080, rendering **one slide at a time** into a scaled `#stage` via `stage.innerHTML` (navigated by `show(i)`, keyboard, and a `?slide=N` URL parameter); asset folder contains 3 logos (PNG) and 3 photos (JPEG).

---

## Revision history

- **rev 2 — 2026-06-09:** Corrected the NBG sample's slide count (11 → **20**) and slide-iteration model (statically stacked `.slide` divs → JS slideshow materializing one slide at a time into `#stage`) after the investigation phase's sample verification (`docs/reference/investigation-html2pptx-converter.md`, "Critical finding"). Updated Scope (slide detection & iteration, two-mode requirement), FR-2b (new), FR-3, NFR-4, AC-2, harness slide-count expectation, Open Question 1, and the verified-context note. Refined by re-running the request-refiner per the no-silent-mutation rule.
- **rev 1 — 2026-06-09:** Initial refined request.
