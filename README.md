# html2pptx

Generic CLI that converts an **HTML presentation** (one DOM container per slide, fixed pixel
geometry) into a **native, editable PowerPoint** (`.pptx`):

- visible text → editable PPTX text boxes (font, size, weight, italics, color, alignment,
  letter-spacing, line-height, bullets)
- background fills / borders / border-radius / box-shadows → native PPTX shapes
- `<img>` and `background-image: url(...)` → positioned PPTX picture objects
- **never** a full-slide screenshot — element-level rasterization is the only fallback
  (gradients), and every occurrence is reported as a warning

Conversion is **measurement-driven**: the HTML is rendered in headless Chromium (Playwright)
and every element's laid-out geometry and computed styles are measured, so external CSS,
variables, grid/flex layouts and absolute positioning are honored exactly as the browser
resolves them.

## Setup

```bash
npm install
npx playwright install chromium   # one-time browser download
npm run build
```

Requires Node.js >= 20.

## Usage

```bash
node dist/src/index.js <input.html> [options]
# or, via the bin: npx html2pptx <input.html> [options]
```

| Option | Default | Description |
|---|---|---|
| `<input.html>` | *(required)* | Input HTML presentation. Missing argument or missing file → error, exit 1. |
| `-o, --output <file>` | `<input-basename>.pptx` | Output path. |
| `--mode auto\|static\|stepped` | `auto` | Slide iteration mode (see below). |
| `--slide-selector <css>` | `.slide` | CSS selector for slide containers. |
| `--stage-selector <css>` | `#stage` | Stage container for stepped (JS-driven) decks. |
| `--max-slides <N>` | — | Limit slide count; **required** for stepped decks that expose no global `slides` array. |
| `--shadow-calibration <file.json>` | `2/1/0.9` | Override shadow spread calibration factors (`blurFactor`/`distFactor`/`alphaFactor`). |
| `--face-map <file.json>` | built-in map | Override the built-in font weight→face map (per-family JSON; each family listed replaces that family's built-in table entirely). |
| `--exclude-selector <css>` | — | Exclude every element matching the selector (whole subtree) from conversion. Repeatable; additive to the built-in navigation exclusion. Invalid selector → error. |
| `--keep-navigation` | off | Disable the built-in navigation-chrome exclusion heuristics (see below). `data-html2pptx-exclude` is still honored. |
| `--json` | off | Print a machine-readable JSON report: `{input, output, mode, slides, objects:{text,shape,image,raster}, warnings}`. |

The CLI parameter defaults above are documented interface behavior (per the project's
refined-request C-1 carve-out) — they are not configuration fallbacks. Genuinely required
inputs (the input file) raise clear errors.

### Navigation-chrome exclusion

HTML presentations carry interactive viewer chrome that exists only to move between pages —
prev/next buttons, slide counters (`3 / 12`), deck progress bars, keyboard hints, dot
navigation. These are part of the HTML viewer, not the slide content, so the converter
excludes them (and their entire subtrees) from the PPTX by default:

- `<nav>` elements and `role="navigation"` containers
- elements with navigation class names — exact class-token matches only (`nav`, `navbar`,
  `nav-controls`, `controls`, `pagination`, `prev`, `next`, `slide-number`, `slide-counter`,
  `progress`, `progress-bar`, `keyboard-hint`, …)
- buttons/links whose entire text is an arrow glyph (`‹ › ← →` …) or `prev`/`next`/`back`
- anchors that point at another slide container (`href="#…"` resolving to a `--slide-selector` match)
- `aria-label`s describing slide/page navigation
- standalone `N / M` slide-counter text elements
- anything carrying the `data-html2pptx-exclude` attribute (always excluded, even with
  `--keep-navigation`)

Every exclusion is reported in the conversion warnings (one summary line per slide), so a
false positive is always visible. Use `--keep-navigation` to convert the chrome anyway and
`--exclude-selector <css>` to drop additional elements.

### Iteration modes

- **static** — all slide containers are simultaneously present in document flow
  (e.g. three `<section class="slide">`). Each match of `--slide-selector` is measured in place.
- **stepped** — the page's JS materializes one slide at a time into a stage container.
  The converter reloads the page with `?slide=N` (1-indexed) for each index and measures the
  slide materialized inside the stage. The slide count is read from the page's global
  `slides` array (window property or top-level `let`/`const`); otherwise pass `--max-slides`.
- **auto** (default) — ≥2 selector matches → static; a single/zero match plus a global
  `slides` array → stepped; a single match without one → static.

### Examples

```bash
# Static DOM deck (3 slides, 1280x720)
node dist/src/index.js samples/generic-dom-sample.html -o out/generic.pptx

# JS-driven stepped deck (20 slides, 1920x1080) — auto-detected
node dist/src/index.js samples/nbg-bank-results-public-presentation.html -o out/nbg.pptx --json

# Custom slide selector
node dist/src/index.js deck.html --slide-selector ".page" -o deck.pptx
```

## Validation harness

```bash
npm run build && npm run harness
```

Converts the two `samples/` decks **and** the synthetic fixtures
(`test_scripts/fixtures/synthetic*.html` — genericity, hidden-stacked decks, fidelity
features, navigation-chrome exclusion) into `test_scripts/output/`, then validates each
`.pptx` at the OOXML level (jszip): slide counts (generic = 3, NBG = 20, synthetic = 2),
native text on every slide, key source strings present as text, excluded navigation strings
absent, native filled shapes and picture objects, the anti-screenshot rule
(no picture ≥ 95% of page area), and geometry sanity (all object boxes within page bounds,
2% tolerance). Exits non-zero on any failure.

## Conversion fidelity table

| CSS source | PPTX result | Formula / rule |
|---|---|---|
| px position/size | inches | `px / 96` (border-box rects, ancestor-scale normalized) |
| `font-size` px | points | `px × 0.75` |
| `font-weight` | bold flag + face name | `≥ 600 → bold`; numeric weights resolve to a vendor face (e.g. "Segoe UI Light") via the built-in per-family weight→face map (9 families; nearest grade, ties lighter); override with `--face-map` |
| `letter-spacing` px | charSpacing pt | `× 0.75`; `normal` → omitted; negative supported |
| `line-height` | lineSpacing pt | exact `px × 0.75`; `normal` → omitted (PPTX default) |
| `text-transform` | applied to text | uppercase/lowercase/capitalize applied at extraction |
| `padding` | text-box insets | `px × 0.75` pt per side; CSS `[top,right,bottom,left]` reordered to pptxgenjs's `margin` order `[left,right,bottom,top]` so asymmetric paddings land on the correct insets |
| `::before`/`::after` (absolutely positioned) | shape + text | painted background → fill shape (radius/circle honored); quoted-string `content` (e.g. `✓` checklist icons) → text box over the shape with grid/flex centering mapped to align/valign; url()/counter()/attr() content skipped; gradient-only paint warned |
| monospace stacks (`<pre>`/`<code>`) | PPTX-safe fixed-width face + exact spacing | stacks naming `monospace`/`ui-monospace` or a known mono family map to an Office-safe face (`Courier New`, `Consolas`… kept verbatim; exotic families like `Fira Code` substituted with `Courier New` + warning, unless face-mapped); indentation, multi-space alignment, and blank code lines are reconstructed from glyph-advance measurements |
| `ul`/`ol` `li` | bulleted/numbered paragraphs | one text box per `li`, indent level from nesting |
| `background-color` rgba | solid fill | hex + `transparency = (1−α)×100` |
| uniform `border` | shape outline | width `px × 0.75` pt; dashed→`lgDash`, dotted→`sysDot` |
| single-side / mixed `border` | thin accent rectangle(s) | one filled rect per bordered side + warning |
| `border-radius` | roundRect / custGeom | uniform radii → `roundRect` with the exact adjust value; asymmetric/per-corner radii → exact `custGeom` arc path written in a post-OOXML pass (all corner combinations supported) |
| `border-radius: 50%` (square) | ellipse | full circle |
| `box-shadow` | outer shadow | first non-inset layer; angle = `atan2(dy,dx)`; blur/offset `× 0.75` pt (caps 100/200); spread ≠ 0 folded in via calibration: `blur' = blurFactor×effBlur`, `dist' = distFactor×effBlur`, `alpha' = α×(effBlur/blur)×alphaFactor` (defaults 2.0/1.0/0.9, override with `--shadow-calibration`) |
| `<img>` + `object-fit` | picture | `cover` → exact centered `<a:srcRect>` crop written in a post-OOXML pass (assumes `object-position: 50% 50%`); `contain` via pptxgenjs `sizing`; others stretch |
| `background-image: url()` | picture | placed at element rect (`cover`/`contain` honored) |
| gradient backgrounds | element raster | element-level PNG (children hidden — text stays native) + warning |
| slide container bg color | slide background fill | `<p:bg>` solid |
| slide container gradient | slide background image | raster of the **empty** container (children hidden) + warning |
| z-order | insertion order | DOM document order = paint order |

## Documented limitations

- **Multiple box-shadow layers**: only the first non-inset layer converts (warned).
- **Browser-only fonts** (`Aptos`, `Inter`…): the measured family name is written as-is;
  PowerPoint resolves substitution on the viewing machine. Monospace families are the
  exception: non-Office-safe mono faces are substituted with `Courier New` at conversion
  time so code spacing survives (see the fidelity table).
- **Remote (http/https) images**: skipped with a warning — local assets only.
- **Not converted**: animations/transitions, video/audio, iframes, canvas/WebGL, SVG elements,
  CSS `filter`/`clip-path`, speaker notes.
- **Frozen line breaks**: text boxes reproduce Chromium's rendered line breaks exactly
  (`wrap` off + explicit breaks). If the viewing machine's font metrics differ, text may
  overflow the box instead of re-wrapping. RTL blocks and unmeasurable text fall back to
  normal wrapping (warned).
- **Cover crops** are exact assuming the default `object-position: 50% 50%`; other positions
  still crop centered.
- **Semi-transparent shadowed fills** are composited against the slide's solid background
  only — a translucent card sitting on another shape may render slightly off (skipped entirely
  when the slide background is non-solid).

*Resolved former limitations (2026-06-11):* per-line text splitting (frozen line breaks),
numeric font weights (weight→face map), rounded-corner image masks and per-corner
border-radius (post-OOXML patching) are now implemented natively.
