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
| `--json` | off | Print a machine-readable JSON report: `{input, output, mode, slides, objects:{text,shape,image,raster}, warnings}`. |

The CLI parameter defaults above are documented interface behavior (per the project's
refined-request C-1 carve-out) — they are not configuration fallbacks. Genuinely required
inputs (the input file) raise clear errors.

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

Converts the two `samples/` decks **and** a synthetic fixture
(`test_scripts/fixtures/synthetic.html`, selector `.page` — proves genericity) into
`test_scripts/output/`, then validates each `.pptx` at the OOXML level (jszip):
slide counts (generic = 3, NBG = 20, synthetic = 2), native text on every slide, key source
strings present as text, native filled shapes and picture objects, the anti-screenshot rule
(no picture ≥ 95% of page area), and geometry sanity (all object boxes within page bounds,
2% tolerance). Exits non-zero on any failure.

## Conversion fidelity table

| CSS source | PPTX result | Formula / rule |
|---|---|---|
| px position/size | inches | `px / 96` (border-box rects, ancestor-scale normalized) |
| `font-size` px | points | `px × 0.75` |
| `font-weight` | bold flag | `≥ 600 → bold` *(thin weights 200–300 render regular — documented approximation)* |
| `letter-spacing` px | charSpacing pt | `× 0.75`; `normal` → omitted; negative supported |
| `line-height` | lineSpacing pt | exact `px × 0.75`; `normal` → omitted (PPTX default) |
| `text-transform` | applied to text | uppercase/lowercase/capitalize applied at extraction |
| `ul`/`ol` `li` | bulleted/numbered paragraphs | one text box per `li`, indent level from nesting |
| `background-color` rgba | solid fill | hex + `transparency = (1−α)×100` |
| uniform `border` | shape outline | width `px × 0.75` pt; dashed→`lgDash`, dotted→`sysDot` |
| single-side / mixed `border` | thin accent rectangle(s) | one filled rect per bordered side + warning |
| `border-radius` | roundRect | `rectRadius = avg(r) / min(w,h)`, cap 0.5; asymmetric corners averaged + warning |
| `border-radius: 50%` (square) | ellipse | full circle |
| `box-shadow` | outer shadow | first non-inset layer; angle = `atan2(dy,dx)`; blur/offset `× 0.75` pt (caps 100/200); spread ignored |
| `<img>` + `object-fit` | picture | `cover`/`contain` via pptxgenjs `sizing`; others stretch |
| `background-image: url()` | picture | placed at element rect (`cover`/`contain` honored) |
| gradient backgrounds | element raster | element-level PNG (children hidden — text stays native) + warning |
| slide container bg color | slide background fill | `<p:bg>` solid |
| slide container gradient | slide background image | raster of the **empty** container (children hidden) + warning |
| z-order | insertion order | DOM document order = paint order |

## Documented v1 limitations

- **Rounded-corner images**: PPTX has no rounded-rect image mask — images under a rounded
  `overflow:hidden` parent are placed rectangular (warned). Full circles use the ellipse mask.
- **Asymmetric border-radius**: averaged to a uniform radius (warned).
- **Font weights 100–500/600–900**: collapse to regular/bold (no numeric weights in OOXML runs).
- **Multiple box-shadow layers**: only the first non-inset layer converts (warned).
- **Browser-only fonts** (`Aptos`, `Inter`…): the measured family name is written as-is;
  PowerPoint resolves substitution on the viewing machine.
- **Remote (http/https) images**: skipped with a warning — local assets only.
- **Not converted**: animations/transitions, video/audio, iframes, canvas/WebGL, SVG elements,
  CSS `filter`/`clip-path`, speaker notes.
- Per-line text splitting is not performed: one text box per block element, PPTX re-wraps in a
  box of identical width.
