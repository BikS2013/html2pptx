# Project Design — html2pptx

**Status:** v0.1.0 implemented & harness-validated (2026-06-09); fidelity upstreaming (plan-002) implemented & harness-validated 53/53 (2026-06-11)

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

- Font weights → bold boolean (≥600); thin 200–300 render as regular. *(superseded by plan-002 R2)*
- Asymmetric border-radius → averaged uniform radius; single-side borders → separate accent rectangle. *(radii superseded by plan-002 R6.3)*
- box-shadow: first non-inset layer only. *(spread handling improved by plan-002 R7)*
- Rounded images placed rectangular (no rounded-rect mask in pptxgenjs). *(superseded by plan-002 R6.2)*
- line-height `normal` → omitted (PowerPoint default).

## Fidelity upstreaming (plan-002)

The fidelity corrections that the sibling project **TranslatorHtmlPpt** used to apply as a
post-conversion repair step were upstreamed into the converter itself (2026-06-11). Seven
behaviors, by layer:

| # | Behavior | Where it lives |
|---|---|---|
| R1 | **Frozen line breaks** — per-word rects via `Range.getClientRects` (`collectFrozenRuns`, nested in `extractSlide`) emit one run per styled segment per rendered line; the converter sets `wrap:false` and translates line ends to `softBreakBefore` → a single `<a:p>` with `<a:br/>` (run-level `breakLine` is avoided because pptxgenjs renders it as separate paragraphs, which would break bullets/paragraph props). RTL blocks and unmeasurable text fall back to the legacy wrapping path with a warning. | extractor (`src/extract.ts`) + converter (`src/convert.ts`) |
| R2 | **Weight→face map** — numeric CSS weights resolve to vendor face names (e.g. "Segoe UI Light") via `DEFAULT_FACE_MAP` (9 families), nearest grade, ties prefer lighter. | `src/face-map.ts` + converter |
| R3 | **Pseudo-elements** — painted absolutely-positioned `::before`/`::after` are emitted as `ShapeIR` (pseudoRect resolver; guards: static host, fixed position, gradient-only, non-translation transforms; translation transforms compensated). | extractor |
| R4 | **Exact cover crops** — the extractor computes centered cover-crop fractions; the post-OOXML pass writes an exact `<a:srcRect>`, replacing pptxgenjs's own. | extractor + patch pass |
| R5 | **Alpha-fill compositing** — shadowed semi-transparent fills are composited opaque over the solid slide background (`compositeOver`); skipped when the backdrop is non-solid (slide-background-only limitation tracked as pending item 6). | converter (`src/convert.ts`) |
| R6 | **Post-OOXML patch pass** — see below. | `src/patch-ooxml.ts` (new module) |
| R7 | **Shadow spread** — spread≠0 shadows use `blur' = blurFactor×effBlur`, `dist' = distFactor×effBlur`, `alpha' = α×(effBlur/blur)×alphaFactor`; spread=0 shadows are unchanged. | converter + `src/calibration.ts` |

### Post-OOXML patch pass (`src/patch-ooxml.ts`)

New module that performs jszip string surgery on the generated `.pptx` for fidelity that
pptxgenjs cannot express: **round-image masks** (`prstGeom` → `roundRect` on `p:pic`),
**per-corner radii** (custGeom arc paths — covers ALL corner combinations including vertical
pairs that preset geometries can't express), and **exact srcRect**. Targets are located by
deterministic object names assigned at conversion time (`h2p-pic-<slide>-<seq>` /
`h2p-sp-<slide>-<seq>`); any patch that cannot find its target degrades to a warning, never an
error.

### Override layers (face map & shadow calibration)

Both `--face-map <file.json>` (`loadFaceMap`, `src/face-map.ts`) and
`--shadow-calibration <file.json>` (`loadShadowCalibration`, `src/calibration.ts`,
defaults blurFactor 2.0 / distFactor 1.0 / alphaFactor 0.9) are **optional** override files:
absent → built-in defaults; **provided-but-invalid → error** (strict validation — consistent
with the project's no-fallback configuration rule). Face-map overrides are case-insensitive
and whole-family: each listed family replaces that family's built-in table entirely.

### R6.4 — pptxgenjs `rectRadius` unit bug (confirmed)

The suspected unit misinterpretation is confirmed: pptxgenjs computes
`adj = rectRadius×914400×100000/min(cx,cy)` (`dist/pptxgen.cjs.js:5467`), i.e. it interprets
`rectRadius` in **inches**, while the converter was passing a ratio. The converter now passes
`pxToIn(radius)` for an exact adjust value; the previous `RADIUS_SCALE=1.8` compensation hack
was removed.

### Verification

- **AC-1** (2026-06-11): running the TranslatorHtmlPpt corrections on the converter's raw
  output, `set-fill` dropped 24→0 and `set-corner-radius` 77→0 (silenced); `freeze-lines`
  (18/284), `set-shadow` (27), `set-srcrect` (1) and `round-image` (1) are still *planned* by
  the translator — it plans unconditionally without diffing — but were verified to be
  byte-level NO-OPS (planned values exactly match the converter's emitted XML).
- **AC-2**: harness 53/53 PASS (new `synthetic-fidelity.html` fixture, per-slide `xmlChecks`
  regex mechanism, 5th case `fidelity` with 13 feature checks).
- **AC-3**: LibreOffice PDF conversion of all three outputs PASS (PowerPoint open remains a
  manual user step).

**TranslatorHtmlPpt remains the downstream verification layer** (unchanged); the converter now
emits the corrected output directly.

**Provenance:** `docs/reference/refined-request-upstream-translator-fixes.md` →
`docs/reference/codebase-scan-upstream-translator-fixes.md` →
`docs/design/plan-002-upstream-translator-fixes.md`.

## Navigation-chrome exclusion (2026-06-11)

HTML decks ship interactive viewer chrome whose only purpose is moving between pages —
prev/next buttons, slide counters ("3 / 12"), deck progress bars, keyboard hints, dot
navigation. The NBG sample renders a `.progress` bar and a `01 / 20` footer counter INSIDE
every slide container, so they leaked into the PPTX as shapes/text. Per the user requirement
(2026-06-11), the extractor now excludes navigation chrome from every conversion artifact.

**Design** (`src/extract.ts`, `excludeReason`):

- Detection runs inside the in-page extractor, before any IR is emitted, and drops the whole
  subtree (TreeWalker `nextSibling`/`parentNode` skip). The same predicate guards the inline
  run/word collectors so inline nav anchors inside text blocks are dropped too.
- Heuristics are deliberately conservative: exact class-token matches (never substrings),
  whole-text patterns (arrow-glyph-only buttons, standalone `N / M` counters capped at 3
  digits so year pairs don't match), `<nav>`/`role="navigation"`, slide-targeting `href="#…"`
  anchors, and navigation-describing `aria-label`s.
- Every exclusion is reported as one summary warning per slide (descriptor + reason), so a
  false positive is always visible in the report.
- Escape hatches: `--keep-navigation` disables the heuristics; `--exclude-selector <css>`
  (repeatable; invalid selector → hard error, no silent fallback) adds explicit exclusions;
  the `data-html2pptx-exclude` attribute always excludes regardless of `--keep-navigation`.
- Raster paths need no extra guard: excluded elements never emit raster IR, and both raster
  capture modes already hide descendants during screenshot.

Verified by the `nav-exclusion` harness case (fixture `test_scripts/fixtures/synthetic-nav.html`,
sentinel color FF00AA asserted absent at the OOXML level via `xmlChecks.max`) and by NBG
`absentStrings` assertions (`01 / 20` counters gone, content intact: 135 filled shapes ≥ 30).

## Fixed-width code snippets (2026-06-11)

Pages containing code snippets (`<pre>`/`<code>`, syntax-highlighted spans) lost both their
font identity and their spacing: the extractor mapped the generic `monospace` keyword to
Arial, exotic mono families (`Fira Code`, `SFMono-Regular`) were written verbatim and
substituted with a proportional font on machines lacking them, and the frozen-line word
joiner collapsed every inter-word gap to a single space — destroying indentation, column
alignment, and blank lines. Per the user requirement (2026-06-11), code now converts with a
fixed-width face and exact spacing.

**Design:**

- **Detection** (`src/extract.ts`, `isMonospaceStack`): a run is monospace when its
  `font-family` stack names the generic `monospace`/`ui-monospace` keyword anywhere, or its
  first family is in a known fixed-width set (Courier, Consolas, Menlo, Fira Code, JetBrains
  Mono, …). The flag travels on `TextRunIR.monospace`; `parsePrimaryFont` maps a leading
  generic mono keyword to `Courier New` instead of Arial. `sameRunStyle` includes the flag so
  mono and proportional fragments never merge into one run.
- **Face safety** (`src/convert.ts`, `MONO_SAFE_FACES`/`MONO_FACE`): families that ship with
  Office (Courier New, Courier, Consolas, Cascadia Code/Mono, Lucida Console) are kept
  verbatim; every other mono family is substituted with `Courier New` (one warning per family
  per deck) so spacing survives on any viewing machine. Explicit `--face-map` entries always
  take precedence — the user's mapping wins over the substitution.
- **Exact spacing** (`src/extract.ts`, `collectFrozenRuns`): for monospace words the
  inter-word separator is reconstructed as `round(gapPx / glyphAdvance)` spaces (glyph
  advance measured per word: rect width / character count) instead of a single space;
  leading indentation is re-created the same way from the first word's offset to the block's
  content edge (left-aligned blocks only — centered text would shift twice); blank code
  lines, which render no word rects, are re-inserted from the vertical gap between
  consecutive measured lines (mono-only blocks, declared line-height as the step, capped at
  8). The wrapping fallback path (`collectRuns`) preserves `white-space: pre/pre-wrap/
  break-spaces` content verbatim: no whitespace collapsing, tab expansion per `tab-size`,
  newlines → hard breaks, and no block-edge trimming.

Verified by the `code` harness case (fixture `test_scripts/fixtures/synthetic-code.html`):
`typeface="Courier New"` present, `typeface="Fira Code"` asserted absent, `Consolas` kept,
4-space indentation asserted literally inside `<a:t>`, and ≥4 `<a:br/>` covering the blank
line inside the snippet.

## Checklist-pattern fidelity: pseudo content text & text-inset order (2026-06-12)

Decks using the widespread checklist idiom — a row with strongly asymmetric padding and an
absolutely-positioned `::before` icon carrying a text glyph
(`row::before { content:"✓"; left:30px; top:23px; width/height:38px; border-radius:50%;
display:grid; place-items:center }`) — converted visibly wrong: the icon circle rendered
EMPTY and the row text was pushed to the pill's bottom-left, under the icon (reported
2026-06-11 against `react-agent-tools-prompt-composition-nbg-presentation.html`, slide 30).
Reproduction against the raw OOXML isolated two independent root causes:

- **Pseudo `content` text was dropped (F20 gap).** R3 pseudo extraction emitted fill-only
  shapes; a quoted-string `content` glyph never reached the PPTX. *Fix (F27):*
  `pseudoContentText` (`src/extract.ts`) accepts plain quoted-string computed `content`
  (incl. the `"x" / "alt"` alternative-text form; url()/counter()/attr() lists,
  whitespace-only and transparent-color content are rejected) and emits a `TextIR` over the
  pseudo's rect — typography from the pseudo's computed style, grid/flex centering mapped to
  PPTX align/valign, frozen as one non-wrapping line so PowerPoint cannot re-wrap a 1-glyph
  box. Pseudos that paint text but no background now convert too (text box without a shape) —
  previously they were skipped entirely (e.g. sequence-diagram arrow labels). Pseudo
  borders/shadows and non-string content remain best-effort (pending item 6).
- **pptxgenjs `margin` order confirmed wrong way round (F28).** The converter passed text
  insets in CSS order `[top, right, bottom, left]`; pptxgenjs maps its `margin` array to
  `lIns/rIns/bIns/tIns` — i.e. `[left, right, bottom, top]`
  (`dist/pptxgen.cjs.js:5389-5392`, `genXmlBodyProperties`). Left/top swapped: a
  `padding: 28px 30px 28px 86px` row got an 86px TOP inset in a ~96px box, shoving the text
  to the bottom, and a 28px left inset, sliding it under the icon. The long-suspected
  "margin array order" pending item (formerly #3) is hereby empirically confirmed and fixed:
  `addText` (`src/convert.ts`) now reorders `paddingPx` to `[left, right, bottom, top]`.
  Near-symmetric paddings (both original samples) were visually unaffected, which is why
  this survived until a strongly asymmetric deck appeared.

Verified by three new `fidelity` harness checks (fixture gained a `.check` row replicating
the idiom): `<a:t>✓</a:t>` present, the glyph's text box `anchor="ctr"`, and the exact inset
attribute sequence `lIns="819150" tIns="266700" rIns="285750" bIns="266700"` (28/30/28/86 px
→ pt → EMU), plus a visual re-render of the reporting deck (icon inline, glyph present, text
vertically centered). Provenance: user defect report with before/after screenshots;
refinement explicitly skipped at the user's direction (direct-fix decision, 2026-06-11).

## Validation harness (acceptance evidence)

`npm run harness` converts 7 fixtures (generic 3 slides, NBG 20 slides, synthetic 2 slides with `.page` selector, synthetic-hidden 2 stacked slides, synthetic-fidelity 1 slide, synthetic-code 1 slide with a code snippet, synthetic-nav 2 slides with in-slide navigation chrome) and asserts via jszip on the OOXML: slide counts, non-empty native `<a:t>` on every slide, expected shape/picture minimums, key source strings present as text (whitespace-insensitive), **anti-screenshot rule** (no picture ≥95% of page area), geometry within page bounds (2% tolerance), plus per-feature `xmlChecks` regex assertions (16 on the fidelity fixture, 6 on the code fixture, 2 on the nav fixture). Result at v0.1.0 was 24/24 PASS; after plan-002 fidelity upstreaming: 53/53 PASS; after navigation-chrome exclusion and fixed-width code snippets (2026-06-11): 79/79 PASS; after checklist-pattern fidelity (2026-06-12): **82/82 PASS**; NBG = 284 text / 156 shapes / 21 images / 0 rasters.

## Module map

See `docs/design/plan-001-html2pptx-converter.md` §Module map — implemented 1:1 (src/index.ts, types.ts, browser.ts, iterate.ts, extract.ts, convert.ts, raster.ts, warn.ts; test_scripts/validate-pptx.ts, run-harness.ts, fixtures/synthetic.html).
