# Issues - Pending Items

## Pending items

1. **[v2] Remote image download** — http/https image sources are skipped with a warning;
   an opt-in `--fetch-remote` flag could download them.
2. **[v2] Multi-layer box-shadows** — only the first non-inset layer is converted.
3. **[low] Stepped decks without `?slide=N` support** — the stepped iterator drives decks via
   the URL parameter only. Decks navigable solely by keyboard/JS API would need a
   `--step-action` mechanism (deferred; flagged in the design research).
4. **[low] Line freezing (R1) edge cases** deferred from code review 2026-06-11: (a) a leading superscript word can seed a short line band and split one visual line in two; (b) the inter-word separator space inherits the following run's style (sub-pixel width drift at style boundaries); (c) words the browser breaks mid-word (hyphenation) collapse to their first rect and render on the earlier line. All low-likelihood; RTL blocks and band growth are already guarded.
5. **[low] Alpha-fill compositing (R5) composites against the slide background only** — a
   semi-transparent shadowed shape sitting on ANOTHER shape (card over photo/card) is
   composited against the slide's solid color, not its real backdrop. Per R5.2 the converter
   deliberately skips compositing when the slide background is non-solid, but it cannot detect
   intermediate backdrops; such shapes may render slightly off. Noted in `src/convert.ts`
   (addShape fill block) — deferred from code review 2026-06-11.
6. **[low] Pseudo-element shapes carry fill and content text only (R3.2 partial)** — a
   `::before`/`::after` with its own `box-shadow` or border is emitted without the
   shadow/border (dropped silently), and non-string `content` (url() images, counter(),
   attr()) is not rendered. A pseudo whose host (or the pseudo itself) carries a
   non-translation transform (e.g. the mirrored `scaleX(-1)` label idiom) is emitted
   untransformed with a warning — text appears but may sit slightly off horizontally.
   Best-effort per assumption A5 of the refined request; extend the pseudo block in
   `src/extract.ts` if a real deck needs it — flagged 2026-06-11, narrowed 2026-06-12
   (quoted-string `content` text is now extracted, see completed item -2).

## Dependency vetting log

| Date | Package | Version pinned | Vetting result |
|---|---|---|---|
| 2026-06-09 | playwright | ^1.60.0 | Latest stable (fast-CVE list package — pulled newest major/minor); `npm audit` after install: **0 vulnerabilities** |
| 2026-06-09 | pptxgenjs | ^4.0.1 | Latest stable on registry; no known advisories; audit clean |
| 2026-06-09 | jszip (dev) | ^3.10.1 | Latest stable; ≥3.8 fixes prior prototype-pollution/path advisories; audit clean |
| 2026-06-11 | jszip (runtime) | ^3.10.1 | Promoted from devDependencies for post-OOXML patch pass (R6.6); re-vetted: latest stable on registry, `npm audit` clean (26 packages, 0 vulnerabilities) |
| 2026-06-09 | typescript (dev) | ^6.0.3 | Latest stable; build-time only |
| 2026-06-09 | @types/node (dev) | ^25.9.2 | Types only |

`npm audit` at delivery: **found 0 vulnerabilities** (zero HIGH-or-above — AC-9 satisfied).

## Completed items

-2. **Checklist rows: missing ✓ glyph and bottom-shifted text (fixed 2026-06-12)** — decks
   using the common checklist idiom (`row::before { content:"✓"; position:absolute; …;
   border-radius:50% }` icon plus strongly asymmetric row padding, e.g. `28px 30px 28px 86px`)
   converted with an EMPTY circle and the row text pushed to the pill's bottom-left, under the
   icon (reported against `react-agent-tools-prompt-composition-nbg-presentation.html`,
   slide 30). Two independent root causes: (a) pseudo-element extraction emitted fill-only
   shapes — the quoted-string `content` glyph was dropped (the former "pseudo shapes carry
   fill only" pending item, now narrowed); (b) the converter passed text insets to pptxgenjs
   in CSS order `[top, right, bottom, left]`, but pptxgenjs maps its `margin` array as
   `[left, right, bottom, top]` (`genXmlBodyProperties`, dist/pptxgen.cjs.js:5389-5392), so
   the left and top insets were swapped — the 86px left padding became an 86px TOP inset in a
   ~96px-tall box (the former "pptxgenjs `margin` array order" pending item 3, suspicion now
   empirically CONFIRMED and fixed). **Solution:** the extractor (`src/extract.ts`,
   `pseudoContentText`) parses quoted-string pseudo `content` (incl. the `"x" / "alt"`
   alternative-text form; url()/counter()/attr() lists excluded) and emits it as a text box
   over the pseudo's shape — font/size/weight/color/letter-spacing from the pseudo's computed
   style, grid/flex centering honored (`place-items`/`align-items`/`justify-*` → align/valign),
   frozen as a single non-wrapping line; the converter (`src/convert.ts`, addText) now
   reorders `paddingPx` into pptxgenjs's `[left, right, bottom, top]` margin order. Side
   benefit: text-only pseudos with no background (e.g. sequence-diagram labels) are now
   emitted too. Verified by three new `fidelity` harness checks (glyph `<a:t>✓</a:t>`,
   `anchor="ctr"`, exact `lIns/tIns/rIns/bIns` values for 28/30/28/86 padding) and a visual
   re-render of the reporting deck.

-1. **Code snippets lost fixed-width fonts and spacing (fixed 2026-06-11)** — pages with code
   snippets converted badly in three ways: (a) the generic `monospace` font keyword was mapped
   to Arial by `parsePrimaryFont`; (b) exotic mono families (`Fira Code`, `SFMono-Regular`)
   were written verbatim, so machines without them got a proportional substitute; (c) the
   frozen-line word joiner collapsed every inter-word gap to one space, destroying
   indentation, column alignment, and blank lines. **Solution:** monospace stacks are detected
   in the extractor (`isMonospaceStack`: generic keyword anywhere in the stack, or a known
   fixed-width family first) and flagged on `TextRunIR.monospace`; the converter keeps
   Office-safe mono faces verbatim (`MONO_SAFE_FACES`) and substitutes everything else with
   `Courier New` (`MONO_FACE`, one warning per family per deck, `--face-map` entries win);
   spacing is reconstructed exactly — inter-word space counts from glyph-advance gap division,
   leading indentation re-created for left-aligned mono lines, blank code lines re-inserted
   from vertical line gaps, and `white-space: pre*` content preserved verbatim (tabs expanded
   per `tab-size`) in the wrapping fallback path. Verified by the new `code` harness case
   (fixture `synthetic-code.html`: Courier New present, Fira Code absent, Consolas kept,
   literal 4-space indentation and blank-line `<a:br/>` asserted in the OOXML). Documented in
   README (fidelity table row), `docs/design/project-design.md` (dated section), and
   `docs/design/project-functions.MD` (F26).

0. **Navigation chrome leaked into the PPTX (fixed 2026-06-11)** — HTML viewer elements that
   only exist to move between pages (prev/next buttons, slide counters, deck progress bars,
   keyboard hints, dot navigation) were converted as real PPTX shapes/text whenever a deck
   placed them inside the slide containers — the NBG sample rendered a `.progress` bar and a
   `01 / 20` footer counter on every slide. **Solution:** the in-page extractor
   (`src/extract.ts`, `excludeReason`) now excludes navigation chrome — whole subtree — from
   every conversion artifact, using conservative heuristics (`<nav>`/`role="navigation"`,
   exact navigation class tokens, arrow-glyph/prev-next control text, standalone `N / M`
   counters, slide-targeting `href="#…"` anchors, navigation `aria-label`s). Every exclusion
   is warned per slide. Escape hatches: `--keep-navigation` (disable heuristics),
   `--exclude-selector <css>` (repeatable explicit exclusions, invalid selector → error), and
   the always-honored `data-html2pptx-exclude` attribute. Verified by the `nav-exclusion`
   harness case (fixture `synthetic-nav.html`, FF00AA sentinel asserted absent in the OOXML)
   and NBG `absentStrings` assertions. Documented in README ("Navigation-chrome exclusion"),
   `docs/design/project-design.md` (dated section), and `docs/design/project-functions.MD`
   (F25).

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
3. **Rounded-rect image masks (resolved 2026-06-11, plan-002 R6.2)** — images clipped by a
   rounded `overflow:hidden` parent (NBG `.cover-photo`, 26px radius) were placed with square
   corners and a warning. **Solution:** the post-OOXML `round-image` patch
   (`src/patch-ooxml.ts`) swaps the `p:pic` `prstGeom` to `roundRect` with the exact adjust
   value, targeted deterministically via the `h2p-pic-<slide>-<seq>` object name.
4. **Per-corner border-radius (resolved 2026-06-11, plan-002 R6.3)** — asymmetric radii (NBG
   `.callout`: `0 18px 18px 0`) were averaged to a uniform `rectRadius`. **Solution:**
   `ShapeIR.radiiPx` carries all four radii and the post-OOXML pass writes a `custGeom` arc
   path, covering all corner combinations including vertical pairs that preset geometries
   can't express.
5. **Per-line text splitting (resolved 2026-06-11, plan-002 R1)** — one text box per block
   element let PowerPoint re-wrap lines differently than Chromium. **Solution:**
   `collectFrozenRuns` (Range.getClientRects word grouping in the extractor) + `wrap="none"`
   on the text body + `softBreakBefore` `<a:br/>` between rendered lines. Deferred edge cases
   are tracked in pending item 4.
6. **Numeric font weights (resolved 2026-06-11, plan-002 R2)** — CSS weights 200–300 (NBG thin
   headings) rendered as regular weight. **Solution:** `src/face-map.ts` per-family
   weight→face map (9 built-in families, nearest-grade resolution, ties prefer lighter) with a
   `--face-map <file.json>` override.
7. **pptxgenjs `rectRadius` unit bug (confirmed & fixed 2026-06-11, plan-002 R6.4)** — the
   suspected misinterpretation is CONFIRMED: pptxgenjs interprets `rectRadius` in **inches**
   (`adj = rectRadius×914400×100000/min(cx,cy)`, `dist/pptxgen.cjs.js:5467`), while the
   converter was passing a ratio. **Solution:** the converter now passes `pxToIn(radius)`,
   producing the exact adjust value; the `RADIUS_SCALE=1.8` compensation hack was removed.
