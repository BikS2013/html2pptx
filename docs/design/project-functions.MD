# Project Functions — html2pptx

Functional requirements and features. ✅ implemented in v0.1.0, 🔜 future (see "Issues - Pending Items.md").

| # | Function | Description | Status |
|---|---|---|---|
| F1 | Generic HTML→PPTX conversion | Any HTML deck with one fixed-pixel-geometry container per slide → native editable PPTX | ✅ |
| F2 | Native text | Visible text measured in Chromium → editable text boxes (font, size pt, bold≥600, italic, color, charSpacing incl. negative, align/valign, padding→inset, manual text-transform) | ✅ |
| F3 | Native shapes | Background/border/shadow containers → rect/roundRect (alpha fills, uniform borders, averaged radii, first outer shadow) | ✅ |
| F4 | Native images | `<img>` → positioned pictures with object-fit cover/contain crop math; local asset resolution relative to the HTML | ✅ |
| F5 | Inline runs & bullets | `<strong>/<em>/<span>` style changes → separate runs; `ul/ol li` → bulleted text with indent level | ✅ |
| F6 | Slide iteration — static | `querySelectorAll(slideSelector)` for decks with all slides in flow | ✅ |
| F7 | Slide iteration — stepped | JS slideshows materializing one slide at a time: `?slide=N` reload loop (1-indexed), slides-array length probe (incl. lexical `const slides`) | ✅ |
| F8 | Mode auto-detection | ≥2 selector matches → static; else slides array/stage → stepped; `--mode` override | ✅ |
| F9 | Transform neutralization | Ancestor scale (e.g. fitted #stage) normalized via rect/offsetWidth ratio | ✅ |
| F10 | Raster fallback (element-level only) | Gradients/unsupported visuals → element screenshot with text descendants hidden; always warned; full-slide screenshots forbidden | ✅ |
| F11 | CLI | `html2pptx <input.html> [-o out] [--mode] [--slide-selector] [--stage-selector] [--max-slides] [--json]`; documented defaults; missing input → exit 1 | ✅ |
| F12 | JSON report | slides, object counts per kind, warnings — machine-readable | ✅ |
| F13 | Validation harness | One command (`npm run harness`): 3 fixtures, OOXML assertions (counts, native text, anti-screenshot, geometry bounds) | ✅ |
| F14 | Custom page sizes | Slide size from measured container (e.g. 1280×720, 1920×1080, 1000×600) via defineLayout | ✅ |
| F15 | Per-corner radii / rounded image masks | OOXML post-processing | 🔜 |
| F16 | Numeric font weights | Requires font embedding or run-level tricks | 🔜 |
| F17 | Per-line text splitting | Range.getClientRects fidelity mode | 🔜 |
| F18 | Remote images fetch | http(s) image sources | 🔜 |
| F19 | `--step-action` custom stepping | Decks without ?slide=N support (keypress/JS call) | 🔜 |
