# Upstream Translator Fidelity Fixes Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Upstream seven fidelity improvements (R1–R7) from the TranslatorHtmlPpt corrector into the html2pptx converter so its raw output no longer triggers the corresponding translator fix rules.

**Architecture:** The converter keeps its pipeline (Playwright in-page extraction → IR → pptxgenjs writer) and gains: richer extraction (frozen rendered lines, pseudo-elements, per-corner radii, exact cover crops, shadow spread), a face-map/calibration override layer on the writer, and a new post-OOXML patch pass (`src/patch-ooxml.ts`, jszip string surgery on shapes/pictures located by deterministic `objectName`). A new fidelity fixture plus a generic `xmlChecks` harness mechanism provides the failing-test → implement → pass loop for every requirement.

**Tech Stack:** TypeScript (Node ≥ 20), Playwright 1.60, pptxgenjs 4.0.1, jszip 3.10.1 (promoted to runtime), custom harness (`npm run harness`).

**Pipeline provenance (read these first):**
- `REFINED_REQUEST_FILE`: `docs/reference/refined-request-upstream-translator-fixes.md` (requirements R1–R7, C1–C4, AC-1..AC-10, assumptions A1–A8)
- `CODEBASE_SCAN_FILE`: `docs/reference/codebase-scan-upstream-translator-fixes.md` (integration points, conventions; scanned at commit `254c701`)
- Reference implementation (READ-ONLY): `/Users/giorgosmarinos/contentwork/TranslatorHtmlPpt` — `src/truth.ts` (lines/pseudo), `src/util.ts` (face map), `src/apply-fixes.ts` (OOXML surgery), `src/diff.ts` (crop & shadow math), `profiles/nbg.json` (calibration constants)
- Investigation/research phases skipped: techniques are already proven in the translator; implementation-level research exists in `docs/research/pptxgenjs-shapes-text-images.md` and `docs/research/dom-measurement-extraction.md`.

**Hard rules for the executor:**
- NO version-control operations (no commit/branch/tag) — explicitly out of scope per the refined request. Each task ends with a build + harness verification instead of a commit.
- NO changes inside `/Users/giorgosmarinos/contentwork/TranslatorHtmlPpt`.
- `src/extract.ts` is serialized into Chromium via `page.evaluate` — every new helper MUST be a nested function inside `extractSlide`. Module-scope helpers will be `undefined` at runtime in the browser. This is the #1 pitfall.
- All commands run from the project root `/Users/giorgosmarinos/contentwork/html2pptx-converter-fable-5`.
- Build before every harness run: `npm run build && npm run harness` (the harness executes compiled `dist/` code).

**Verified facts the plan relies on (confirmed against `node_modules/pptxgenjs@4.0.1` source):**
- `rectRadius` is interpreted in **inches**: `adj = round(rectRadius × 914400 × 100000 / min(cx,cy))` (`dist/pptxgen.cjs.js:5467`). The current code passes a *ratio* (`r/min(w,h)`), producing wildly oversized `adj` values — this CONFIRMS the suspected R6.4 unit bug (assumption A8 resolves to "fix"). Passing `pxToIn(radiusPx)` makes `adj = (radiusPx/minDimPx) × 100000`, dimensionally exact.
- Shadow XML: `blurRad = blur(pt)×12700`, `dist = offset(pt)×12700`, `dir = angle×60000`, `<a:alpha val="${round(opacity×100000)}"/>` (`createShadowElement`, `dist/pptxgen.cjs.js:4770-4793`).
- `wrap: false` emits `wrap="none"` in `<a:bodyPr>` (`dist/pptxgen.cjs.js:6038`).
- `objectName` is supported on shapes and images (`types/index.d.ts:1288`) and lands as `<p:cNvPr name="...">`.

---

## File Structure

| File | Action | Responsibility |
|---|---|---|
| `package.json` | Modify | jszip moves devDependencies → dependencies |
| `test_scripts/fixtures/synthetic-fidelity.html` | Create | One-slide fixture exercising all 7 behaviors with hand-computable expected OOXML values |
| `test_scripts/validate-pptx.ts` | Modify | Generic `xmlChecks` (per-slide regex/min-count) + whitespace-insensitive key-string matching |
| `test_scripts/run-harness.ts` | Modify | New `fidelity` case; `xmlChecks` entries added task by task |
| `src/types.ts` | Modify | `ShadowIR.spreadPx`, `TextIR.frozenLines?`, `ImageIR.srcRect?`, `ShapeIR.radiiPx?`, `ConvertOptions.faceMapPath?/shadowCalibrationPath?` |
| `src/extract.ts` | Modify | Spread capture, frozen-line run collection, pseudo-element extraction, per-corner radii, cover-crop fractions (all nested in `extractSlide`) |
| `src/face-map.ts` | Create | `DEFAULT_FACE_MAP` (9 families), `loadFaceMap`, `resolveFace` |
| `src/calibration.ts` | Create | `ShadowCalibration` type, `DEFAULT_SHADOW_CALIBRATION`, `loadShadowCalibration` |
| `src/convert.ts` | Modify | Face-map lookup, spread-aware shadow tuning, `wrap:false`, alpha-fill compositing, exact `rectRadius`, `objectName` assignment + `PatchTarget` collection, patcher invocation |
| `src/patch-ooxml.ts` | Create | jszip post-pass: `round-image`, `per-corner` (custGeom), `src-rect` patches by objectName |
| `src/index.ts` | Modify | `--face-map`, `--shadow-calibration` CLI flags + usage + loader wiring |
| `Issues - Pending Items.md` | Modify | Vetting-log entry; move 4 closed items to Completed |
| `docs/design/project-design.md`, `docs/design/project-functions.md` | Modify | Document the new behaviors (C4) |

Fixture's hand-computed expected OOXML values (used as harness regexes):

| Fixture element | CSS | Expected OOXML |
|---|---|---|
| `.card` shadow | `0 6px 18px -6px rgba(2,6,23,0.35)` | `blurRad="228600" ... dist="114300" dir="5400000"`, `<a:alpha val="21000"/>` (effBlur=12px; blur'=24px=18pt; dist'=12px=9pt; α'=0.35×(12/18)×0.9=0.21) |
| `.card` fill | `rgba(255,255,255,0.86)` over `#f1f5f9` slide bg + shadow | `<a:srgbClr val="FDFEFE"/>` (255×.86+241×.14=253→FD; 255×.86+245×.14≈254→FE; 255×.86+249×.14≈254→FE) |
| `.timeline::before` | `left:24px;top:0;bottom:0;width:4px;background:#0a4595` | filled shape with `val="0A4595"` |
| `.headline` | Montserrat 600, 520px wide, wraps ≥2 lines | `typeface="Montserrat SemiBold"`, `wrap="none"`, ≥1 `<a:br/>` |
| `.cover` img | 1×1 PNG in 200×100 box, `object-fit:cover` | `<a:srcRect l="0" t="25000" r="0" b="25000"/>` (visH=0.5 → cropY=25%) |
| `.clip` img | 160×160, parent `border-radius:24px;overflow:hidden` | pic geometry `prst="roundRect"` with `fmla="val 15000"` (24/80×50000) |
| `.uniform` | 240×120, `border-radius:12px` | `fmla="val 10000"` (12/120×100000 — proves R6.4 fix) |
| `.callout` | 300×90, `border-radius:0 18px 18px 0` | `<a:custGeom>` with 2 `<a:arcTo` (tr+br vertical pair — impossible with preset geometries) |

---

### Task 1: Promote jszip to a runtime dependency (R6.6, AC-9)

**Files:**
- Modify: `package.json`
- Modify: `Issues - Pending Items.md`

- [ ] **Step 1: Re-vet jszip per the dependency-vetting procedure**

Run: `npm view jszip versions --json | tail -5`
Expected: `3.10.1` is the latest stable (no newer major).

Run: `npm audit --json | head -30`
Expected: zero advisories baseline (`"vulnerabilities": {}` counts all 0).

- [ ] **Step 2: Move jszip from devDependencies to dependencies**

In `package.json`, remove `"jszip": "^3.10.1"` from `devDependencies` and add it to `dependencies` (keep the same `^3.10.1` pin, already vetted 2026-06-09):

```json
"dependencies": {
  "jszip": "^3.10.1",
  "playwright": "^1.60.0",
  "pptxgenjs": "^4.0.1"
}
```

- [ ] **Step 3: Install and audit**

Run: `npm install && npm audit`
Expected: `found 0 vulnerabilities`.

- [ ] **Step 4: Record the vetting-log entry**

In `Issues - Pending Items.md`, under the "Dependency vetting log" section, add:

```markdown
- jszip ^3.10.1 promoted devDependency → runtime dependency for the post-OOXML patch pass (R6); re-vetted 2026-06-11: latest stable on registry, npm audit clean.
```

- [ ] **Step 5: Verify nothing broke**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` (24 checks).

---

### Task 2: Fidelity fixture + `xmlChecks` harness mechanism + AC-1 baseline

**Files:**
- Create: `test_scripts/fixtures/synthetic-fidelity.html`
- Modify: `test_scripts/validate-pptx.ts`
- Modify: `test_scripts/run-harness.ts`

- [ ] **Step 1: Create the fixture**

Create `test_scripts/fixtures/synthetic-fidelity.html` exactly:

```html
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body { margin: 0; }
  .slide { position: relative; width: 1280px; height: 720px; background: #f1f5f9; overflow: hidden; font-family: Arial, sans-serif; }
  .headline { position: absolute; left: 60px; top: 40px; width: 520px; margin: 0; font-family: Montserrat, sans-serif; font-weight: 600; font-size: 40px; color: #0b1f3a; }
  .card { position: absolute; left: 60px; top: 220px; width: 420px; height: 160px; background: rgba(255, 255, 255, 0.86); box-shadow: 0 6px 18px -6px rgba(2, 6, 23, 0.35); }
  .card p { margin: 16px; font-size: 20px; color: #1f2937; }
  .timeline { position: absolute; left: 560px; top: 220px; width: 300px; height: 160px; }
  .timeline::before { content: ''; position: absolute; left: 24px; top: 0; bottom: 0; width: 4px; background: #0a4595; }
  .timeline p { margin: 0 0 0 48px; font-size: 18px; color: #1f2937; }
  .cover { position: absolute; left: 920px; top: 60px; width: 200px; height: 100px; object-fit: cover; }
  .clip { position: absolute; left: 920px; top: 220px; width: 160px; height: 160px; border-radius: 24px; overflow: hidden; }
  .clip img { width: 100%; height: 100%; object-fit: cover; }
  .uniform { position: absolute; left: 60px; top: 480px; width: 240px; height: 120px; border-radius: 12px; background: #ffffff; }
  .callout { position: absolute; left: 360px; top: 480px; width: 300px; height: 90px; border-radius: 0 18px 18px 0; background: #1b6fc2; }
  .callout p { margin: 12px 18px; color: #ffffff; font-size: 18px; }
</style>
</head>
<body>
<section class="slide">
  <h1 class="headline">Fidelity fixture proves converter parity with the translator rules</h1>
  <div class="card"><p>Semi-transparent card over a solid backdrop.</p></div>
  <div class="timeline"><p>Timeline entry beside a pseudo-element bar.</p></div>
  <img class="cover" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==" alt="">
  <div class="clip"><img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==" alt=""></div>
  <div class="uniform"></div>
  <div class="callout"><p>Right-rounded callout.</p></div>
</section>
</body>
</html>
```

(The data URI is a 1×1 PNG, so `naturalWidth = naturalHeight = 1` — crop math is hand-computable.)

- [ ] **Step 2: Add the `xmlChecks` mechanism to the validator**

In `test_scripts/validate-pptx.ts`, extend `Expectation` (after the `minPics` field):

```typescript
export interface XmlCheck {
  /** check label printed in the harness table */
  name: string;
  /** 1-based slide number whose XML is tested */
  slide: number;
  /** regex source tested against the slide XML (global) */
  regex: string;
  /** minimum number of matches required */
  min: number;
}

export interface Expectation {
  name: string;
  slideCount: number;
  /** strings that must appear as native text somewhere in the deck */
  keyStrings: string[];
  /** minimum number of <p:sp> with solid fill across the deck */
  minFilledShapes: number;
  /** minimum number of <p:pic> across the deck */
  minPics: number;
  /** per-slide regex assertions for feature-level OOXML checks */
  xmlChecks?: XmlCheck[];
}
```

At the end of `validatePptx` (after the geometry-sanity check, before `return results;`), add:

```typescript
  // feature-level OOXML assertions
  for (const xc of exp.xmlChecks ?? []) {
    const xml = slideXmls[xc.slide - 1] ?? '';
    const count = (xml.match(new RegExp(xc.regex, 'g')) ?? []).length;
    push(
      xc.name,
      count >= xc.min,
      `regex /${xc.regex}/ matched ${count} time(s) on slide ${xc.slide}, expected >= ${xc.min}`
    );
  }
```

- [ ] **Step 3: Make key-string matching whitespace-insensitive**

(Frozen lines — Task 5 — will split long sentences into per-line runs; reconstructing text by joining `<a:t>` contents and comparing space-free keeps the check stable for both old and new output.)

In `test_scripts/validate-pptx.ts`, replace:

```typescript
  // key strings present as native text
  const allText = decodeXmlEntities(slideXmls.join('\n'));
  const missingStrings = exp.keyStrings.filter((s) => !allText.includes(s));
```

with:

```typescript
  // key strings present as native text (whitespace-insensitive: frozen lines
  // split sentences into per-line runs, so compare with all spaces stripped)
  const allTextCompact = slideXmls
    .map((xml) =>
      [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => decodeXmlEntities(m[1])).join(' ')
    )
    .join('\n')
    .replace(/\s+/g, '');
  const missingStrings = exp.keyStrings.filter((s) => !allTextCompact.includes(s.replace(/\s+/g, '')));
```

- [ ] **Step 4: Add the `fidelity` harness case**

In `test_scripts/run-harness.ts`, append to the `CASES` array (after the `synthetic-hidden` entry):

```typescript
  {
    name: 'fidelity',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic-fidelity.html'),
    output: path.join(OUT_DIR, 'synthetic-fidelity.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'fidelity',
      slideCount: 1,
      keyStrings: ['Fidelity', 'Semi-transparent', 'Timeline entry', 'Right-rounded'],
      minFilledShapes: 3, // card + uniform + callout (pseudo bar arrives with R3)
      minPics: 2, // cover image + clipped image
      xmlChecks: [
        // entries appended task by task (Tasks 3-10)
      ],
    },
  },
```

- [ ] **Step 5: Run the harness — fixture must convert cleanly at baseline**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` — the new `fidelity` case passes its 6 structural checks; existing 4 cases unaffected.

- [ ] **Step 6: Capture the AC-1 translator baseline (for the Task 11 before/after comparison)**

```bash
cd ../TranslatorHtmlPpt && npm run build && cd ../html2pptx-converter-fable-5
node ../TranslatorHtmlPpt/dist/src/translate.js \
  --html samples/generic-dom-sample.html \
  --pptx test_scripts/output/generic-dom-sample.pptx \
  --workdir /tmp/tr-baseline-generic --no-render --json > /tmp/tr-baseline-generic.json
node ../TranslatorHtmlPpt/dist/src/translate.js \
  --html samples/nbg-bank-results-public-presentation.html \
  --pptx test_scripts/output/nbg-bank-results.pptx \
  --workdir /tmp/tr-baseline-nbg --profile nbg --no-render --json > /tmp/tr-baseline-nbg.json
for k in freeze-lines add-shape set-fill set-shadow set-srcrect round-image set-corner-radius round-corners set-geometry; do
  echo "$k: generic=$(grep -o "\"$k\"" /tmp/tr-baseline-generic.json | wc -l) nbg=$(grep -o "\"$k\"" /tmp/tr-baseline-nbg.json | wc -l)"
done | tee /tmp/tr-baseline-counts.txt
```

Expected: non-zero counts for several fix kinds (this is the "before" picture AC-1 measures against).

---

### Task 3: R7 — box-shadow spread compensation + `--shadow-calibration`

**Files:**
- Create: `src/calibration.ts`
- Modify: `src/types.ts`, `src/extract.ts`, `src/convert.ts`, `src/index.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness checks**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks` array:

```typescript
        { name: 'R7 spread shadow blurRad', slide: 1, regex: 'blurRad="228600"', min: 1 },
        { name: 'R7 spread shadow dist', slide: 1, regex: 'dist="114300"', min: 1 },
        { name: 'R7 spread shadow alpha', slide: 1, regex: '<a:alpha val="21000"/>', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL — the three new checks fail (current output: blurRad from 18px=13.5pt=171450, fixed alpha 10000).

- [ ] **Step 2: Create `src/calibration.ts`**

```typescript
/**
 * Shadow calibration: PPTX outer shadows have no CSS `spread` equivalent.
 * When spread != 0 the converter folds it into blur/distance/alpha using
 * factors calibrated against real PowerPoint rendering (values proven in
 * TranslatorHtmlPpt, profiles/nbg.json, 2026-06). Defaults are overridable
 * via --shadow-calibration <file.json>; the override file is OPTIONAL, but
 * a provided-yet-unreadable/invalid file is an error (no silent fallback).
 */
import * as fs from 'node:fs';

export interface ShadowCalibration {
  blurFactor: number;
  distFactor: number;
  alphaFactor: number;
}

export const DEFAULT_SHADOW_CALIBRATION: ShadowCalibration = {
  blurFactor: 2.0,
  distFactor: 1.0,
  alphaFactor: 0.9,
};

export function loadShadowCalibration(filePath?: string): ShadowCalibration {
  if (filePath === undefined) return DEFAULT_SHADOW_CALIBRATION;
  if (!fs.existsSync(filePath)) {
    throw new Error(`--shadow-calibration file not found: ${filePath}`);
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch (err) {
    throw new Error(
      `--shadow-calibration file is not valid JSON: ${filePath} (${(err as Error).message})`
    );
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new Error(`--shadow-calibration must be a JSON object: ${filePath}`);
  }
  const o = parsed as Record<string, unknown>;
  const cal: ShadowCalibration = { ...DEFAULT_SHADOW_CALIBRATION };
  for (const key of ['blurFactor', 'distFactor', 'alphaFactor'] as const) {
    if (o[key] !== undefined) {
      if (typeof o[key] !== 'number' || !isFinite(o[key] as number)) {
        throw new Error(`--shadow-calibration "${key}" must be a finite number: ${filePath}`);
      }
      cal[key] = o[key] as number;
    }
  }
  return cal;
}
```

- [ ] **Step 3: Capture spread in the IR**

In `src/types.ts`, add to `ShadowIR` (after `angleDeg`):

```typescript
  /** CSS box-shadow spread radius in px (0 when absent) */
  spreadPx: number;
```

In `src/extract.ts`, inside `parseBoxShadow`: extend the `ShadowOut` interface with `spreadPx: number;`, then replace:

```typescript
    const blur = lengths[2] ?? 0;
    // spread (lengths[3]) has no PPTX equivalent — ignored
```

with:

```typescript
    const blur = lengths[2] ?? 0;
    const spread = lengths[3] ?? 0; // folded into blur/dist/alpha by the converter
```

and add `spreadPx: spread,` to the returned object.

- [ ] **Step 4: Apply the calibration in the converter**

In `src/convert.ts`:

1. Add the import: `import { DEFAULT_SHADOW_CALIBRATION, type ShadowCalibration } from './calibration.js';`
2. Change `addShape`'s signature to `function addShape(pptx: PptxGenJS, slide: PptxGenJS.Slide, el: ShapeIR, cal: ShadowCalibration): void` and update the call site in `buildPptx` to `addShape(pptx, slide, el, cal);`.
3. In `buildPptx`, add a `fidelity` options parameter (full signature lands here; Task 4 extends it):

```typescript
export interface FidelityOptions {
  shadowCal?: ShadowCalibration;
}

export async function buildPptx(
  slides: SlideIR[],
  inputHtmlPath: string,
  outputPath: string,
  warn: WarningCollector,
  fidelity?: FidelityOptions
): Promise<ObjectCounts> {
  ...
  const cal = fidelity?.shadowCal ?? DEFAULT_SHADOW_CALIBRATION;
```

4. Replace the shadow block in `addShape`:

```typescript
  if (el.shadow) {
    const s = el.shadow;
    if (s.spreadPx !== 0) {
      // CSS spread has no PPTX equivalent: fold it into blur/distance/alpha.
      // Negative spread shrinks the shadow before blurring, so only part of
      // the falloff is visible — same approximation the translator validated.
      const effBlur = Math.max(0, s.blurPx + s.spreadPx);
      const alphaScale = s.blurPx > 0 ? effBlur / s.blurPx : 1;
      opts.shadow = {
        type: 'outer',
        color: s.color,
        opacity: Math.min(1, round(s.opacity * alphaScale * cal.alphaFactor, 4)),
        blur: Math.min(100, round(pxToPt(cal.blurFactor * effBlur), 2)),
        offset: Math.min(200, round(pxToPt(cal.distFactor * effBlur), 2)),
        angle: Math.round(s.angleDeg) % 360,
      };
    } else {
      // spread-free shadows keep the existing calibration (R7.3 no-regression)
      opts.shadow = {
        type: 'outer',
        color: s.color,
        opacity: SHADOW_OPACITY,
        blur: Math.min(100, round(pxToPt(s.blurPx), 2)),
        offset: Math.min(200, round(pxToPt(s.offsetPx), 2)),
        angle: Math.round(s.angleDeg) % 360,
      };
    }
  }
```

- [ ] **Step 5: Wire the CLI flag**

In `src/types.ts`, add to `ConvertOptions`:

```typescript
  /** optional shadow-calibration override file (JSON: blurFactor/distFactor/alphaFactor) */
  shadowCalibrationPath?: string;
```

In `src/index.ts`:
1. Import: `import { loadShadowCalibration } from './calibration.js';`
2. In `runConversion`, load and thread it:

```typescript
  const shadowCal = loadShadowCalibration(options.shadowCalibrationPath);
  ...
  const counts = await buildPptx(slides, inputAbs, options.output, warn, { shadowCal });
```

3. In `parseArgs`, add a `let shadowCalibrationPath: string | undefined;`, the flag branch, and include it in the returned options:

```typescript
    } else if (a === '--shadow-calibration') {
      shadowCalibrationPath = next(i, a);
      i++;
```

4. In `usage()`, add the line:

```
  --shadow-calibration <file.json>  Override shadow spread calibration factors
                             (blurFactor/distFactor/alphaFactor; defaults 2.0/1.0/0.9)
```

- [ ] **Step 6: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including the three R7 checks. Existing cases unaffected (their shadows have spread 0 → unchanged path).

Run (override error behavior): `node dist/src/index.js test_scripts/fixtures/synthetic-fidelity.html --shadow-calibration /nonexistent.json -o /tmp/x.pptx; echo "exit=$?"`
Expected: `Error: --shadow-calibration file not found: /nonexistent.json` and `exit=1`.

---

### Task 4: R2 — full font weight→face map + `--face-map`

**Files:**
- Create: `src/face-map.ts`
- Modify: `src/types.ts`, `src/convert.ts`, `src/index.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness check**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R2 weight-600 SemiBold face', slide: 1, regex: 'typeface="Montserrat SemiBold"', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on the new check (current output: `typeface="Montserrat"` with bold).

- [ ] **Step 2: Create `src/face-map.ts`**

```typescript
/**
 * Weight -> typeface mapping for families that ship weight grades as
 * separately named faces (OOXML runs only support bold on/off). Table ported
 * from the validated TranslatorHtmlPpt DEFAULT_FACE_MAP (src/util.ts).
 * Families not listed keep the legacy behavior: "<Family> Light" for
 * weights <= 300, bold flag for weights >= 600.
 */
import * as fs from 'node:fs';

export interface FaceEntry {
  face: string;
  bold: boolean;
}

/** family -> CSS weight ('100'..'900') -> face entry */
export type FaceMap = Record<string, Record<string, FaceEntry>>;

export const DEFAULT_FACE_MAP: FaceMap = {
  Aptos: {
    '100': { face: 'Aptos Light', bold: false },
    '200': { face: 'Aptos Light', bold: false },
    '300': { face: 'Aptos Light', bold: false },
    '400': { face: 'Aptos', bold: false },
    '500': { face: 'Aptos', bold: false },
    '600': { face: 'Aptos SemiBold', bold: false },
    '700': { face: 'Aptos', bold: true },
    '800': { face: 'Aptos ExtraBold', bold: false },
    '900': { face: 'Aptos Black', bold: false },
  },
  'Segoe UI': {
    '100': { face: 'Segoe UI Light', bold: false },
    '200': { face: 'Segoe UI Light', bold: false },
    '300': { face: 'Segoe UI Semilight', bold: false },
    '400': { face: 'Segoe UI', bold: false },
    '500': { face: 'Segoe UI', bold: false },
    '600': { face: 'Segoe UI Semibold', bold: false },
    '700': { face: 'Segoe UI', bold: true },
    '800': { face: 'Segoe UI Black', bold: false },
    '900': { face: 'Segoe UI Black', bold: false },
  },
  Roboto: {
    '100': { face: 'Roboto Thin', bold: false },
    '200': { face: 'Roboto Light', bold: false },
    '300': { face: 'Roboto Light', bold: false },
    '400': { face: 'Roboto', bold: false },
    '500': { face: 'Roboto Medium', bold: false },
    '600': { face: 'Roboto Medium', bold: false },
    '700': { face: 'Roboto', bold: true },
    '800': { face: 'Roboto Black', bold: false },
    '900': { face: 'Roboto Black', bold: false },
  },
  Montserrat: {
    '100': { face: 'Montserrat Thin', bold: false },
    '200': { face: 'Montserrat ExtraLight', bold: false },
    '300': { face: 'Montserrat Light', bold: false },
    '400': { face: 'Montserrat', bold: false },
    '500': { face: 'Montserrat Medium', bold: false },
    '600': { face: 'Montserrat SemiBold', bold: false },
    '700': { face: 'Montserrat', bold: true },
    '800': { face: 'Montserrat ExtraBold', bold: false },
    '900': { face: 'Montserrat Black', bold: false },
  },
  'Open Sans': {
    '300': { face: 'Open Sans Light', bold: false },
    '400': { face: 'Open Sans', bold: false },
    '600': { face: 'Open Sans SemiBold', bold: false },
    '700': { face: 'Open Sans', bold: true },
    '800': { face: 'Open Sans ExtraBold', bold: false },
  },
  Lato: {
    '100': { face: 'Lato Hairline', bold: false },
    '300': { face: 'Lato Light', bold: false },
    '400': { face: 'Lato', bold: false },
    '700': { face: 'Lato', bold: true },
    '900': { face: 'Lato Black', bold: false },
  },
  Poppins: {
    '100': { face: 'Poppins Thin', bold: false },
    '200': { face: 'Poppins ExtraLight', bold: false },
    '300': { face: 'Poppins Light', bold: false },
    '400': { face: 'Poppins', bold: false },
    '500': { face: 'Poppins Medium', bold: false },
    '600': { face: 'Poppins SemiBold', bold: false },
    '700': { face: 'Poppins', bold: true },
    '800': { face: 'Poppins ExtraBold', bold: false },
    '900': { face: 'Poppins Black', bold: false },
  },
  Inter: {
    '100': { face: 'Inter Thin', bold: false },
    '200': { face: 'Inter ExtraLight', bold: false },
    '300': { face: 'Inter Light', bold: false },
    '400': { face: 'Inter', bold: false },
    '500': { face: 'Inter Medium', bold: false },
    '600': { face: 'Inter SemiBold', bold: false },
    '700': { face: 'Inter', bold: true },
    '800': { face: 'Inter ExtraBold', bold: false },
    '900': { face: 'Inter Black', bold: false },
  },
  'Helvetica Neue': {
    '100': { face: 'Helvetica Neue UltraLight', bold: false },
    '200': { face: 'Helvetica Neue UltraLight', bold: false },
    '300': { face: 'Helvetica Neue Light', bold: false },
    '400': { face: 'Helvetica Neue', bold: false },
    '500': { face: 'Helvetica Neue Medium', bold: false },
    '600': { face: 'Helvetica Neue Medium', bold: false },
    '700': { face: 'Helvetica Neue', bold: true },
    '800': { face: 'Helvetica Neue', bold: true },
    '900': { face: 'Helvetica Neue', bold: true },
  },
};

/**
 * Load the face map. Absence of the override file path means "use built-in
 * defaults" (optional override, not configuration). A provided but missing
 * or invalid file is an error — no silent fallback.
 */
export function loadFaceMap(filePath?: string): FaceMap {
  if (filePath === undefined) return DEFAULT_FACE_MAP;
  if (!fs.existsSync(filePath)) {
    throw new Error(`--face-map file not found: ${filePath}`);
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch (err) {
    throw new Error(`--face-map file is not valid JSON: ${filePath} (${(err as Error).message})`);
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new Error(`--face-map must be a JSON object keyed by font family: ${filePath}`);
  }
  // custom families merge OVER the built-in defaults (whole-family override)
  return { ...DEFAULT_FACE_MAP, ...(parsed as FaceMap) };
}

/** Resolve weight -> face for a family; unmapped families keep legacy behavior. */
export function resolveFace(map: FaceMap, family: string, weightNum: number): FaceEntry {
  const key = Object.keys(map).find((k) => k.toLowerCase() === family.toLowerCase());
  if (key === undefined) {
    return weightNum <= 300
      ? { face: `${family} Light`, bold: false }
      : { face: family, bold: weightNum >= 600 };
  }
  const table = map[key];
  const weights = Object.keys(table)
    .map((w) => parseInt(w, 10))
    .filter((w) => !isNaN(w));
  if (weights.length === 0) {
    return { face: family, bold: weightNum >= 600 };
  }
  // nearest defined grade; ties resolve to the lighter one
  let best = weights[0];
  for (const w of weights) {
    const d = Math.abs(w - weightNum);
    const bd = Math.abs(best - weightNum);
    if (d < bd || (d === bd && w < best)) best = w;
  }
  return table[String(best)];
}
```

- [ ] **Step 3: Use the map in the converter**

In `src/convert.ts`:
1. Import: `import { DEFAULT_FACE_MAP, resolveFace, type FaceMap } from './face-map.js';`
2. Delete the `LIGHT_WEIGHT_MAX` constant (line 31-32) and update the header comment line `font-weight : >= 600 -> bold; <= 300 -> "<Family> Light" font face` to `font-weight : resolved per-family via the face map (src/face-map.ts)`.
3. Extend `FidelityOptions` with `faceMap?: FaceMap;` and in `buildPptx` add `const faceMap = fidelity?.faceMap ?? DEFAULT_FACE_MAP;`.
4. Change `addText`'s signature to `function addText(slide: PptxGenJS.Slide, el: TextIR, faceMap: FaceMap): void` (call site: `addText(slide, el, faceMap);`) and replace the run-mapping head:

```typescript
  const runs: PptxGenJS.TextProps[] = el.runs.map((r) => {
    const fe = resolveFace(faceMap, r.fontFamily, r.weightNum);
    const o: PptxGenJS.TextPropsOptions = {
      fontFace: fe.face,
      fontSize: round(pxToPt(r.fontSizePx), 2),
      bold: fe.bold,
      italic: r.italic,
      color: r.color,
    };
```

- [ ] **Step 4: Wire the CLI flag**

In `src/types.ts`, add to `ConvertOptions`:

```typescript
  /** optional face-map override file (JSON: family -> weight -> {face, bold}) */
  faceMapPath?: string;
```

In `src/index.ts`: import `loadFaceMap` from `./face-map.js`; in `runConversion` add `const faceMap = loadFaceMap(options.faceMapPath);` and pass `{ shadowCal, faceMap }` to `buildPptx`; in `parseArgs` add the `--face-map` branch (same pattern as `--shadow-calibration`); in `usage()` add:

```
  --face-map <file.json>     Override the built-in font weight->face map
                             (per-family JSON; merged over the defaults)
```

- [ ] **Step 5: Verify the harness and the override semantics (AC-5)**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including `R2 weight-600 SemiBold face`.

Run (override wins):

```bash
printf '{"Montserrat": {"600": {"face": "Montserrat TestFace", "bold": false}}}' > /tmp/face-override.json
node dist/src/index.js test_scripts/fixtures/synthetic-fidelity.html --face-map /tmp/face-override.json -o /tmp/fidelity-override.pptx
unzip -p /tmp/fidelity-override.pptx ppt/slides/slide1.xml | grep -c 'Montserrat TestFace'
```

Expected: count ≥ 1.

Run (invalid file aborts): `node dist/src/index.js test_scripts/fixtures/synthetic-fidelity.html --face-map /nonexistent.json -o /tmp/x.pptx; echo "exit=$?"`
Expected: `Error: --face-map file not found: /nonexistent.json`, `exit=1`.

---

### Task 5: R1 — freeze browser line breaks + `wrap:false`

**Files:**
- Modify: `src/extract.ts`, `src/types.ts`, `src/convert.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness checks**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R1 frozen text boxes (wrap none)', slide: 1, regex: 'wrap="none"', min: 1 },
        { name: 'R1 forced line breaks', slide: 1, regex: '<a:br/>', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on both new checks (current output: `wrap="square"`, no `<a:br/>` because the headline has no `<br>`).

- [ ] **Step 2: Add the frozen-run collector to the extractor**

In `src/extract.ts`, INSIDE `extractSlide` (immediately after the existing `collectRuns` function — both must stay nested for `page.evaluate` serialization), add:

```typescript
  interface WordMeasure {
    text: string;
    left: number;
    top: number;
    width: number;
    height: number;
    fontFamily: string;
    fontSizePx: number;
    bold: boolean;
    weightNum: number;
    italic: boolean;
    color: string;
    transparency: number;
    letterSpacingPx: number;
  }

  /** Per-word geometry of a block's inline content via Range.getClientRects(). */
  function collectWords(blockEl: Element): WordMeasure[] {
    const words: WordMeasure[] = [];
    function visitNode(node: Node): void {
      for (const child of Array.prototype.slice.call(node.childNodes) as Node[]) {
        if (child.nodeType === Node.TEXT_NODE) {
          const textNode = child as Text;
          const parent = textNode.parentElement;
          if (!parent) continue;
          const cs = window.getComputedStyle(parent);
          const raw = textNode.textContent || '';
          const re = /\S+/g;
          let m: RegExpExecArray | null;
          while ((m = re.exec(raw)) !== null) {
            const range = document.createRange();
            range.setStart(textNode, m.index);
            range.setEnd(textNode, m.index + m[0].length);
            const rects = range.getClientRects();
            if (rects.length === 0) continue;
            const r = rects[0]; // a word split across lines by hyphenation keeps its first rect
            const ls = cs.letterSpacing;
            const weight = parseInt(cs.fontWeight, 10);
            const weightNum = isNaN(weight) ? (cs.fontWeight === 'bold' ? 700 : 400) : weight;
            words.push({
              text: applyTextTransform(m[0], cs.textTransform),
              left: r.left,
              top: r.top,
              width: r.width,
              height: r.height,
              fontFamily: parsePrimaryFont(cs.fontFamily),
              fontSizePx: parseFloat(cs.fontSize),
              bold: weightNum >= 600,
              weightNum,
              italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
              color: rgbToHex(cs.color),
              transparency: alphaToTransparency(alphaOf(cs.color)),
              letterSpacingPx: ls === 'normal' ? 0 : parseFloat(ls) || 0,
            });
          }
        } else if (child.nodeType === Node.ELEMENT_NODE) {
          const el = child as Element;
          const ecs = window.getComputedStyle(el);
          if (ecs.display === 'none' || ecs.visibility === 'hidden') continue;
          if (isInlineDisplay(ecs)) visitNode(el);
          // non-inline children emit their own IR during the main walk
        }
      }
    }
    visitNode(blockEl);
    return words;
  }

  function sameRunStyle(a: WordMeasure, b: WordMeasure): boolean {
    return (
      a.fontFamily === b.fontFamily &&
      a.weightNum === b.weightNum &&
      a.fontSizePx === b.fontSizePx &&
      a.italic === b.italic &&
      a.color === b.color &&
      a.transparency === b.transparency &&
      a.letterSpacingPx === b.letterSpacingPx
    );
  }

  /**
   * Freeze the browser's rendered lines: group word rects into lines by
   * vertical mid-point, emit one run per styled segment, and force a break
   * on each line's last run so PowerPoint cannot re-wrap. Returns null when
   * nothing was measurable (caller falls back to collectRuns + wrap).
   */
  function collectFrozenRuns(blockEl: Element): RawRun[] | null {
    const words = collectWords(blockEl);
    if (words.length === 0) return null;
    const lines: { words: WordMeasure[]; top: number; bottom: number }[] = [];
    for (const w of words) {
      const mid = w.top + w.height / 2;
      let line = lines.find((l) => mid >= l.top && mid <= l.bottom);
      if (!line) {
        line = { words: [], top: w.top, bottom: w.top + w.height };
        lines.push(line);
      } else {
        line.top = Math.min(line.top, w.top);
        line.bottom = Math.max(line.bottom, w.top + w.height);
      }
      line.words.push(w);
    }
    lines.sort((a, b) => a.top - b.top);
    const runs: RawRun[] = [];
    lines.forEach((line, li) => {
      line.words.sort((a, b) => a.left - b.left);
      let prev: WordMeasure | undefined;
      let current: RawRun | undefined;
      for (const w of line.words) {
        // adjacent fragments with no horizontal gap (e.g. <em>tech</em>nology)
        // join without an injected space
        const gap = prev ? w.left - (prev.left + prev.width) : 0;
        const sep = prev && gap >= 0.12 * w.fontSizePx ? ' ' : '';
        if (current && prev && sameRunStyle(prev, w)) {
          current.text += sep + w.text;
        } else {
          current = {
            text: (current ? sep : '') + w.text,
            fontFamily: w.fontFamily,
            fontSizePx: w.fontSizePx,
            bold: w.bold,
            weightNum: w.weightNum,
            italic: w.italic,
            color: w.color,
            transparency: w.transparency,
            letterSpacingPx: w.letterSpacingPx,
          };
          runs.push(current);
        }
        prev = w;
      }
      if (li < lines.length - 1 && runs.length > 0) {
        runs[runs.length - 1].breakLine = true; // frozen line end
      }
    });
    return runs;
  }
```

- [ ] **Step 3: Use frozen runs in the TEXT section**

In `src/extract.ts`, in the main walk's TEXT section, replace:

```typescript
    if (hasDirectText(htmlEl) && !consumedByParent) {
      const runs = collectRuns(htmlEl);
      if (runs.length > 0) {
```

with:

```typescript
    if (hasDirectText(htmlEl) && !consumedByParent) {
      let runs = collectFrozenRuns(htmlEl);
      let frozenLines = true;
      if (runs === null) {
        warnings.push(`<${tag}>: line freezing failed (no measurable word rects) — text may re-wrap in PowerPoint`);
        runs = collectRuns(htmlEl);
        frozenLines = false;
      }
      if (runs.length > 0) {
```

and add `frozenLines,` to the pushed text element object (next to `bullet: !!isLi,`).

- [ ] **Step 4: Suppress re-wrapping in the converter**

In `src/types.ts`, add to `TextIR` (after `runs`):

```typescript
  /** runs carry the browser's rendered line breaks — emit wrap:false */
  frozenLines?: boolean;
```

In `src/convert.ts` `addText`, replace `wrap: true,` with:

```typescript
    wrap: el.frozenLines === true ? false : true,
```

- [ ] **Step 5: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` — both R1 checks pass; all pre-existing cases still pass (key strings survive thanks to the Task 2 whitespace-insensitive matching; text/shape/image object counts printed per case should be unchanged or text counts equal — compare against the Task 2 run output).

---

### Task 6: R3 — visible `::before`/`::after` pseudo-elements

**Files:**
- Modify: `src/extract.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness check**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`, and bump the case's `minFilledShapes` from `3` to `4`:

```typescript
        { name: 'R3 pseudo-element bar shape', slide: 1, regex: 'val="0A4595"', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on the new check (the `.timeline::before` bar is currently invisible to the walk).

- [ ] **Step 2: Add the pseudo-rect resolver to the extractor**

In `src/extract.ts`, INSIDE `extractSlide` (after `parseBoxShadow`), add:

```typescript
  /** Approximate layout rect of an absolutely-positioned pseudo-element. */
  function pseudoRect(
    ownerRect: DOMRect,
    pcs: CSSStyleDeclaration
  ): { left: number; top: number; width: number; height: number } | null {
    const px = (v: string): number | null => {
      const n = parseFloat(v);
      return isNaN(n) ? null : n;
    };
    const left = px(pcs.left);
    const right = px(pcs.right);
    const top = px(pcs.top);
    const bottom = px(pcs.bottom);
    const width = px(pcs.width);
    const height = px(pcs.height);
    let x: number | null = null;
    let w: number | null = null;
    if (left !== null && right !== null && width === null) {
      x = ownerRect.left + left;
      w = ownerRect.width - left - right;
    } else if (left !== null && width !== null) {
      x = ownerRect.left + left;
      w = width;
    } else if (right !== null && width !== null) {
      x = ownerRect.right - right - width;
      w = width;
    } else if (width !== null) {
      x = ownerRect.left;
      w = width;
    }
    let y: number | null = null;
    let h: number | null = null;
    if (top !== null && bottom !== null && height === null) {
      y = ownerRect.top + top;
      h = ownerRect.height - top - bottom;
    } else if (top !== null && height !== null) {
      y = ownerRect.top + top;
      h = height;
    } else if (bottom !== null && height !== null) {
      y = ownerRect.bottom - bottom - height;
      h = height;
    } else if (height !== null) {
      y = ownerRect.top;
      h = height;
    }
    if (x === null || y === null || w === null || h === null || w <= 0 || h <= 0) return null;
    return { left: x, top: y, width: w, height: h };
  }
```

- [ ] **Step 3: Emit pseudo-elements as shapes in the walk**

In `src/extract.ts`, in the main walk, AFTER the entire SHAPE section (`if (!hasGradient) { ... }` block) and BEFORE the TEXT section (`const consumedByParent = ...`), add:

```typescript
    // ---------- visible ::before / ::after pseudo-elements ----------
    for (const which of ['::before', '::after'] as const) {
      const pcs = window.getComputedStyle(htmlEl, which);
      if (!pcs || pcs.content === 'none' || pcs.content === '') continue;
      if (pcs.display === 'none' || parseFloat(pcs.opacity) === 0) continue;
      const pseudoBgOk = hasVisibleBg(pcs.backgroundColor);
      const pseudoGradient = pcs.backgroundImage !== 'none' && pcs.backgroundImage.includes('gradient(');
      if (!pseudoBgOk && !pseudoGradient) continue;
      if (pcs.position !== 'absolute' && pcs.position !== 'fixed') {
        warnings.push(`${which} on <${tag}> paints but is not absolutely positioned — skipped`);
        continue;
      }
      const pr = pseudoRect(rawRect, pcs);
      if (!pr) {
        warnings.push(`${which} on <${tag}> paints but its rect could not be resolved — skipped`);
        continue;
      }
      const prNorm = {
        x: (pr.left - containerRect.left) / scaleX,
        y: (pr.top - containerRect.top) / scaleY,
        w: pr.width / scaleX,
        h: pr.height / scaleY,
      };
      const pseudoOpacity = parseFloat(pcs.opacity);
      const pseudoAlpha = alphaOf(pcs.backgroundColor) * (isNaN(pseudoOpacity) ? 1 : pseudoOpacity);
      let pRadius = parseFloat(pcs.borderTopLeftRadius) || 0;
      pRadius = Math.min(pRadius, Math.min(prNorm.w, prNorm.h) / 2);
      elements.push({
        kind: 'shape',
        rect: prNorm,
        radiusPx: pRadius,
        isCircle:
          pRadius >= Math.min(prNorm.w, prNorm.h) / 2 - 0.5 &&
          Math.abs(prNorm.w - prNorm.h) <= 0.1 * Math.max(prNorm.w, prNorm.h),
        fill: {
          color: rgbToHex(pcs.backgroundColor),
          transparency: alphaToTransparency(pseudoAlpha),
        },
      });
      if (pseudoGradient) {
        warnings.push(`${which} on <${tag}> has a gradient — approximated with its background color`);
      }
    }
```

- [ ] **Step 4: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including `R3 pseudo-element bar shape` and the raised `minFilledShapes` (4). The NBG case's shape count will rise (its decks use pseudo-elements) — `minFilledShapes` thresholds are minimums, so no other change needed.

---

### Task 7: R6 core — post-OOXML patcher, rounded image masks, exact `rectRadius` (R6.1/R6.2/R6.4/R6.7)

**Files:**
- Create: `src/patch-ooxml.ts`
- Modify: `src/convert.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness checks**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R6 rounded image mask adj', slide: 1, regex: 'fmla="val 15000"', min: 1 },
        { name: 'R6.4 exact uniform radius adj', slide: 1, regex: 'fmla="val 10000"', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on both (clip image is rectangular + warned; uniform card's adj is the inflated wrong-unit value).

- [ ] **Step 2: Create `src/patch-ooxml.ts`**

```typescript
/**
 * Post-OOXML patch pass. pptxgenjs cannot express some OOXML constructs
 * (rounded picture masks, per-corner radii, exact source crops); this module
 * re-opens the generated .pptx with jszip and applies targeted string-level
 * XML edits to shapes/pictures located by the deterministic objectName the
 * converter assigned (<p:cNvPr name="...">). Patches degrade to warnings,
 * never throw: a missed patch leaves a valid (just less faithful) deck.
 */
import * as fs from 'node:fs';
import JSZip from 'jszip';
import { WarningCollector } from './warn.js';

const EMU_PER_PX = 9525;

export type PatchTarget =
  | { kind: 'round-image'; slide: number; name: string; radiusPx: number }
  | { kind: 'src-rect'; slide: number; name: string; l: number; t: number; r: number; b: number } // 0..1 crop fractions
  | { kind: 'per-corner'; slide: number; name: string; radiiPx: [number, number, number, number] }; // tl,tr,br,bl px

/** Locate the <p:sp>/<p:pic> block whose <p:cNvPr> carries name="..." */
function findBlock(xml: string, name: string, tag: 'p:sp' | 'p:pic'): { start: number; end: number } | null {
  const nameIdx = xml.indexOf(`name="${name}"`);
  if (nameIdx === -1) return null;
  const start = xml.lastIndexOf(`<${tag}>`, nameIdx);
  const end = xml.indexOf(`</${tag}>`, nameIdx);
  if (start === -1 || end === -1) return null;
  return { start, end: end + `</${tag}>`.length };
}

function extOf(block: string): { cx: number; cy: number } | null {
  const m = block.match(/<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/);
  return m ? { cx: parseInt(m[1], 10), cy: parseInt(m[2], 10) } : null;
}

/** Remove any existing geometry and insert the replacement after </a:xfrm>. */
function replaceGeometry(block: string, geometryXml: string): string | null {
  let out = block.replace(/<a:prstGeom[\s\S]*?<\/a:prstGeom>|<a:prstGeom[^>]*\/>/g, '');
  out = out.replace(/<a:custGeom[\s\S]*?<\/a:custGeom>/g, '');
  const anchor = out.indexOf('</a:xfrm>');
  if (anchor === -1) return null;
  const insertAt = anchor + '</a:xfrm>'.length;
  return out.slice(0, insertAt) + geometryXml + out.slice(insertAt);
}

function roundRectGeom(adj: number): string {
  return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
}

/** Per-corner rounded rectangle as a custom geometry path (all values EMU). */
function perCornerGeom(cx: number, cy: number, radiiPx: [number, number, number, number]): string {
  const maxR = Math.min(cx, cy) / 2;
  const [tl, tr, br, bl] = radiiPx.map((r) =>
    Math.max(0, Math.min(Math.round(r * EMU_PER_PX), maxR))
  ) as [number, number, number, number];
  const Q = 5400000; // 90 degrees in 60000ths
  const seg: string[] = [];
  seg.push(`<a:moveTo><a:pt x="${tl}" y="0"/></a:moveTo>`);
  seg.push(`<a:lnTo><a:pt x="${cx - tr}" y="0"/></a:lnTo>`);
  if (tr > 0) seg.push(`<a:arcTo wR="${tr}" hR="${tr}" stAng="16200000" swAng="${Q}"/>`);
  seg.push(`<a:lnTo><a:pt x="${cx}" y="${cy - br}"/></a:lnTo>`);
  if (br > 0) seg.push(`<a:arcTo wR="${br}" hR="${br}" stAng="0" swAng="${Q}"/>`);
  seg.push(`<a:lnTo><a:pt x="${bl}" y="${cy}"/></a:lnTo>`);
  if (bl > 0) seg.push(`<a:arcTo wR="${bl}" hR="${bl}" stAng="${Q}" swAng="${Q}"/>`);
  seg.push(`<a:lnTo><a:pt x="0" y="${tl}"/></a:lnTo>`);
  if (tl > 0) seg.push(`<a:arcTo wR="${tl}" hR="${tl}" stAng="10800000" swAng="${Q}"/>`);
  seg.push('<a:close/>');
  return (
    `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:rect l="0" t="0" r="${cx}" b="${cy}"/>` +
    `<a:pathLst><a:path w="${cx}" h="${cy}">${seg.join('')}</a:path></a:pathLst></a:custGeom>`
  );
}

export async function patchOoxml(
  pptxPath: string,
  targets: PatchTarget[],
  warn: WarningCollector
): Promise<void> {
  if (targets.length === 0) return;
  const zip = await JSZip.loadAsync(fs.readFileSync(pptxPath));

  const bySlide = new Map<number, PatchTarget[]>();
  for (const t of targets) {
    const list = bySlide.get(t.slide) ?? [];
    list.push(t);
    bySlide.set(t.slide, list);
  }

  for (const [slideNo, slideTargets] of bySlide) {
    const entry = `ppt/slides/slide${slideNo}.xml`;
    const file = zip.file(entry);
    if (!file) {
      warn.addForSlide(slideNo, `post-OOXML patch: ${entry} not found — ${slideTargets.length} patch(es) skipped`);
      continue;
    }
    let xml = await file.async('string');
    for (const t of slideTargets) {
      const tag = t.kind === 'per-corner' ? 'p:sp' : 'p:pic';
      const loc = findBlock(xml, t.name, tag);
      if (!loc) {
        warn.addForSlide(slideNo, `post-OOXML patch: <${tag}> named "${t.name}" not found — ${t.kind} skipped`);
        continue;
      }
      const block = xml.slice(loc.start, loc.end);
      let patched: string | null = block;
      if (t.kind === 'round-image') {
        const ext = extOf(block);
        if (!ext) {
          warn.addForSlide(slideNo, `post-OOXML patch: "${t.name}" has no <a:ext> — round-image skipped`);
          continue;
        }
        const halfMinPx = Math.min(ext.cx, ext.cy) / EMU_PER_PX / 2;
        const adj = halfMinPx > 0 ? Math.min(50000, Math.round((t.radiusPx / halfMinPx) * 50000)) : 0;
        patched = replaceGeometry(block, roundRectGeom(adj));
      } else if (t.kind === 'per-corner') {
        const ext = extOf(block);
        if (!ext) {
          warn.addForSlide(slideNo, `post-OOXML patch: "${t.name}" has no <a:ext> — per-corner skipped`);
          continue;
        }
        patched = replaceGeometry(block, perCornerGeom(ext.cx, ext.cy, t.radiiPx));
      } else {
        // src-rect values are 1000ths of a percent and must precede a:stretch/a:tile
        const th = (v: number): string => String(Math.max(0, Math.round(v * 100000)));
        const srcRect = `<a:srcRect l="${th(t.l)}" t="${th(t.t)}" r="${th(t.r)}" b="${th(t.b)}"/>`;
        let body = block.replace(/<a:srcRect[^>]*\/>/g, '');
        const fillMode = body.search(/<a:stretch[\s>/]|<a:tile[\s>/]/);
        if (fillMode !== -1) {
          body = body.slice(0, fillMode) + srcRect + body.slice(fillMode);
        } else {
          body = body.replace('</p:blipFill>', `${srcRect}</p:blipFill>`);
        }
        patched = body;
      }
      if (patched === null) {
        warn.addForSlide(slideNo, `post-OOXML patch: "${t.name}" has no <a:xfrm> anchor — ${t.kind} skipped`);
        continue;
      }
      xml = xml.slice(0, loc.start) + patched + xml.slice(loc.end);
    }
    zip.file(entry, xml);
  }

  const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(pptxPath, buffer);
}
```

- [ ] **Step 3: Thread objectName + patch targets through the converter**

In `src/convert.ts`:

1. Import: `import { patchOoxml, type PatchTarget } from './patch-ooxml.js';`
2. Define a per-build patch context and pass it to `addShape`/`addImage`:

```typescript
interface PatchContext {
  slide: number;
  seq: number;
  patches: PatchTarget[];
}
```

In `buildPptx`, before the `slides.forEach` loop add `const patches: PatchTarget[] = [];`, inside the loop create `const ctx: PatchContext = { slide: slideNumber, seq: 0, patches };`, and extend the call sites: `addShape(pptx, slide, el, cal, ctx)`, `addImage(slide, el, htmlDir, imageCache, warn, slideNumber, ctx)`.

3. In `addImage`, replace the rounded-corner warning branch:

```typescript
    if (isCircle) {
      opts.rounding = true;
    } else if (el.radiusPx > 4) {
      warn.addForSlide(
        slideNumber,
        `image with ${Math.round(el.radiusPx)}px rounded corners placed rectangular (no rounded-rect image mask in PPTX)`
      );
    }
```

with:

```typescript
    if (isCircle) {
      opts.rounding = true;
    } else if (el.radiusPx > 4) {
      // rounded mask applied by the post-OOXML pass (pptxgenjs cannot express it)
      const name = `h2p-pic-${ctx.slide}-${ctx.seq++}`;
      opts.objectName = name;
      ctx.patches.push({ kind: 'round-image', slide: ctx.slide, name, radiusPx: el.radiusPx });
    }
```

4. **R6.4 fix** — in `addShape`, replace the roundRect branch:

```typescript
  } else if (el.radiusPx > 0.5 && el.rect.w > 0 && el.rect.h > 0) {
    shapeType = 'roundRect';
    opts.rectRadius = round(
      Math.min((el.radiusPx * RADIUS_SCALE) / Math.min(el.rect.w, el.rect.h), 0.5)
    );
  }
```

with:

```typescript
  } else if (el.radiusPx > 0.5 && el.rect.w > 0 && el.rect.h > 0) {
    shapeType = 'roundRect';
    // pptxgenjs interprets rectRadius in INCHES:
    //   adj = round(rectRadius * 914400 * 100000 / min(cx, cy))
    // so the px->inch radius yields adj = (radiusPx / minDimPx) * 100000 — exact.
    opts.rectRadius = round(pxToIn(Math.min(el.radiusPx, Math.min(el.rect.w, el.rect.h) / 2)));
  }
```

Delete the `RADIUS_SCALE` constant and the header-comment lines that describe the 1.8× scaling, and update the header formula line to `border-radius : rectRadius = px/96 inches (pptxgenjs converts to an exact adj)`.

5. Invoke the patcher at the end of `buildPptx`, after `fs.writeFileSync(outputPath, buffer);`:

```typescript
  await patchOoxml(outputPath, patches, warn);
```

- [ ] **Step 4: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including the two new checks; the "image with Npx rounded corners placed rectangular" warning no longer appears in the fidelity/nbg case output. NOTE: removing `RADIUS_SCALE` changes every roundRect's `adj` in all fixtures — confirm the 4 pre-existing cases still PASS (their checks don't assert radii) and visually sanity-check one output if in doubt.

---

### Task 8: R6.3 — per-corner radii via custom geometry

**Files:**
- Modify: `src/extract.ts`, `src/types.ts`, `src/convert.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness checks**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R6.3 per-corner custom geometry', slide: 1, regex: '<a:custGeom>', min: 1 },
        { name: 'R6.3 per-corner arcs', slide: 1, regex: '<a:arcTo ', min: 2 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on both (the `.callout`'s `0 18px 18px 0` radii are currently averaged into a uniform roundRect + warning).

- [ ] **Step 2: Capture per-corner radii in the extractor**

In `src/types.ts`, add to `ShapeIR` (after `radiusPx`):

```typescript
  /** per-corner radii [tl, tr, br, bl] in px — present only when asymmetric */
  radiiPx?: [number, number, number, number];
```

In `src/extract.ts`, in the SHAPE section, replace:

```typescript
        const isUniformRadius = radii.every((r) => r === radii[0]);
        let radiusPx = radii.reduce((a, b) => a + b, 0) / 4;
        radiusPx = Math.min(radiusPx, Math.min(rect.w, rect.h) / 2);
        if (!isUniformRadius) {
          warnings.push(`<${tag}>: asymmetric border-radius approximated with uniform average ${radiusPx.toFixed(1)}px`);
        }
```

with:

```typescript
        const isUniformRadius = radii.every((r) => r === radii[0]);
        let radiusPx = radii.reduce((a, b) => a + b, 0) / 4;
        radiusPx = Math.min(radiusPx, Math.min(rect.w, rect.h) / 2);
```

and after `const mainShape: any = { kind: 'shape', rect, radiusPx, isCircle };` add:

```typescript
        if (!isUniformRadius) {
          const clamp = Math.min(rect.w, rect.h) / 2;
          // converted per-corner by the post-OOXML pass (custom geometry)
          mainShape.radiiPx = radii.map((r) => Math.min(r, clamp));
        }
```

- [ ] **Step 3: Route asymmetric shapes through the patcher**

In `src/convert.ts` `addShape`, replace the shape-type selection block with (note: the asymmetric branch must take precedence over circle detection — averaged radii can fake a circle):

```typescript
  let shapeType: PptxGenJS.SHAPE_NAME = 'rect';
  const asymRadii = el.radiiPx !== undefined && el.radiiPx.some((r) => r !== el.radiiPx![0]);
  if (asymRadii) {
    // geometry replaced per-corner by the post-OOXML pass
    const name = `h2p-sp-${ctx.slide}-${ctx.seq++}`;
    opts.objectName = name;
    ctx.patches.push({ kind: 'per-corner', slide: ctx.slide, name, radiiPx: el.radiiPx! });
  } else if (el.isCircle) {
    shapeType = 'ellipse';
  } else if (el.radiusPx > 0.5 && el.rect.w > 0 && el.rect.h > 0) {
    shapeType = 'roundRect';
    // pptxgenjs interprets rectRadius in INCHES:
    //   adj = round(rectRadius * 914400 * 100000 / min(cx, cy))
    // so the px->inch radius yields adj = (radiusPx / minDimPx) * 100000 — exact.
    opts.rectRadius = round(pxToIn(Math.min(el.radiusPx, Math.min(el.rect.w, el.rect.h) / 2)));
  }
```

- [ ] **Step 4: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including both new checks; the "asymmetric border-radius approximated" warning is gone from all case outputs (AC-7).

---

### Task 9: R4 — exact `object-fit: cover` crops via `srcRect`

**Files:**
- Modify: `src/extract.ts`, `src/types.ts`, `src/convert.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness check**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R4 exact cover srcRect', slide: 1, regex: '<a:srcRect l="0" t="25000" r="0" b="25000"/>', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL on the new check.

- [ ] **Step 2: Compute the crop in the extractor**

In `src/types.ts`, add to `ImageIR` (after `objectFit`):

```typescript
  /** exact CSS cover crop as srcRect fractions (0..1 per edge) — cover only */
  srcRect?: { l: number; t: number; r: number; b: number };
```

In `src/extract.ts`, in the IMG branch, replace the `elements.push({ kind: 'image', ... })` call with:

```typescript
      // exact CSS cover crop: scale = max(boxW/natW, boxH/natH), centered
      let srcRect: { l: number; t: number; r: number; b: number } | undefined;
      const fit = cs.objectFit || 'fill';
      if (fit === 'cover' && img.naturalWidth > 0 && img.naturalHeight > 0 && rect.w > 0 && rect.h > 0) {
        const scale = Math.max(rect.w / img.naturalWidth, rect.h / img.naturalHeight);
        const visW = rect.w / scale;
        const visH = rect.h / scale;
        const cropX = (img.naturalWidth - visW) / 2 / img.naturalWidth;
        const cropY = (img.naturalHeight - visH) / 2 / img.naturalHeight;
        if (cropX > 0.0005 || cropY > 0.0005) {
          srcRect = { l: cropX, t: cropY, r: cropX, b: cropY };
        }
      }
      elements.push({
        kind: 'image',
        rect,
        src: img.currentSrc || img.src,
        naturalWidth: img.naturalWidth,
        naturalHeight: img.naturalHeight,
        objectFit: fit,
        radiusPx,
        srcRect,
      });
```

- [ ] **Step 3: Emit the patch target in the converter**

In `src/convert.ts` `addImage`, after the rounded-corner handling block (so an image can carry both patches under one name), add:

```typescript
  if (el.srcRect) {
    // exact browser crop written by the post-OOXML pass (replaces pptxgenjs's own)
    const name = opts.objectName ?? `h2p-pic-${ctx.slide}-${ctx.seq++}`;
    opts.objectName = name;
    ctx.patches.push({ kind: 'src-rect', slide: ctx.slide, name, ...el.srcRect });
  }
```

- [ ] **Step 4: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including `R4 exact cover srcRect` (the `.cover` image: visH = 0.5 → t/b = 25000; the `.clip` image is square-in-square → no crop → untouched). NBG photos now carry exact crops; existing minimum-count checks unaffected.

---

### Task 10: R5 — pre-composite alpha fills under shadows

**Files:**
- Modify: `src/convert.ts`, `test_scripts/run-harness.ts`

- [ ] **Step 1: Add the failing harness check**

In `test_scripts/run-harness.ts`, add to the `fidelity` case's `xmlChecks`:

```typescript
        { name: 'R5 composited opaque card fill', slide: 1, regex: 'val="FDFEFE"', min: 1 },
```

Run: `npm run build && npm run harness`
Expected: FAIL (the card currently emits `FFFFFF` with transparency 14).

- [ ] **Step 2: Implement the compositing**

In `src/convert.ts`:

1. Add the helper above `addShape`:

```typescript
/** Alpha-composite a fill color over an opaque backdrop (all 6-char hex). */
function compositeOver(fgHex: string, fgAlpha: number, bgHex: string): string {
  const ch = (hex: string, i: number): number => parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  const mix = (i: number): number => Math.round(ch(fgHex, i) * fgAlpha + ch(bgHex, i) * (1 - fgAlpha));
  return [mix(0), mix(1), mix(2)].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
}
```

2. Change `addShape`'s signature to accept the slide backdrop: `function addShape(pptx: PptxGenJS, slide: PptxGenJS.Slide, el: ShapeIR, cal: ShadowCalibration, ctx: PatchContext, bg: FillIR | undefined): void` (add `FillIR` to the type import from `./types.js`). In `buildPptx`, compute once per slide before the element loop and pass it:

```typescript
    const solidBg =
      !slideIR.background.needsRaster &&
      slideIR.background.fill &&
      slideIR.background.fill.transparency === 0
        ? slideIR.background.fill
        : undefined;
```

…and call `addShape(pptx, slide, el, cal, ctx, solidBg);`.

3. Replace the fill block in `addShape`:

```typescript
  if (el.fill) {
    // PowerPoint paints the outer shadow BEHIND the shape, so a semi-transparent
    // fill lets the shadow tint the fill gray. When the backdrop is a known
    // solid color, composite the fill opaque instead (R5); otherwise leave the
    // alpha fill untouched — a gray tint beats a wrong composite.
    if (el.shadow && el.fill.transparency > 0 && bg !== undefined) {
      const fgAlpha = 1 - el.fill.transparency / 100;
      opts.fill = { color: compositeOver(el.fill.color, fgAlpha, bg.color), transparency: 0 };
    } else {
      opts.fill = { color: el.fill.color, transparency: el.fill.transparency };
    }
  } else {
    opts.fill = { type: 'none' };
  }
```

- [ ] **Step 3: Verify**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` including `R5 composited opaque card fill`. The `synthetic` fixture's "semi-transparent overlay" has NO shadow → keeps its transparency (R5.3, covered by that case's existing key-string/shape checks still passing).

---

### Task 11: Full-pipeline verification — AC-1 translator-rule silence, AC-2, AC-3

**Files:** none modified (verification only)

- [ ] **Step 1: Full rebuild + harness (AC-2)**

Run: `npm run build && npm run harness`
Expected: `OVERALL: PASS` — all pre-existing checks plus the 11 new fidelity checks.

- [ ] **Step 2: Re-run the translator on the fresh sample outputs (AC-1)**

```bash
node ../TranslatorHtmlPpt/dist/src/translate.js \
  --html samples/generic-dom-sample.html \
  --pptx test_scripts/output/generic-dom-sample.pptx \
  --workdir /tmp/tr-after-generic --no-render --json > /tmp/tr-after-generic.json
node ../TranslatorHtmlPpt/dist/src/translate.js \
  --html samples/nbg-bank-results-public-presentation.html \
  --pptx test_scripts/output/nbg-bank-results.pptx \
  --workdir /tmp/tr-after-nbg --profile nbg --no-render --json > /tmp/tr-after-nbg.json
for k in freeze-lines add-shape set-fill set-shadow set-srcrect round-image set-corner-radius round-corners set-geometry; do
  echo "$k: generic=$(grep -o "\"$k\"" /tmp/tr-after-generic.json | wc -l) nbg=$(grep -o "\"$k\"" /tmp/tr-after-nbg.json | wc -l)"
done | tee /tmp/tr-after-counts.txt
diff /tmp/tr-baseline-counts.txt /tmp/tr-after-counts.txt
```

Expected: counts for `add-shape`, `set-fill`, `set-shadow`, `set-srcrect`, `round-image`, `set-corner-radius`, `round-corners` drop to 0 on both decks. `freeze-lines` corrections either disappear or become no-ops (the translator may still plan run regeneration for matched text — verify by inspecting a couple of planned corrections in the JSON: their target line content must equal what the PPTX already contains). If any count is non-zero with a real delta, inspect the correction's `reason` field, fix the responsible task's code, and re-run. Do NOT modify the translator or the HTML.

- [ ] **Step 3: Valid-PPTX smoke test (AC-3)**

If LibreOffice is installed: `soffice --headless --convert-to pdf --outdir /tmp test_scripts/output/generic-dom-sample.pptx test_scripts/output/nbg-bank-results.pptx && echo OK`
Expected: `OK` with both PDFs produced (a corrupt zip/XML fails conversion).
Additionally ask the user to open both files in PowerPoint and confirm no repair prompt appears (manual step — record the outcome in the task notes).

---

### Task 12: Documentation closure (C4, AC-10)

**Files:**
- Modify: `Issues - Pending Items.md`
- Modify: `docs/design/project-design.md`
- Modify: `docs/design/project-functions.md`
- Modify: `README.md`

- [ ] **Step 1: Update `Issues - Pending Items.md`**

Move these four pending items to the "Completed items" section, each with its solution (keep the remaining pending items — remote images, multi-layer shadows, margin order, stepped decks without `?slide=N` — untouched):

```markdown
- ✅ Rounded-rect image masks — images clipped by a rounded overflow:hidden parent now receive a roundRect geometry via the post-OOXML patch pass (`src/patch-ooxml.ts`, `round-image` patch located by objectName). Resolved 2026-06-11 (plan-002, R6.2).
- ✅ Per-corner border-radius — asymmetric radii are extracted as `ShapeIR.radiiPx` and rendered per-corner-exact with an `<a:custGeom>` arc path in the post-OOXML pass (covers all corner combinations, including vertical pairs the preset geometries cannot express). Resolved 2026-06-11 (plan-002, R6.3).
- ✅ Per-line text splitting — the extractor freezes Chromium's rendered lines via Range.getClientRects() word grouping (`collectFrozenRuns` in `src/extract.ts`); text boxes emit `wrap="none"` so PowerPoint cannot re-wrap. Resolved 2026-06-11 (plan-002, R1).
- ✅ Numeric font weights — full per-family weight→face map (`src/face-map.ts`, 9 families incl. SemiBold/Medium/Black grades), overridable via `--face-map`. Resolved 2026-06-11 (plan-002, R2).
```

Also append to the same section:

```markdown
- ✅ pptxgenjs rectRadius unit bug (suspected → CONFIRMED) — pptxgenjs treats `rectRadius` as inches (`adj = rectRadius×914400×100000/min(cx,cy)`, dist/pptxgen.cjs.js:5467); the converter was passing a ratio, inflating every adj, masked by the RADIUS_SCALE=1.8 tuning hack. Fixed by passing pxToIn(radius) and removing RADIUS_SCALE. Resolved 2026-06-11 (plan-002, R6.4).
```

- [ ] **Step 2: Update `docs/design/project-design.md`**

Add a section "Fidelity upstreaming (plan-002)" describing: the seven behaviors and where each lives (extractor / converter / patch pass), the new `src/patch-ooxml.ts` module and its objectName-based targeting, the face-map and shadow-calibration override layers (optional override files; provided-but-invalid file raises an error — consistent with the no-fallback configuration rule), and the provenance chain (cite `docs/reference/refined-request-upstream-translator-fixes.md` and `docs/reference/codebase-scan-upstream-translator-fixes.md`). State that TranslatorHtmlPpt remains the downstream verification layer and that AC-1 (fix-rule silence) was the acceptance gate.

- [ ] **Step 3: Update `docs/design/project-functions.md`**

Register the new functional behaviors: frozen line breaks (`wrap="none"` + per-line runs, with degradation warning when unmeasurable), weight→face mapping with `--face-map` override, pseudo-element extraction rules (absolute/fixed positioned, painted background, skip conditions), exact cover crops (`srcRect`), alpha-fill compositing condition (alpha fill + shadow + solid slide background), post-OOXML patch pass (three patch kinds, warning-not-error degradation), shadow spread compensation formula and `--shadow-calibration` override.

- [ ] **Step 4: Update `README.md` CLI options**

Add `--face-map <file.json>` and `--shadow-calibration <file.json>` to the options list with one-line descriptions matching `usage()`.

- [ ] **Step 5: Final full verification**

Run: `npm run build && npm run harness && npm audit`
Expected: `OVERALL: PASS`, `found 0 vulnerabilities`.

---

## Spec Coverage Self-Check (for the executor)

| Requirement | Task(s) | Acceptance |
|---|---|---|
| R1 freeze lines | 5 | AC-4 via `wrap="none"`/`<a:br/>` checks + AC-1 |
| R2 face map | 4 | AC-5 via SemiBold check + override/error steps |
| R3 pseudo-elements | 6 | fill-color check + AC-1 add-shape silence |
| R4 cover crops | 9 | AC-6 via exact srcRect check (≤0.1% by construction) |
| R5 alpha compositing | 10 | composite-color check + AC-1 set-fill silence |
| R6.1/6.2 patcher + round-image | 7 | adj 15000 check + AC-7 |
| R6.3 per-corner | 8 | custGeom/arcTo checks + AC-7 |
| R6.4 rectRadius unit | 7 | adj 10000 check (CONFIRMED bug, fixed) |
| R6.6 jszip promotion | 1 | AC-9 (audit clean + vetting log) |
| R6.7 deterministic targeting | 7–9 | objectName on every patched object |
| R7 spread | 3 | blurRad/dist/alpha checks + AC-1 set-shadow no-op |
| C1 TypeScript/module layout | all | new modules under `src/`, extractor logic nested in `extractSlide` |
| C2 genericity | 3, 4 | constants are defaults + override flags; no deck-specific branches |
| C3 harness | 2–10 | every behavior has an `xmlChecks` assertion; pre-existing 24 checks preserved |
| C4 documentation | 12 | AC-10 |
| AC-1 / AC-2 / AC-3 / AC-8 | 11 (baseline in 2) | translator before/after counts; harness; PPTX validity; old fixtures unchanged |
