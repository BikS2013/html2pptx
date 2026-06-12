/**
 * Validation harness — converts all three inputs (generic sample, NBG sample,
 * synthetic fixture) programmatically and validates the produced .pptx files.
 * Prints a PASS/FAIL table and exits 1 on any failure.
 *
 * Run with: npm run harness   (after npm run build)
 */
import * as path from 'node:path';
import * as fs from 'node:fs';
import { runConversion } from '../src/index.js';
import type { ConversionReport } from '../src/types.js';
import { validatePptx, type CheckResult, type Expectation } from './validate-pptx.js';

const ROOT = path.resolve(__dirname, '..', '..'); // dist/test_scripts -> project root
const OUT_DIR = path.join(ROOT, 'test_scripts', 'output');

interface HarnessCase {
  name: string;
  input: string;
  output: string;
  slideSelector: string;
  excludeSelectors?: string[];
  expectation: Expectation;
}

const CASES: HarnessCase[] = [
  {
    name: 'generic',
    input: path.join(ROOT, 'samples', 'generic-dom-sample.html'),
    output: path.join(OUT_DIR, 'generic-dom-sample.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'generic',
      slideCount: 3,
      keyStrings: [
        'Measured DOM content becomes editable PowerPoint objects',
        'Acceptance checks',
        'Native shapes or image objects are present.',
      ],
      minFilledShapes: 6, // 3 rules + 4 cards (white fills) at minimum
      minPics: 1, // logo-small.png on slide 1
    },
  },
  {
    name: 'nbg',
    input: path.join(ROOT, 'samples', 'nbg-bank-results-public-presentation.html'),
    output: path.join(OUT_DIR, 'nbg-bank-results.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'nbg',
      slideCount: 20,
      keyStrings: [
        'How banks explain their yearly results',
        'National Bank of Greece',
        'The basic metric toolkit',
        'Simple rule: compare banks only after translating the jargon into the same plain language.',
      ],
      // the per-slide footer counter ("01 / 20") and deck progress bar are
      // navigation chrome — excluded by default since 2026-06-11
      absentStrings: ['01 / 20', '05 / 20', '20 / 20'],
      minFilledShapes: 30, // cards, kpis, callouts, accent rules... (nav progress bars excluded)
      minPics: 20, // footer logo on content slides + cover photo/logos
    },
  },
  {
    name: 'synthetic',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic.html'),
    output: path.join(OUT_DIR, 'synthetic.pptx'),
    slideSelector: '.page',
    expectation: {
      name: 'synthetic',
      slideCount: 2,
      keyStrings: [
        'Synthetic fixture proves genericity',
        'semi-transparent',
        'Bulleted item two keeps its order.',
      ],
      minFilledShapes: 2, // bordered card + semi-transparent overlay
      minPics: 1, // logo-primary.png
    },
  },
  {
    name: 'synthetic-hidden',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic-hidden.html'),
    output: path.join(OUT_DIR, 'synthetic-hidden.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'synthetic-hidden',
      slideCount: 2,
      keyStrings: [
        'Hidden-stacked deck slide one',
        'Hidden slide becomes a real page',
        'Content measured only after the converter forces this container visible.',
      ],
      minFilledShapes: 3, // 2 cards + at least one tag pill
      minPics: 0,
    },
  },
  {
    name: 'fidelity',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic-fidelity.html'),
    output: path.join(OUT_DIR, 'synthetic-fidelity.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'fidelity',
      slideCount: 1,
      keyStrings: ['Fidelity', 'Semi-transparent', 'Timeline entry', 'Right-rounded', 'Checklist row keeps its glyph inline.'],
      minFilledShapes: 6, // card + uniform + callout + pseudo bar + check pill + check circle
      minPics: 2, // cover image + clipped image
      xmlChecks: [
        // entries appended task by task (Tasks 3-10)
        { name: 'R7 spread shadow blurRad', slide: 1, regex: 'blurRad="228600"', min: 1 },
        { name: 'R7 spread shadow dist', slide: 1, regex: 'dist="114300"', min: 1 },
        { name: 'R7 spread shadow alpha', slide: 1, regex: '<a:alpha val="21000"/>', min: 1 },
        { name: 'R2 weight-600 SemiBold face', slide: 1, regex: 'typeface="Montserrat SemiBold"', min: 1 },
        { name: 'R1 frozen text boxes (wrap none)', slide: 1, regex: 'wrap="none"', min: 1 },
        { name: 'R1 forced line breaks', slide: 1, regex: '<a:br/>', min: 1 },
        { name: 'R3 pseudo-element bar shape', slide: 1, regex: 'val="0A4595"', min: 1 },
        { name: 'R6 rounded image mask adj', slide: 1, regex: 'fmla="val 15000"', min: 1 },
        { name: 'R6.4 exact uniform radius adj', slide: 1, regex: 'fmla="val 10000"', min: 1 },
        { name: 'R6.3 per-corner custom geometry', slide: 1, regex: '<a:custGeom>', min: 1 },
        { name: 'R6.3 per-corner arcs', slide: 1, regex: '<a:arcTo ', min: 2 },
        { name: 'R4 exact cover srcRect', slide: 1, regex: '<a:srcRect l="0" t="25000" r="0" b="25000"/>', min: 1 },
        { name: 'R5 composited opaque card fill', slide: 1, regex: 'val="FDFEFE"', min: 1 },
        // checklist pattern: pseudo content:"✓" glyph extracted as centered text
        { name: 'pseudo content glyph extracted', slide: 1, regex: '<a:t>✓</a:t>', min: 1 },
        { name: 'pseudo glyph centered', slide: 1, regex: 'anchor="ctr"', min: 1 },
        // CSS padding 28/30/28/86 lands on the right insets (pptxgenjs margin
        // order is [left,right,bottom,top] — the converter must compensate)
        { name: 'asymmetric padding inset order', slide: 1, regex: 'lIns="819150" tIns="266700" rIns="285750" bIns="266700"', min: 1 },
      ],
    },
  },
  {
    name: 'code',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic-code.html'),
    output: path.join(OUT_DIR, 'synthetic-code.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'code',
      slideCount: 1,
      keyStrings: ['function greet(name) {', 'return msg;', 'npm run build', '~/app $ node dist/index.js --json'],
      minFilledShapes: 1, // the dark code card
      minPics: 0,
      xmlChecks: [
        // 'Fira Code' (not PPTX-safe) and the generic monospace keyword both
        // resolve to the safe fixed-width face; Consolas passes through verbatim
        { name: 'mono substituted to Courier New', slide: 1, regex: 'typeface="Courier New"', min: 1 },
        { name: 'unsafe mono family absent', slide: 1, regex: 'typeface="Fira Code"', min: 0, max: 0 },
        { name: 'safe mono family kept', slide: 1, regex: 'typeface="Consolas"', min: 1 },
        // code indentation survives as literal spaces inside the runs
        { name: 'indentation preserved (4 spaces)', slide: 1, regex: '<a:t>    const msg', min: 1 },
        { name: 'indentation preserved (return)', slide: 1, regex: '<a:t>    return msg;</a:t>', min: 1 },
        // 5 rendered code lines + 1 blank line = 4 line transitions minimum
        { name: 'code line breaks incl. blank line', slide: 1, regex: '<a:br/>', min: 4 },
      ],
    },
  },
  {
    name: 'nav-exclusion',
    input: path.join(ROOT, 'test_scripts', 'fixtures', 'synthetic-nav.html'),
    output: path.join(OUT_DIR, 'synthetic-nav.pptx'),
    slideSelector: '.slide',
    expectation: {
      name: 'nav-exclusion',
      slideCount: 2,
      keyStrings: [
        'Navigation fixture slide one',
        'Real content survives the navigation exclusion.',
        'Navigation fixture slide two',
        'Second slide content stays intact as well.',
      ],
      // every flavor of navigation chrome in the fixture must be dropped:
      // buttons (arrow glyphs + Prev/Next), class counter, bare-text counter,
      // keyboard hint, <nav> dots, data-html2pptx-exclude watermark
      absentStrings: ['1 / 2', '2 / 2', 'Prev', 'Next', 'Use arrow keys to navigate', 'viewer-only watermark', '‹', '›', '●'],
      minFilledShapes: 2, // the two content cards
      minPics: 0,
      xmlChecks: [
        // FF00AA marks every chrome element (buttons, counters, progress bars)
        { name: 'no nav chrome fills (slide 1)', slide: 1, regex: 'val="FF00AA"', min: 0, max: 0 },
        { name: 'no nav chrome fills (slide 2)', slide: 2, regex: 'val="FF00AA"', min: 0, max: 0 },
      ],
    },
  },
];

interface CaseOutcome {
  name: string;
  report?: ConversionReport;
  error?: string;
  checks: CheckResult[];
}

async function main(): Promise<void> {
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const outcomes: CaseOutcome[] = [];

  for (const c of CASES) {
    process.stdout.write(`\n=== Converting [${c.name}] ${path.basename(c.input)} ...\n`);
    const outcome: CaseOutcome = { name: c.name, checks: [] };
    try {
      const started = Date.now();
      outcome.report = await runConversion({
        input: c.input,
        output: c.output,
        mode: 'auto',
        slideSelector: c.slideSelector,
        stageSelector: '#stage',
        excludeSelectors: c.excludeSelectors,
      });
      const secs = ((Date.now() - started) / 1000).toFixed(1);
      const o = outcome.report.objects;
      process.stdout.write(
        `    mode=${outcome.report.mode} slides=${outcome.report.slides} ` +
          `objects: text=${o.text} shape=${o.shape} image=${o.image} raster=${o.raster} ` +
          `warnings=${outcome.report.warnings.length} (${secs}s)\n`
      );
      outcome.checks = await validatePptx(c.output, c.expectation);
    } catch (err) {
      outcome.error = (err as Error).message;
    }
    outcomes.push(outcome);
  }

  // ---------- PASS/FAIL table ----------
  process.stdout.write('\n================ HARNESS RESULTS ================\n');
  let anyFail = false;
  for (const o of outcomes) {
    process.stdout.write(`\n[${o.name}]\n`);
    if (o.error) {
      anyFail = true;
      process.stdout.write(`  FAIL  conversion error: ${o.error}\n`);
      continue;
    }
    for (const ch of o.checks) {
      if (!ch.pass) anyFail = true;
      process.stdout.write(`  ${ch.pass ? 'PASS' : 'FAIL'}  ${ch.check.padEnd(32)} ${ch.detail}\n`);
    }
    if (o.report && o.report.warnings.length > 0) {
      process.stdout.write(`  (warnings: ${o.report.warnings.length})\n`);
    }
  }
  process.stdout.write(`\nOVERALL: ${anyFail ? 'FAIL' : 'PASS'}\n`);
  process.exit(anyFail ? 1 : 0);
}

void main().catch((err) => {
  process.stderr.write(`Harness crashed: ${(err as Error).stack ?? String(err)}\n`);
  process.exit(1);
});
