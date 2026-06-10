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
      minFilledShapes: 30, // cards, kpis, callouts, accent rules, progress bars...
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
