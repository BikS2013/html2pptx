#!/usr/bin/env node
/**
 * html2pptx — generic HTML-presentation -> native editable PPTX converter.
 *
 * CLI:
 *   html2pptx <input.html> [-o out.pptx] [--mode auto|static|stepped]
 *             [--slide-selector <css>] [--stage-selector <css>]
 *             [--max-slides N] [--json]
 *
 * Documented CLI parameter defaults are part of the tool interface (per the
 * refined-request C-1 carve-out): -o <input-basename>.pptx, --mode auto,
 * --slide-selector ".slide", --stage-selector "#stage". Genuinely missing
 * required input (no input argument / file not found) raises an error.
 */
import * as fs from 'node:fs';
import * as path from 'node:path';
import { pathToFileURL } from 'node:url';
import { openBrowser, closeBrowser } from './browser.js';
import { iterateSlides } from './iterate.js';
import { buildPptx } from './convert.js';
import { DEFAULT_SHADOW_CALIBRATION, loadShadowCalibration } from './calibration.js';
import { loadFaceMap } from './face-map.js';
import { WarningCollector } from './warn.js';
import type { ConversionReport, ConvertOptions, IterationMode } from './types.js';

export { buildPptx } from './convert.js';
export * from './types.js';

/** Programmatic entry — used by the CLI and by the validation harness. */
export async function runConversion(options: ConvertOptions): Promise<ConversionReport> {
  const inputAbs = path.resolve(options.input);
  if (!fs.existsSync(inputAbs)) {
    throw new Error(`Input HTML file not found: ${inputAbs}`);
  }
  if (!fs.statSync(inputAbs).isFile()) {
    throw new Error(`Input path is not a file: ${inputAbs}`);
  }

  const shadowCal = loadShadowCalibration(options.shadowCalibrationPath);
  const faceMap = loadFaceMap(options.faceMapPath);
  const warn = new WarningCollector();
  const session = await openBrowser();
  try {
    const fileUrl = pathToFileURL(inputAbs).href;
    const { mode, slides } = await iterateSlides(session.page, fileUrl, options, warn);
    const counts = await buildPptx(slides, inputAbs, options.output, warn, { shadowCal, faceMap });
    return {
      input: inputAbs,
      output: path.resolve(options.output),
      mode,
      slides: slides.length,
      objects: counts,
      warnings: warn.all(),
    };
  } finally {
    await closeBrowser(session);
  }
}

// ---------------------------------------------------------------- CLI ------

interface ParsedArgs {
  options: ConvertOptions;
  json: boolean;
}

function usage(): string {
  return [
    'Usage: html2pptx <input.html> [options]',
    '',
    'Options:',
    '  -o, --output <file>        Output .pptx path (default: <input-basename>.pptx)',
    '  --mode <auto|static|stepped>  Slide iteration mode (default: auto)',
    '  --slide-selector <css>     Slide container selector (default: ".slide")',
    '  --stage-selector <css>     Stage container selector for stepped decks (default: "#stage")',
    '  --max-slides <N>           Limit / declare slide count (required for stepped decks',
    '                             that expose no global "slides" array)',
    `  --shadow-calibration <file.json>  Override shadow spread calibration factors`,
    `                             (blurFactor/distFactor/alphaFactor; defaults ${DEFAULT_SHADOW_CALIBRATION.blurFactor}/${DEFAULT_SHADOW_CALIBRATION.distFactor}/${DEFAULT_SHADOW_CALIBRATION.alphaFactor})`,
    '  --face-map <file.json>     Override the built-in font weight->face map',
    '                             (per-family JSON; each family listed replaces that family\'s built-in table entirely)',
    '  --exclude-selector <css>   Exclude matching elements (and their subtrees) from',
    '                             conversion; repeatable, additive to the built-in',
    '                             navigation-chrome exclusion',
    '  --keep-navigation          Disable the built-in navigation-chrome exclusion',
    '                             (prev/next controls, slide counters, progress bars, ...)',
    '  --json                     Print a machine-readable JSON conversion report',
    '  -h, --help                 Show this help',
    '',
    "Run 'html2pptx --help' for the complete reference (modes, override file",
    'formats, examples, report fields, exit codes).',
  ].join('\n');
}

function fullHelp(): string {
  const cal = DEFAULT_SHADOW_CALIBRATION;
  return [
    'html2pptx — convert an HTML presentation into a native, editable PowerPoint',
    '',
    'The deck is loaded in headless Chromium; every element\'s laid-out geometry',
    'and computed styles are measured and converted to native PPTX objects:',
    'editable text boxes (with the browser\'s exact line breaks frozen in),',
    'shapes (fills, borders, radii, shadows), and positioned images. Gradients',
    'are the only element-level raster fallback; full-slide screenshots are',
    'never produced.',
    '',
    'USAGE',
    '  html2pptx <input.html> [options]',
    '',
    'ARGUMENTS',
    '  <input.html>               Path to the HTML deck. Relative image assets',
    '                             resolve against this file\'s directory.',
    '',
    'OPTIONS',
    '  -o, --output <file>        Output .pptx path.',
    '                             Default: <input-basename>.pptx in the current',
    '                             working directory.',
    '  --mode <auto|static|stepped>',
    '                             Slide iteration mode (default: auto — see',
    '                             ITERATION MODES below).',
    '  --slide-selector <css>     CSS selector matching one slide container per',
    '                             slide (default: ".slide").',
    '  --stage-selector <css>     Container that stepped decks render the current',
    '                             slide into (default: "#stage").',
    '  --max-slides <N>           Limit the number of slides converted. REQUIRED',
    '                             for stepped decks that expose no global "slides"',
    '                             array (the count cannot be probed otherwise).',
    '  --face-map <file.json>     Override the built-in font weight->face map.',
    '                             Optional; when absent the built-in map applies',
    '                             (Aptos, Segoe UI, Roboto, Montserrat, Open Sans,',
    '                             Lato, Poppins, Inter, Helvetica Neue). A listed',
    '                             family REPLACES that family\'s built-in table',
    '                             entirely (case-insensitive; no per-weight merge).',
    '  --shadow-calibration <file.json>',
    '                             Override the CSS box-shadow spread calibration',
    `                             factors (defaults: blurFactor ${cal.blurFactor}, distFactor ${cal.distFactor},`,
    `                             alphaFactor ${cal.alphaFactor}). Applies only to shadows with a`,
    '                             non-zero spread radius.',
    '  --exclude-selector <css>   Exclude every element matching the CSS selector',
    '                             (whole subtree) from conversion. Repeatable;',
    '                             additive to the built-in navigation exclusion.',
    '  --keep-navigation          Disable the built-in navigation-chrome exclusion',
    '                             heuristics (see NAVIGATION CHROME below).',
    '  --json                     Print a machine-readable JSON conversion report',
    '                             to stdout instead of the human summary.',
    '  -h, --help                 Show this help.',
    '',
    'NAVIGATION CHROME',
    '  HTML decks ship interactive chrome that lets a reader move between pages.',
    '  These elements are part of the HTML viewer, not the slide content, so the',
    '  converter excludes them (and their subtrees) by default:',
    '    - <nav> elements and role="navigation" containers',
    '    - elements with navigation class names (nav, controls, pagination, prev,',
    '      next, slide-number, slide-counter, progress, keyboard-hint, ...;',
    '      exact class-token matches only)',
    '    - buttons/links whose entire text is an arrow glyph or prev/next/back',
    '    - anchors pointing at another slide container (href="#...")',
    '    - aria-labels describing slide/page navigation',
    '    - standalone "N / M" slide counters',
    '    - anything carrying the data-html2pptx-exclude attribute (always',
    '      excluded, even with --keep-navigation)',
    '  Every exclusion is listed in the conversion warnings. Use --keep-navigation',
    '  to convert the chrome anyway, and --exclude-selector to drop more.',
    '',
    'ITERATION MODES',
    '  static    All slide containers are present in the DOM at once (matched by',
    '            --slide-selector). Hidden/stacked slides (display:none) are',
    '            forced visible one at a time and measured in place.',
    '  stepped   The page\'s JavaScript renders one slide at a time into the',
    '            --stage-selector container. The page is reloaded per slide with',
    '            ?slide=N (1-indexed). The slide count is taken from a global',
    '            "slides" array (window property or top-level const), or from',
    '            --max-slides when no such array exists.',
    '  auto      (default) Two or more selector matches -> static; a single or no',
    '            match plus a global "slides" array -> stepped; otherwise static.',
    '',
    'OVERRIDE FILE FORMATS',
    '  Both override files are optional: when the flag is absent, built-in',
    '  defaults apply. A flag pointing at a missing or invalid file is an error',
    '  (the tool never falls back silently).',
    '',
    '  --face-map JSON            family -> CSS weight -> { face, bold }:',
    '    { "Montserrat": { "600": { "face": "Montserrat SemiBold", "bold": false },',
    '                      "700": { "face": "Montserrat", "bold": true } } }',
    '    Weights are matched to the nearest defined grade (ties prefer lighter).',
    '    Families not in the map use "<Family> Light" for weights <= 300 and the',
    '    bold flag for weights >= 600.',
    '',
    '  --shadow-calibration JSON  any subset of the three factors (all > 0):',
    '    { "blurFactor": 2.0, "distFactor": 1.0, "alphaFactor": 0.9 }',
    '    Unknown keys are rejected. For a shadow with spread S and blur B:',
    '    effBlur = max(0, B + S); blur\' = blurFactor x effBlur;',
    '    dist\' = distFactor x effBlur; alpha\' = alpha x (effBlur/B) x alphaFactor.',
    '',
    'EXAMPLES',
    '  html2pptx deck.html',
    '      Convert a static deck; writes ./deck.pptx.',
    '  html2pptx deck.html -o out/deck.pptx --slide-selector ".page"',
    '      Custom slide selector and output path.',
    '  html2pptx slideshow.html --mode stepped --max-slides 12',
    '      JS-driven deck without a global "slides" array.',
    '  html2pptx deck.html --face-map brand-faces.json --json > report.json',
    '      Brand-specific font faces plus a machine-readable report.',
    '',
    'REPORT (--json fields)',
    '  input     absolute path of the HTML file',
    '  output    absolute path of the written .pptx',
    '  mode      resolved iteration mode ("static" | "stepped")',
    '  slides    number of slides converted',
    '  objects   { text, shape, image, raster } object counts',
    '  warnings  array of fidelity warnings (also printed to stderr in',
    '            human mode)',
    '',
    'EXIT CODES',
    '  0  conversion succeeded (warnings, if any, are listed on stderr)',
    '  1  invalid arguments, unreadable input/override file, or conversion error',
    '',
    'NOTES',
    '  - Local image assets and data: URIs are embedded; remote http(s) images',
    '    are skipped with a warning.',
    '  - Text boxes carry the browser\'s rendered line breaks and do not re-wrap',
    '    in PowerPoint; if a viewing machine lacks the deck\'s fonts, long lines',
    '    may overflow their box instead of re-wrapping.',
    '  - object-fit: cover crops are exact, assuming object-position 50% 50%.',
    '  - Animations, video/audio, iframes, canvas/WebGL, and inline SVG are not',
    '    converted.',
  ].join('\n');
}

function parseArgs(argv: string[]): ParsedArgs {
  let input: string | undefined;
  let output: string | undefined;
  let mode: IterationMode = 'auto';
  let slideSelector = '.slide';
  let stageSelector = '#stage';
  let maxSlides: number | undefined;
  let shadowCalibrationPath: string | undefined;
  let faceMapPath: string | undefined;
  const excludeSelectors: string[] = [];
  let keepNavigation = false;
  let json = false;

  const next = (i: number, flag: string): string => {
    const v = argv[i + 1];
    if (v === undefined) throw new Error(`Missing value for ${flag}`);
    return v;
  };

  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '-h' || a === '--help') {
      process.stdout.write(fullHelp() + '\n');
      process.exit(0);
    } else if (a === '-o' || a === '--output') {
      output = next(i, a);
      i++;
    } else if (a === '--mode') {
      const v = next(i, a);
      if (v !== 'auto' && v !== 'static' && v !== 'stepped') {
        throw new Error(`Invalid --mode "${v}" (expected auto|static|stepped)`);
      }
      mode = v;
      i++;
    } else if (a === '--slide-selector') {
      slideSelector = next(i, a);
      i++;
    } else if (a === '--stage-selector') {
      stageSelector = next(i, a);
      i++;
    } else if (a === '--max-slides') {
      const v = parseInt(next(i, a), 10);
      if (isNaN(v) || v < 1) throw new Error(`Invalid --max-slides "${argv[i + 1]}"`);
      maxSlides = v;
      i++;
    } else if (a === '--shadow-calibration') {
      shadowCalibrationPath = next(i, a);
      i++;
    } else if (a === '--face-map') {
      faceMapPath = next(i, a);
      i++;
    } else if (a === '--exclude-selector') {
      excludeSelectors.push(next(i, a));
      i++;
    } else if (a === '--keep-navigation') {
      keepNavigation = true;
    } else if (a === '--json') {
      json = true;
    } else if (a.startsWith('-')) {
      throw new Error(`Unknown option: ${a}\n\n${usage()}`);
    } else if (input === undefined) {
      input = a;
    } else {
      throw new Error(`Unexpected extra argument: ${a}`);
    }
  }

  if (input === undefined) {
    throw new Error(`Missing required input HTML file.\n\n${usage()}`);
  }
  if (output === undefined) {
    const base = path.basename(input).replace(/\.[^.]+$/, '');
    output = `${base}.pptx`;
  }

  return {
    options: {
      input,
      output,
      mode,
      slideSelector,
      stageSelector,
      maxSlides,
      shadowCalibrationPath,
      faceMapPath,
      excludeSelectors,
      keepNavigation,
    },
    json,
  };
}

async function main(): Promise<void> {
  let parsed: ParsedArgs;
  try {
    parsed = parseArgs(process.argv.slice(2));
  } catch (err) {
    process.stderr.write(`Error: ${(err as Error).message}\n`);
    process.exit(1);
  }

  try {
    const report = await runConversion(parsed.options);
    if (parsed.json) {
      process.stdout.write(JSON.stringify(report, null, 2) + '\n');
    } else {
      process.stdout.write(
        `Converted ${report.slides} slide(s) [${report.mode} mode] -> ${report.output}\n` +
          `Objects: ${report.objects.text} text, ${report.objects.shape} shapes, ` +
          `${report.objects.image} images, ${report.objects.raster} rasters\n`
      );
      if (report.warnings.length > 0) {
        process.stderr.write(`Warnings (${report.warnings.length}):\n`);
        for (const w of report.warnings) process.stderr.write(`  - ${w}\n`);
      }
    }
  } catch (err) {
    process.stderr.write(`Error: ${(err as Error).message}\n`);
    process.exit(1);
  }
}

if (require.main === module) {
  void main();
}
