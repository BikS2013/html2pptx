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

  const warn = new WarningCollector();
  const session = await openBrowser();
  try {
    const fileUrl = pathToFileURL(inputAbs).href;
    const { mode, slides } = await iterateSlides(session.page, fileUrl, options, warn);
    const counts = await buildPptx(slides, inputAbs, options.output, warn);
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
    '  --json                     Print a machine-readable JSON conversion report',
    '  -h, --help                 Show this help',
  ].join('\n');
}

function parseArgs(argv: string[]): ParsedArgs {
  let input: string | undefined;
  let output: string | undefined;
  let mode: IterationMode = 'auto';
  let slideSelector = '.slide';
  let stageSelector = '#stage';
  let maxSlides: number | undefined;
  let json = false;

  const next = (i: number, flag: string): string => {
    const v = argv[i + 1];
    if (v === undefined) throw new Error(`Missing value for ${flag}`);
    return v;
  };

  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '-h' || a === '--help') {
      process.stdout.write(usage() + '\n');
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
    options: { input, output, mode, slideSelector, stageSelector, maxSlides },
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
