/**
 * PPTX structural validator — opens a generated .pptx with jszip and asserts:
 *   - expected slide count (ppt/slides/slideN.xml entries)
 *   - native, non-empty <a:t> text on every slide
 *   - native filled shapes (<p:sp> with a solid fill) and <p:pic> picture objects
 *   - key source strings present as text (not pixels)
 *   - ANTI-SCREENSHOT: no <p:pic> covering >= 95% of the page area
 *   - geometry sanity: all xfrm offsets/extents within page bounds (2% tolerance)
 */
import * as fs from 'node:fs';
import JSZip from 'jszip';

export interface XmlCheck {
  /** check label printed in the harness table */
  name: string;
  /** 1-based slide number whose XML is tested */
  slide: number;
  /** regex source tested against the slide XML (global) */
  regex: string;
  /** minimum number of matches required */
  min: number;
  /** maximum number of matches allowed (default: unlimited) */
  max?: number;
}

export interface Expectation {
  name: string;
  slideCount: number;
  /** strings that must appear as native text somewhere in the deck */
  keyStrings: string[];
  /** strings that must NOT appear as native text anywhere in the deck (excluded chrome) */
  absentStrings?: string[];
  /** minimum number of <p:sp> with solid fill across the deck */
  minFilledShapes: number;
  /** minimum number of <p:pic> across the deck */
  minPics: number;
  /** per-slide regex assertions for feature-level OOXML checks */
  xmlChecks?: XmlCheck[];
}

export interface CheckResult {
  check: string;
  pass: boolean;
  detail: string;
}

interface Xfrm {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

function parseXfrms(xml: string): Xfrm[] {
  const out: Xfrm[] = [];
  const re = /<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*\/>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    out.push({ x: parseInt(m[1], 10), y: parseInt(m[2], 10), cx: parseInt(m[3], 10), cy: parseInt(m[4], 10) });
  }
  return out;
}

function decodeXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&amp;/g, '&');
}

export async function validatePptx(pptxPath: string, exp: Expectation): Promise<CheckResult[]> {
  const results: CheckResult[] = [];
  const push = (check: string, pass: boolean, detail: string): void => {
    results.push({ check, pass, detail });
  };

  if (!fs.existsSync(pptxPath)) {
    push('file exists', false, `missing: ${pptxPath}`);
    return results;
  }

  const zip = await JSZip.loadAsync(fs.readFileSync(pptxPath));

  // page size
  const presXmlFile = zip.file('ppt/presentation.xml');
  if (!presXmlFile) {
    push('valid pptx structure', false, 'ppt/presentation.xml missing');
    return results;
  }
  const presXml = await presXmlFile.async('string');
  const sldSz = presXml.match(/<p:sldSz cx="(\d+)" cy="(\d+)"/);
  if (!sldSz) {
    push('valid pptx structure', false, 'no <p:sldSz> in presentation.xml');
    return results;
  }
  const pageCx = parseInt(sldSz[1], 10);
  const pageCy = parseInt(sldSz[2], 10);
  push('valid pptx structure', true, `page ${pageCx}x${pageCy} EMU`);

  // collect slide XMLs in numeric order
  const slideNames = Object.keys(zip.files)
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    .sort((a, b) => parseInt(a.match(/(\d+)/)![1], 10) - parseInt(b.match(/(\d+)/)![1], 10));

  push(
    'slide count',
    slideNames.length === exp.slideCount,
    `expected ${exp.slideCount}, found ${slideNames.length}`
  );

  const slideXmls: string[] = [];
  for (const n of slideNames) {
    slideXmls.push(await zip.file(n)!.async('string'));
  }

  // native text on every slide
  const slidesWithoutText: number[] = [];
  for (let i = 0; i < slideXmls.length; i++) {
    const texts = [...slideXmls[i].matchAll(/<a:t>([^<]*)<\/a:t>/g)]
      .map((m) => decodeXmlEntities(m[1]).trim())
      .filter((t) => t.length > 0);
    if (texts.length === 0) slidesWithoutText.push(i + 1);
  }
  push(
    'native text on every slide',
    slidesWithoutText.length === 0,
    slidesWithoutText.length === 0 ? 'all slides have non-empty <a:t>' : `missing on slide(s): ${slidesWithoutText.join(', ')}`
  );

  // key strings present as native text (whitespace-insensitive: frozen lines
  // split sentences into per-line runs, so compare with all spaces stripped)
  const allTextCompact = slideXmls
    .map((xml) =>
      [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => decodeXmlEntities(m[1])).join(' ')
    )
    .join('\u0000') // NUL sentinel: keeps key strings from matching across slide boundaries
    .replace(/\s+/g, '');
  const missingStrings = exp.keyStrings.filter((s) => !allTextCompact.includes(s.replace(/\s+/g, '')));
  push(
    'key source strings as text',
    missingStrings.length === 0,
    missingStrings.length === 0 ? `${exp.keyStrings.length} key string(s) found` : `missing: ${missingStrings.map((s) => `"${s}"`).join(', ')}`
  );

  // excluded chrome must NOT survive as native text
  if (exp.absentStrings && exp.absentStrings.length > 0) {
    const leaked = exp.absentStrings.filter((s) => allTextCompact.includes(s.replace(/\s+/g, '')));
    push(
      'excluded strings absent',
      leaked.length === 0,
      leaked.length === 0
        ? `${exp.absentStrings.length} excluded string(s) confirmed absent`
        : `leaked into deck: ${leaked.map((s) => `"${s}"`).join(', ')}`
    );
  }

  // filled native shapes: <p:sp> blocks whose spPr carries a solid fill
  let filledShapes = 0;
  let picCount = 0;
  for (const xml of slideXmls) {
    const spBlocks = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g) ?? [];
    for (const sp of spBlocks) {
      const spPr = sp.match(/<p:spPr>[\s\S]*?<\/p:spPr>/)?.[0] ?? '';
      if (spPr.includes('<a:solidFill>')) filledShapes++;
    }
    picCount += (xml.match(/<p:pic>/g) ?? []).length;
  }
  push('native filled shapes', filledShapes >= exp.minFilledShapes, `expected >= ${exp.minFilledShapes}, found ${filledShapes}`);
  push('native picture objects', picCount >= exp.minPics, `expected >= ${exp.minPics}, found ${picCount}`);

  // ANTI-SCREENSHOT: no picture covering >= 95% of page area
  const pageArea = pageCx * pageCy;
  const offenders: string[] = [];
  for (let i = 0; i < slideXmls.length; i++) {
    const picBlocks = slideXmls[i].match(/<p:pic>[\s\S]*?<\/p:pic>/g) ?? [];
    for (const pic of picBlocks) {
      for (const f of parseXfrms(pic)) {
        const area = f.cx * f.cy;
        if (area >= 0.95 * pageArea) {
          offenders.push(`slide ${i + 1} (${Math.round((area / pageArea) * 100)}% of page)`);
        }
      }
    }
  }
  push(
    'no full-slide screenshot',
    offenders.length === 0,
    offenders.length === 0 ? 'no picture covers >= 95% of page area' : offenders.join('; ')
  );

  // geometry sanity: all xfrm boxes within page bounds (2% overshoot allowed)
  const tolX = 0.02 * pageCx;
  const tolY = 0.02 * pageCy;
  const geomOffenders: string[] = [];
  for (let i = 0; i < slideXmls.length; i++) {
    for (const f of parseXfrms(slideXmls[i])) {
      if (f.x < -tolX || f.y < -tolY || f.x + f.cx > pageCx + tolX || f.y + f.cy > pageCy + tolY) {
        geomOffenders.push(`slide ${i + 1}: off(${f.x},${f.y}) ext(${f.cx},${f.cy})`);
      }
    }
  }
  push(
    'geometry within page bounds',
    geomOffenders.length === 0,
    geomOffenders.length === 0 ? 'all xfrm boxes inside page (2% tolerance)' : geomOffenders.slice(0, 5).join('; ') + (geomOffenders.length > 5 ? ` (+${geomOffenders.length - 5} more)` : '')
  );

  // feature-level OOXML assertions
  for (const xc of exp.xmlChecks ?? []) {
    const xml = slideXmls[xc.slide - 1] ?? '';
    const count = (xml.match(new RegExp(xc.regex, 'g')) ?? []).length;
    const pass = count >= xc.min && (xc.max === undefined || count <= xc.max);
    const bound = xc.max === undefined ? `>= ${xc.min}` : `${xc.min}..${xc.max}`;
    push(xc.name, pass, `regex /${xc.regex}/ matched ${count} time(s) on slide ${xc.slide}, expected ${bound}`);
  }

  return results;
}
