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
  // structural invariant: the name must lie inside the matched block — if the
  // first close after `start` precedes the name match, the match spans
  // unrelated elements (serialization drift) and we must warn, not splice.
  const firstClose = xml.indexOf(`</${tag}>`, start);
  if (firstClose !== -1 && firstClose < nameIdx) return null;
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
  // floored so a clamped radius stays an integer EMU coordinate (strict
  // OOXML validators reject fractional ST_AdjCoordinate values); note the
  // clamp is stricter than CSS, which only scales radii when ADJACENT sums
  // overflow an edge — a lone radius > min(w,h)/2 renders slightly smaller
  const maxR = Math.floor(Math.min(cx, cy) / 2);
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
        if (t.l + t.r >= 1 || t.t + t.b >= 1) {
          warn.addForSlide(slideNo, `post-OOXML patch: "${t.name}" crop covers the whole image — src-rect skipped`);
          continue;
        }
        const th = (v: number): string => String(Math.min(100000, Math.max(0, Math.round(v * 100000))));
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
