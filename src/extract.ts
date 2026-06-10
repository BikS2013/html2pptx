/**
 * In-page DOM extractor. The exported function is serialized by Playwright's
 * page.evaluate() and executed inside Chromium — it MUST be fully
 * self-contained: no closures over module scope, no imports referenced at
 * runtime (only erased type imports).
 */
import type { ExtractArgs, SlideIR } from './types.js';

export function extractSlide(args: ExtractArgs): SlideIR {
  // ---------- helpers (all inline — serialized with the function) ----------
  function parseRgb(css: string): { r: number; g: number; b: number; a: number } | null {
    const m = css.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
    if (!m) return null;
    return {
      r: parseInt(m[1], 10),
      g: parseInt(m[2], 10),
      b: parseInt(m[3], 10),
      a: m[4] !== undefined ? parseFloat(m[4]) : 1,
    };
  }
  function toHex(r: number, g: number, b: number): string {
    return [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  function rgbToHex(css: string): string {
    const c = parseRgb(css);
    return c ? toHex(c.r, c.g, c.b) : '000000';
  }
  function alphaOf(css: string): number {
    const c = parseRgb(css);
    return c ? c.a : 1;
  }
  function alphaToTransparency(a: number): number {
    return Math.round((1 - a) * 100);
  }
  function hasVisibleBg(css: string): boolean {
    const c = parseRgb(css);
    return !!c && c.a > 0;
  }
  function parsePrimaryFont(stack: string): string {
    const first = (stack.split(',')[0] || '').trim().replace(/^["']|["']$/g, '');
    const cssOnly = new Set([
      'serif', 'sans-serif', 'monospace', 'cursive', 'fantasy',
      'system-ui', '-apple-system', 'blinkmacsystemfont', 'ui-sans-serif', 'ui-serif',
    ]);
    return !first || cssOnly.has(first.toLowerCase()) ? 'Arial' : first;
  }
  function applyTextTransform(text: string, transform: string): string {
    if (transform === 'uppercase') return text.toUpperCase();
    if (transform === 'lowercase') return text.toLowerCase();
    if (transform === 'capitalize') return text.replace(/\b\p{L}/gu, (c) => c.toUpperCase());
    return text;
  }
  function cssPathOf(el: Element): string {
    const parts: string[] = [];
    let node: Element | null = el;
    while (node && node !== document.documentElement) {
      const parent: Element | null = node.parentElement;
      if (!parent) break;
      const idx = Array.prototype.indexOf.call(parent.children, node) + 1;
      parts.unshift(`${node.tagName.toLowerCase()}:nth-child(${idx})`);
      node = parent;
    }
    return 'html > ' + parts.join(' > ');
  }
  function isInlineDisplay(cs: CSSStyleDeclaration): boolean {
    return cs.display === 'inline';
  }
  function hasDirectText(el: Element): boolean {
    return Array.prototype.some.call(
      el.childNodes,
      (n: Node) => n.nodeType === Node.TEXT_NODE && (n.textContent || '').trim().length > 0
    );
  }

  interface RawRun {
    text: string;
    fontFamily: string;
    fontSizePx: number;
    bold: boolean;
    weightNum: number;
    italic: boolean;
    color: string;
    transparency: number;
    letterSpacingPx: number;
    breakLine?: boolean;
  }

  /** Collect styled runs from a block element, descending only into inline descendants. */
  function collectRuns(blockEl: Element): RawRun[] {
    const runs: RawRun[] = [];
    function pushText(textNode: Text): void {
      const parent = textNode.parentElement;
      if (!parent) return;
      const cs = window.getComputedStyle(parent);
      let text = (textNode.textContent || '').replace(/\s+/g, ' ');
      if (text.trim().length === 0) {
        // keep a single separating space if runs already exist
        if (runs.length > 0 && text.length > 0 && !runs[runs.length - 1].text.endsWith(' ')) {
          runs[runs.length - 1].text += ' ';
        }
        return;
      }
      text = applyTextTransform(text, cs.textTransform);
      const ls = cs.letterSpacing;
      const weight = parseInt(cs.fontWeight, 10);
      const weightNum = isNaN(weight) ? (cs.fontWeight === 'bold' ? 700 : 400) : weight;
      runs.push({
        text,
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
    function visit(node: Node): void {
      for (const child of Array.prototype.slice.call(node.childNodes) as Node[]) {
        if (child.nodeType === Node.TEXT_NODE) {
          pushText(child as Text);
        } else if (child.nodeType === Node.ELEMENT_NODE) {
          const el = child as Element;
          if (el.tagName === 'BR') {
            if (runs.length > 0) runs[runs.length - 1].breakLine = true;
            continue;
          }
          const cs = window.getComputedStyle(el);
          if (cs.display === 'none' || cs.visibility === 'hidden') continue;
          if (isInlineDisplay(cs)) visit(el); // inline descendants merge into this block
          // non-inline children emit their own IR during the main walk
        }
      }
    }
    visit(blockEl);
    // trim block edges
    if (runs.length > 0) {
      runs[0].text = runs[0].text.replace(/^\s+/, '');
      runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
    }
    return runs.filter((r) => r.text.length > 0 || r.breakLine);
  }

  interface ShadowOut {
    color: string;
    opacity: number;
    blurPx: number;
    offsetPx: number;
    angleDeg: number;
  }

  function parseBoxShadow(boxShadow: string, warnings: string[], tag: string): ShadowOut | null {
    if (!boxShadow || boxShadow === 'none') return null;
    const layers = boxShadow.split(/,(?![^(]*\))/).map((s) => s.trim());
    if (layers.length > 1) {
      warnings.push(`<${tag}>: multiple box-shadow layers — only the first non-inset layer is converted`);
    }
    const layer = layers.find((l) => !l.includes('inset'));
    if (!layer) return null;
    const colorMatch = layer.match(/rgba?\([^)]+\)/);
    const colorStr = colorMatch ? colorMatch[0] : 'rgb(0, 0, 0)';
    const lengths = layer
      .replace(/rgba?\([^)]+\)/g, '')
      .trim()
      .split(/\s+/)
      .map((v) => parseFloat(v))
      .filter((v) => !isNaN(v));
    const dx = lengths[0] ?? 0;
    const dy = lengths[1] ?? 0;
    const blur = lengths[2] ?? 0;
    // spread (lengths[3]) has no PPTX equivalent — ignored
    const angle = ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360;
    return {
      color: rgbToHex(colorStr),
      opacity: alphaOf(colorStr),
      blurPx: Math.max(0, blur),
      offsetPx: Math.hypot(dx, dy),
      angleDeg: angle,
    };
  }

  // ---------- locate the slide container ----------
  const containers = document.querySelectorAll(args.slideSelector);
  const container = containers[args.index] as HTMLElement | undefined;
  if (!container) {
    throw new Error(
      `Slide container not found: selector "${args.slideSelector}" index ${args.index} (matched ${containers.length})`
    );
  }

  const containerRect = container.getBoundingClientRect();
  const scaleX = container.offsetWidth > 0 ? containerRect.width / container.offsetWidth : 1;
  const scaleY = container.offsetHeight > 0 ? containerRect.height / container.offsetHeight : 1;

  function normRect(r: DOMRect): { x: number; y: number; w: number; h: number } {
    return {
      x: (r.left - containerRect.left) / scaleX,
      y: (r.top - containerRect.top) / scaleY,
      w: r.width / scaleX,
      h: r.height / scaleY,
    };
  }

  const warnings: string[] = [];
  const elements: any[] = [];

  // ---------- slide background ----------
  const containerCs = window.getComputedStyle(container);
  const background: any = { needsRaster: false, cssPath: cssPathOf(container) };
  if (hasVisibleBg(containerCs.backgroundColor)) {
    background.fill = {
      color: rgbToHex(containerCs.backgroundColor),
      transparency: alphaToTransparency(alphaOf(containerCs.backgroundColor)),
    };
  }
  const containerBgImage = containerCs.backgroundImage;
  if (containerBgImage && containerBgImage !== 'none') {
    if (containerBgImage.includes('gradient(')) {
      background.needsRaster = true;
      warnings.push('Slide container has a gradient background — rasterized empty container as slide background');
    } else if (containerBgImage.includes('url(')) {
      warnings.push('Slide container background-image url() is not converted in v1 (only solid colors / gradient raster)');
    }
  }

  // ---------- walk descendants in document order ----------
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_ELEMENT);
  let el = walker.nextNode() as Element | null; // skip the container itself

  while (el) {
    const htmlEl = el as HTMLElement;
    const tag = htmlEl.tagName.toLowerCase();
    const cs = window.getComputedStyle(htmlEl);

    // visibility guards
    if (
      cs.display === 'none' ||
      cs.visibility === 'hidden' ||
      parseFloat(cs.opacity) === 0 ||
      htmlEl.getAttribute('aria-hidden') === 'true'
    ) {
      el = walker.nextNode() as Element | null;
      continue;
    }
    const rawRect = htmlEl.getBoundingClientRect();
    if (rawRect.width === 0 && rawRect.height === 0) {
      el = walker.nextNode() as Element | null;
      continue;
    }
    // fully clipped outside the slide container
    if (
      rawRect.right <= containerRect.left || rawRect.left >= containerRect.right ||
      rawRect.bottom <= containerRect.top || rawRect.top >= containerRect.bottom
    ) {
      el = walker.nextNode() as Element | null;
      continue;
    }

    const rect = normRect(rawRect);

    // ---------- IMAGE ----------
    if (tag === 'img') {
      const img = htmlEl as HTMLImageElement;
      // effective rounding: own radius, or rounded overflow-hidden parent
      let radiusPx = parseFloat(cs.borderTopLeftRadius) || 0;
      const parent = htmlEl.parentElement;
      if (radiusPx === 0 && parent) {
        const pcs = window.getComputedStyle(parent);
        if (pcs.overflow === 'hidden') {
          radiusPx = parseFloat(pcs.borderTopLeftRadius) || 0;
        }
      }
      elements.push({
        kind: 'image',
        rect,
        src: img.currentSrc || img.src,
        naturalWidth: img.naturalWidth,
        naturalHeight: img.naturalHeight,
        objectFit: cs.objectFit || 'fill',
        radiusPx,
      });
      el = walker.nextNode() as Element | null;
      continue;
    }

    // ---------- RASTER fallback (gradient / unsupported painting) ----------
    const bgImage = cs.backgroundImage;
    const hasGradient = bgImage !== 'none' && bgImage.includes('gradient(');
    if (hasGradient) {
      warnings.push(`<${tag}> has a gradient background — element-level raster fallback used`);
      elements.push({
        kind: 'raster',
        rect,
        cssPath: cssPathOf(htmlEl),
        reason: 'gradient background',
      });
      // text descendants are still extracted natively below (raster hides children)
    }

    // ---------- background-image: url(...) on a non-img element ----------
    if (!hasGradient && bgImage !== 'none' && bgImage.includes('url(')) {
      const m = bgImage.match(/url\(["']?([^"')]+)["']?\)/);
      if (m) {
        const size = cs.backgroundSize;
        elements.push({
          kind: 'image',
          rect,
          src: m[1],
          naturalWidth: 0,
          naturalHeight: 0,
          objectFit: size === 'cover' ? 'cover' : size === 'contain' ? 'contain' : 'fill',
          radiusPx: parseFloat(cs.borderTopLeftRadius) || 0,
        });
      }
    }

    // ---------- SHAPE ----------
    if (!hasGradient) {
      const bgVisible = hasVisibleBg(cs.backgroundColor);
      const sides = ['Top', 'Right', 'Bottom', 'Left'] as const;
      const borders = sides.map((s) => ({
        side: s,
        width: parseFloat((cs as any)[`border${s}Width`]) || 0,
        style: (cs as any)[`border${s}Style`] as string,
        color: rgbToHex((cs as any)[`border${s}Color`] as string),
        alpha: alphaOf((cs as any)[`border${s}Color`] as string),
      }));
      const visibleBorders = borders.filter((b) => b.width > 0 && b.style !== 'none' && b.alpha > 0);
      const uniformBorder =
        visibleBorders.length === 4 &&
        visibleBorders.every(
          (b) =>
            b.width === visibleBorders[0].width &&
            b.color === visibleBorders[0].color &&
            b.style === visibleBorders[0].style
        );
      const shadow = parseBoxShadow(cs.boxShadow, warnings, tag);

      if (bgVisible || visibleBorders.length > 0 || shadow) {
        // radius: longhands averaged; clamp at min(w,h)/2
        const radii = [
          parseFloat(cs.borderTopLeftRadius) || 0,
          parseFloat(cs.borderTopRightRadius) || 0,
          parseFloat(cs.borderBottomRightRadius) || 0,
          parseFloat(cs.borderBottomLeftRadius) || 0,
        ];
        const isUniformRadius = radii.every((r) => r === radii[0]);
        let radiusPx = radii.reduce((a, b) => a + b, 0) / 4;
        radiusPx = Math.min(radiusPx, Math.min(rect.w, rect.h) / 2);
        if (!isUniformRadius) {
          warnings.push(`<${tag}>: asymmetric border-radius approximated with uniform average ${radiusPx.toFixed(1)}px`);
        }
        const isCircle =
          radiusPx >= Math.min(rect.w, rect.h) / 2 - 0.5 &&
          Math.abs(rect.w - rect.h) <= 0.1 * Math.max(rect.w, rect.h);

        const mainShape: any = { kind: 'shape', rect, radiusPx, isCircle };
        if (bgVisible) {
          mainShape.fill = {
            color: rgbToHex(cs.backgroundColor),
            transparency: alphaToTransparency(alphaOf(cs.backgroundColor)),
          };
        }
        if (shadow) mainShape.shadow = shadow;
        if (uniformBorder) {
          mainShape.line = {
            widthPx: visibleBorders[0].width,
            color: visibleBorders[0].color,
            transparency: alphaToTransparency(visibleBorders[0].alpha),
            style: visibleBorders[0].style,
          };
        }
        // emit the main shape only when it paints something itself
        if (bgVisible || shadow || uniformBorder) {
          elements.push(mainShape);
        }
        // non-uniform borders: one thin accent rect per bordered side
        if (visibleBorders.length > 0 && !uniformBorder) {
          warnings.push(
            `<${tag}>: non-uniform border (${visibleBorders.map((b) => b.side.toLowerCase()).join(', ')}) converted to accent rectangle(s)`
          );
          for (const b of visibleBorders) {
            let r: { x: number; y: number; w: number; h: number };
            if (b.side === 'Top') r = { x: rect.x, y: rect.y, w: rect.w, h: b.width };
            else if (b.side === 'Bottom') r = { x: rect.x, y: rect.y + rect.h - b.width, w: rect.w, h: b.width };
            else if (b.side === 'Left') r = { x: rect.x, y: rect.y, w: b.width, h: rect.h };
            else r = { x: rect.x + rect.w - b.width, y: rect.y, w: b.width, h: rect.h };
            elements.push({
              kind: 'shape',
              rect: r,
              radiusPx: 0,
              isCircle: false,
              fill: { color: b.color, transparency: alphaToTransparency(b.alpha) },
            });
          }
        }
      }
    }

    // ---------- TEXT ----------
    const consumedByParent =
      isInlineDisplay(cs) &&
      htmlEl.parentElement !== null &&
      htmlEl.parentElement !== container &&
      hasDirectText(htmlEl.parentElement);

    if (hasDirectText(htmlEl) && !consumedByParent) {
      const runs = collectRuns(htmlEl);
      if (runs.length > 0) {
        const isLi = cs.display === 'list-item' || tag === 'li';
        let bulletType: 'bullet' | 'number' | undefined;
        let indentLevel: number | undefined;
        if (isLi) {
          const listParent = htmlEl.closest('ol, ul');
          bulletType = listParent && listParent.tagName === 'OL' ? 'number' : 'bullet';
          let depth = 0;
          let p: Element | null = htmlEl.parentElement;
          while (p && p !== container) {
            if (p.tagName === 'UL' || p.tagName === 'OL') depth++;
            p = p.parentElement;
          }
          indentLevel = Math.max(0, depth - 1);
        }
        // alignment
        let align: string = cs.textAlign;
        if (align === 'start') align = 'left';
        else if (align === 'end') align = 'right';
        if (!['left', 'center', 'right', 'justify'].includes(align)) align = 'left';
        let valign: 'top' | 'middle' | 'bottom' = 'top';
        if (cs.display === 'flex' || cs.display === 'inline-flex') {
          if (cs.alignItems === 'center') valign = 'middle';
          if (cs.justifyContent === 'center') align = 'center';
        }
        const lh = cs.lineHeight;
        elements.push({
          kind: 'text',
          rect,
          runs,
          align,
          valign,
          lineHeightPx: lh === 'normal' ? null : parseFloat(lh),
          paddingPx: [
            parseFloat(cs.paddingTop) || 0,
            parseFloat(cs.paddingRight) || 0,
            parseFloat(cs.paddingBottom) || 0,
            parseFloat(cs.paddingLeft) || 0,
          ],
          bullet: !!isLi,
          bulletType,
          indentLevel,
        });
      }
    }

    el = walker.nextNode() as Element | null;
  }

  return {
    widthPx: container.offsetWidth,
    heightPx: container.offsetHeight,
    background,
    elements,
    warnings,
  } as SlideIR;
}
