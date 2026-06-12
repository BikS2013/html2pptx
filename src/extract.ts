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
    const firstLower = first.toLowerCase();
    // a generic mono keyword first means "any fixed-width font" — name the
    // PPTX-safe one so spacing survives on machines without exotic mono fonts
    if (firstLower === 'monospace' || firstLower === 'ui-monospace') return 'Courier New';
    const cssOnly = new Set([
      'serif', 'sans-serif', 'cursive', 'fantasy',
      'system-ui', '-apple-system', 'blinkmacsystemfont', 'ui-sans-serif', 'ui-serif',
    ]);
    return !first || cssOnly.has(firstLower) ? 'Arial' : first;
  }
  /** families known to be fixed-width (code snippets) even without the generic keyword */
  const MONO_FAMILIES = new Set([
    'monospace', 'ui-monospace', 'courier', 'courier new', 'consolas', 'menlo', 'monaco',
    'sf mono', 'sfmono-regular', 'cascadia code', 'cascadia mono', 'fira code', 'fira mono',
    'jetbrains mono', 'source code pro', 'ibm plex mono', 'roboto mono', 'ubuntu mono',
    'dejavu sans mono', 'liberation mono', 'lucida console', 'andale mono', 'inconsolata',
    'hack', 'space mono', 'pt mono', 'noto sans mono', 'droid sans mono',
  ]);
  function isMonospaceStack(stack: string): boolean {
    const families = stack.split(',').map((f) => f.trim().replace(/^["']|["']$/g, '').toLowerCase());
    if (families.length === 0) return false;
    // generic keyword anywhere marks the whole stack as code/mono intent
    if (families.indexOf('monospace') !== -1 || families.indexOf('ui-monospace') !== -1) return true;
    return MONO_FAMILIES.has(families[0]);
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

  // ---------- navigation-chrome / explicit exclusion ----------
  // HTML decks carry interactive chrome (prev/next buttons, slide counters,
  // progress bars, keyboard hints, dot navigation) that must never become
  // PPTX objects. Heuristics are conservative (exact class-token matches,
  // whole-text patterns); every exclusion is reported in the slide warnings
  // and the built-in set can be disabled with --keep-navigation.
  const NAV_CLASS_TOKENS = [
    'nav', 'navigation', 'navbar', 'nav-bar', 'nav-btn', 'nav-button', 'nav-buttons',
    'nav-arrow', 'nav-arrows', 'nav-controls', 'nav-control', 'nav-dots', 'nav-dot', 'nav-hint',
    'slide-nav', 'slide-navigation', 'slide-controls', 'slide-control', 'slide-number',
    'slide-counter', 'slide-indicator', 'slide-indicators', 'slide-dots', 'slide-progress',
    'page-number', 'page-counter', 'page-indicator', 'pagination', 'pager',
    'prev', 'next', 'prev-btn', 'next-btn', 'prev-button', 'next-button',
    'prev-slide', 'next-slide', 'prev-arrow', 'next-arrow',
    'progress', 'progress-bar', 'progressbar', 'progress-indicator',
    'controls', 'keyboard-hint', 'kbd-hint', 'key-hint', 'dot-nav', 'dots-nav',
  ];
  /** standalone slide counter ("3 / 12", "03 of 20") — 3-digit cap keeps year pairs out */
  const COUNTER_RE = /^\d{1,3}\s*(?:\/|of)\s*\d{1,3}$/i;
  const ARROW_TEXT_RE = /^[‹›«»←→⟨⟩<>＜＞◀▶◄►❮❯•●○\s]{1,5}$/u;
  const NAV_WORD_RE = /^(?:prev(?:ious)?|next|back|forward|skip)$/i;

  function excludeReason(el: Element): string | null {
    for (const sel of args.excludeSelectors) {
      let hit = false;
      try {
        hit = el.matches(sel);
      } catch {
        throw new Error(`Invalid --exclude-selector: "${sel}" is not a valid CSS selector`);
      }
      if (hit) return `--exclude-selector "${sel}"`;
    }
    if (el.hasAttribute('data-html2pptx-exclude')) return 'data-html2pptx-exclude attribute';
    if (!args.excludeNavigation) return null;
    const tag = el.tagName.toLowerCase();
    if (tag === 'nav') return 'nav element';
    if (el.getAttribute('role') === 'navigation') return 'role="navigation"';
    for (const cls of Array.prototype.slice.call(el.classList) as string[]) {
      if (NAV_CLASS_TOKENS.indexOf(cls.toLowerCase()) !== -1) return `navigation class "${cls}"`;
    }
    const aria = el.getAttribute('aria-label') || '';
    if (/\b(?:prev(?:ious)?|next|navigat)/i.test(aria) && /\b(?:slide|page|deck|navigat)/i.test(aria)) {
      return `aria-label "${aria}"`;
    }
    if (tag === 'a') {
      const href = el.getAttribute('href') || '';
      if (href.startsWith('#') && href.length > 1) {
        try {
          const target = document.querySelector(href);
          if (target && target.matches(args.slideSelector)) return `anchor to slide "${href}"`;
        } catch {
          /* invalid fragment selector — not a slide link */
        }
      }
    }
    const interactive = tag === 'button' || tag === 'a' || el.getAttribute('role') === 'button';
    const ownText = (el.textContent || '').trim();
    if (interactive && ownText.length > 0 && (ARROW_TEXT_RE.test(ownText) || NAV_WORD_RE.test(ownText))) {
      return `navigation control text "${ownText}"`;
    }
    if (el.children.length === 0 && COUNTER_RE.test(ownText)) {
      return `slide counter text "${ownText}"`;
    }
    return null;
  }

  /** short descriptor for the exclusion warning */
  function describeEl(el: Element): string {
    const id = el.id ? `#${el.id}` : '';
    const cls = el.classList.length > 0 ? '.' + Array.prototype.join.call(el.classList, '.') : '';
    return `<${el.tagName.toLowerCase()}${id}${cls}>`;
  }
  const excludedNotes: string[] = [];
  function noteExclusion(el: Element, reason: string): void {
    const note = `${describeEl(el)} (${reason})`;
    if (excludedNotes.indexOf(note) === -1) excludedNotes.push(note);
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
    monospace?: boolean;
    /** internal: run came from white-space:pre* content — exempt from edge trimming */
    keepWs?: boolean;
  }

  /** Collect styled runs from a block element, descending only into inline descendants. */
  function collectRuns(blockEl: Element): RawRun[] {
    const runs: RawRun[] = [];
    function pushText(textNode: Text): void {
      const parent = textNode.parentElement;
      if (!parent) return;
      const cs = window.getComputedStyle(parent);
      const ws = cs.whiteSpace;
      const preserve = ws === 'pre' || ws === 'pre-wrap' || ws === 'break-spaces';
      const raw = textNode.textContent || '';
      const ls = cs.letterSpacing;
      const weight = parseInt(cs.fontWeight, 10);
      const weightNum = isNaN(weight) ? (cs.fontWeight === 'bold' ? 700 : 400) : weight;
      const style = {
        fontFamily: parsePrimaryFont(cs.fontFamily),
        fontSizePx: parseFloat(cs.fontSize),
        bold: weightNum >= 600,
        weightNum,
        italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
        color: rgbToHex(cs.color),
        transparency: alphaToTransparency(alphaOf(cs.color)),
        letterSpacingPx: ls === 'normal' ? 0 : parseFloat(ls) || 0,
        monospace: isMonospaceStack(cs.fontFamily),
      };
      if (preserve) {
        // pre-formatted content: spaces and newlines ARE the layout — keep
        // spaces verbatim, expand tabs, and turn newlines into hard breaks
        const tabSize = parseInt(cs.tabSize, 10) || 8;
        const segments = raw.replace(/\t/g, ' '.repeat(tabSize)).split('\n');
        segments.forEach((seg, i) => {
          if (seg.length > 0) {
            runs.push({ text: applyTextTransform(seg, cs.textTransform), ...style, keepWs: true });
          }
          if (i < segments.length - 1 && runs.length > 0) {
            runs[runs.length - 1].breakLine = true;
          }
        });
        return;
      }
      let text = raw.replace(/\s+/g, ' ');
      if (text.trim().length === 0) {
        // keep a single separating space if runs already exist
        if (runs.length > 0 && text.length > 0 && !runs[runs.length - 1].text.endsWith(' ')) {
          runs[runs.length - 1].text += ' ';
        }
        return;
      }
      text = applyTextTransform(text, cs.textTransform);
      runs.push({ text, ...style });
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
          const exclInline = excludeReason(el);
          if (exclInline) {
            noteExclusion(el, exclInline);
            continue;
          }
          if (isInlineDisplay(cs)) visit(el); // inline descendants merge into this block
          // non-inline children emit their own IR during the main walk
        }
      }
    }
    visit(blockEl);
    // trim block edges (pre-formatted runs keep their whitespace verbatim)
    if (runs.length > 0) {
      if (!runs[0].keepWs) runs[0].text = runs[0].text.replace(/^\s+/, '');
      const last = runs[runs.length - 1];
      if (!last.keepWs) last.text = last.text.replace(/\s+$/, '');
    }
    for (const r of runs) delete r.keepWs; // internal flag — not part of the IR
    return runs.filter((r) => r.text.length > 0 || r.breakLine);
  }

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
    monospace: boolean;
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
              monospace: isMonospaceStack(cs.fontFamily),
            });
          }
        } else if (child.nodeType === Node.ELEMENT_NODE) {
          const el = child as Element;
          const ecs = window.getComputedStyle(el);
          if (ecs.display === 'none' || ecs.visibility === 'hidden') continue;
          const exclInline = excludeReason(el);
          if (exclInline) {
            noteExclusion(el, exclInline);
            continue;
          }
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
      a.letterSpacingPx === b.letterSpacingPx &&
      a.monospace === b.monospace
    );
  }

  /**
   * Freeze the browser's rendered lines: group word rects into lines by
   * vertical mid-point, emit one run per styled segment, and force a break
   * on each line's last run so PowerPoint cannot re-wrap. Returns null when
   * nothing was measurable (caller falls back to collectRuns + wrap).
   */
  function collectFrozenRuns(blockEl: Element): RawRun[] | null {
    // RTL scripts lay words out right-to-left; the left-sort below would
    // reverse their logical order — route them to the wrapping fallback.
    const blockCs = window.getComputedStyle(blockEl);
    if (blockCs.direction === 'rtl') return null;
    const words = collectWords(blockEl);
    if (words.length === 0) return null;
    const lines: { words: WordMeasure[]; top: number; bottom: number; seedH: number }[] = [];
    for (const w of words) {
      const mid = w.top + w.height / 2;
      let line = lines.find((l) => mid >= l.top && mid <= l.bottom);
      if (!line) {
        line = { words: [], top: w.top, bottom: w.top + w.height, seedH: w.height };
        lines.push(line);
      } else {
        // grow the band, but never beyond the seeding word's height — an
        // unbounded band could swallow the next visual line and interleave it
        line.top = Math.max(Math.min(line.top, w.top), line.bottom - Math.max(line.seedH, w.height));
        line.bottom = Math.min(Math.max(line.bottom, w.top + w.height), line.top + Math.max(line.seedH, w.height));
      }
      line.words.push(w);
    }
    lines.sort((a, b) => a.top - b.top);
    // Fixed-width text encodes its layout in the spacing itself (indentation,
    // column alignment, blank lines). For monospace words the exact space
    // count is reconstructed from measured gaps (gap / glyph advance) instead
    // of collapsing every gap to a single space; leading indentation is kept
    // and blank lines (which render no word rects) are re-inserted.
    const allMono = words.every((w) => w.monospace);
    const blockRect = blockEl.getBoundingClientRect();
    const contentLeft =
      blockRect.left + (parseFloat(blockCs.paddingLeft) || 0) + (parseFloat(blockCs.borderLeftWidth) || 0);
    const leftAligned = ['left', 'start', 'justify'].indexOf(blockCs.textAlign) !== -1;
    const declaredStep = parseFloat(blockCs.lineHeight);
    const charWidthOf = (w: WordMeasure): number =>
      w.text.length > 0 ? w.width / w.text.length : w.fontSizePx * 0.6;
    const spacesFor = (gapPx: number, w: WordMeasure): string => {
      const n = Math.round(gapPx / charWidthOf(w));
      return n > 0 ? ' '.repeat(Math.min(n, 200)) : '';
    };
    const runs: RawRun[] = [];
    lines.forEach((line, li) => {
      line.words.sort((a, b) => a.left - b.left);
      // blank code lines: vertical gap of >= 2 line steps means lines with no
      // measurable words sit between this line and the previous one
      if (allMono && li > 0 && runs.length > 0) {
        const stepPx = !isNaN(declaredStep) && declaredStep > 0 ? declaredStep : line.seedH;
        const missing = Math.min(8, Math.round((line.top - lines[li - 1].top) / stepPx) - 1);
        const tpl = line.words[0];
        for (let k = 0; k < missing; k++) {
          runs.push({
            text: '',
            fontFamily: tpl.fontFamily,
            fontSizePx: tpl.fontSizePx,
            bold: tpl.bold,
            weightNum: tpl.weightNum,
            italic: tpl.italic,
            color: tpl.color,
            transparency: tpl.transparency,
            letterSpacingPx: tpl.letterSpacingPx,
            monospace: tpl.monospace,
            breakLine: true,
          });
        }
      }
      // leading indentation (mono + left-aligned only: centered text would
      // be shifted twice — once by the spaces, once by the alignment)
      let lead = '';
      const firstWord = line.words[0];
      if (firstWord && firstWord.monospace && leftAligned) {
        lead = spacesFor(firstWord.left - contentLeft, firstWord);
      }
      let prev: WordMeasure | undefined;
      let current: RawRun | undefined;
      for (const w of line.words) {
        // adjacent fragments with no horizontal gap (e.g. <em>tech</em>nology)
        // join without an injected space
        const gap = prev ? w.left - (prev.left + prev.width) : 0;
        let sep = '';
        if (prev) {
          if (prev.monospace && w.monospace) {
            sep = spacesFor(gap, w); // exact space count from the glyph advance
          } else if (gap >= 0.12 * w.fontSizePx) {
            sep = ' ';
          }
        }
        if (current && prev && sameRunStyle(prev, w)) {
          current.text += sep + w.text;
        } else {
          current = {
            text: (current ? sep : lead) + w.text,
            fontFamily: w.fontFamily,
            fontSizePx: w.fontSizePx,
            bold: w.bold,
            weightNum: w.weightNum,
            italic: w.italic,
            color: w.color,
            transparency: w.transparency,
            letterSpacingPx: w.letterSpacingPx,
            monospace: w.monospace,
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

  interface ShadowOut {
    color: string;
    opacity: number;
    blurPx: number;
    offsetPx: number;
    angleDeg: number;
    spreadPx: number;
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
    const spread = lengths[3] ?? 0; // folded into blur/dist/alpha by the converter
    const angle = ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360;
    return {
      color: rgbToHex(colorStr),
      opacity: alphaOf(colorStr),
      blurPx: Math.max(0, blur),
      offsetPx: Math.hypot(dx, dy),
      angleDeg: angle,
      spreadPx: spread,
    };
  }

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

  /**
   * Renderable text of a pseudo-element's computed `content`, or null.
   * Only plain quoted strings qualify (optionally with `/ "alt"` alternative
   * text, which is dropped); url()/counter()/attr() lists and whitespace-only
   * or transparent-color content yield null.
   */
  function pseudoContentText(pcs: CSSStyleDeclaration): string | null {
    const c = pcs.content;
    if (!c || c === 'none' || c === 'normal') return null;
    const m =
      c.match(/^"((?:[^"\\]|\\[\s\S])*)"(?:\s*\/\s*"(?:[^"\\]|\\[\s\S])*")?$/) ||
      c.match(/^'((?:[^'\\]|\\[\s\S])*)'(?:\s*\/\s*'(?:[^'\\]|\\[\s\S])*')?$/);
    if (!m) return null;
    const text = m[1].replace(/\\([\s\S])/g, '$1');
    if (text.trim().length === 0) return null;
    if (alphaOf(pcs.color) === 0) return null;
    return text;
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

  /** advance past the current node WITHOUT visiting its descendants */
  function nextSkippingSubtree(): Element | null {
    let n = walker.nextSibling() as Element | null;
    while (n === null) {
      if (walker.parentNode() === null) return null;
      n = walker.nextSibling() as Element | null;
    }
    return n;
  }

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

    // navigation chrome / explicit exclusions: drop the whole subtree
    const excl = excludeReason(htmlEl);
    if (excl) {
      noteExclusion(htmlEl, excl);
      el = nextSkippingSubtree();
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
      // exact CSS cover crop: scale = max(boxW/natW, boxH/natH), centered
      // (object-position 50% 50% assumed — custom positions keep center crop)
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
        const isCircle =
          radiusPx >= Math.min(rect.w, rect.h) / 2 - 0.5 &&
          Math.abs(rect.w - rect.h) <= 0.1 * Math.max(rect.w, rect.h);

        const mainShape: any = { kind: 'shape', rect, radiusPx, isCircle };
        if (!isUniformRadius) {
          const clamp = Math.min(rect.w, rect.h) / 2;
          // converted per-corner by the post-OOXML pass (custom geometry)
          mainShape.radiiPx = radii.map((r) => Math.min(r, clamp));
        }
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

    // ---------- visible ::before / ::after pseudo-elements ----------
    // Emitted after the host's own shape, before its text and descendants.
    // z-index on the pseudo is ignored: ordering is host-bg -> pseudo -> text.
    for (const which of ['::before', '::after'] as const) {
      const pcs = window.getComputedStyle(htmlEl, which);
      if (!pcs || pcs.content === 'none' || pcs.content === '') continue;
      if (pcs.display === 'none' || parseFloat(pcs.opacity) === 0) continue;
      const pseudoBgOk = hasVisibleBg(pcs.backgroundColor);
      const pseudoGradient = pcs.backgroundImage !== 'none' && pcs.backgroundImage.includes('gradient(');
      const pseudoText = pseudoContentText(pcs);
      if (!pseudoBgOk && !pseudoGradient && pseudoText === null) continue;
      if (pseudoGradient && !pseudoBgOk) {
        warnings.push(
          `${which} on <${tag}> paints only a gradient — not converted (no solid background color to approximate with)`
        );
        if (pseudoText === null) continue;
      }
      if (pcs.position !== 'absolute' && pcs.position !== 'fixed') {
        warnings.push(`${which} on <${tag}> paints but is not absolutely positioned — skipped`);
        continue;
      }
      if (pcs.position === 'fixed' || cs.position === 'static') {
        warnings.push(
          `${which} on <${tag}> resolves against a containing block other than its host (host position: ${cs.position}) — skipped`
        );
        continue;
      }
      const pr = pseudoRect(rawRect, pcs);
      if (!pr) {
        warnings.push(`${which} on <${tag}> paints but its rect could not be resolved — skipped`);
        continue;
      }
      // translation-only transform compensation (the centering idiom
      // `left:50%; transform:translateX(-50%)`); other transforms warn
      if (pcs.transform && pcs.transform !== 'none') {
        const tm = pcs.transform.match(/^matrix\((-?[\d.]+), (-?[\d.]+), (-?[\d.]+), (-?[\d.]+), (-?[\d.]+), (-?[\d.]+)\)$/);
        if (tm && tm[1] === '1' && tm[2] === '0' && tm[3] === '0' && tm[4] === '1') {
          pr.left += parseFloat(tm[5]);
          pr.top += parseFloat(tm[6]);
        } else {
          warnings.push(`${which} on <${tag}> has a non-translation transform — emitted untransformed`);
        }
      }
      const prNorm = {
        x: (pr.left - containerRect.left) / scaleX,
        y: (pr.top - containerRect.top) / scaleY,
        w: pr.width / scaleX,
        h: pr.height / scaleY,
      };
      const pseudoOpacity = parseFloat(pcs.opacity);
      const pseudoAlpha = alphaOf(pcs.backgroundColor) * (isNaN(pseudoOpacity) ? 1 : pseudoOpacity);
      let pRadius =
        ((parseFloat(pcs.borderTopLeftRadius) || 0) +
          (parseFloat(pcs.borderTopRightRadius) || 0) +
          (parseFloat(pcs.borderBottomRightRadius) || 0) +
          (parseFloat(pcs.borderBottomLeftRadius) || 0)) / 4;
      pRadius = Math.min(pRadius, Math.min(prNorm.w, prNorm.h) / 2);
      if (pseudoBgOk) {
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
      if (pseudoText !== null) {
        // quoted-string `content` (e.g. a ✓ icon glyph) — emitted as a text
        // box over the pseudo's shape, honoring grid/flex centering
        let pAlign: 'left' | 'center' | 'right' | 'justify' = 'left';
        const pTextAlign = pcs.textAlign === 'start' ? 'left' : pcs.textAlign === 'end' ? 'right' : pcs.textAlign;
        if (pTextAlign === 'center' || pTextAlign === 'right' || pTextAlign === 'justify') pAlign = pTextAlign;
        let pValign: 'top' | 'middle' | 'bottom' = 'top';
        const pDisplay = pcs.display;
        if (pDisplay.includes('flex') || pDisplay.includes('grid')) {
          if (pcs.alignItems === 'center') pValign = 'middle';
          if (
            (pDisplay.includes('flex') && pcs.justifyContent === 'center') ||
            (pDisplay.includes('grid') && (pcs.justifyItems === 'center' || pcs.justifyContent === 'center'))
          ) {
            pAlign = 'center';
          }
        }
        const pWeight = parseInt(pcs.fontWeight, 10);
        const pWeightNum = isNaN(pWeight) ? (pcs.fontWeight === 'bold' ? 700 : 400) : pWeight;
        const pLh = pcs.lineHeight;
        elements.push({
          kind: 'text',
          rect: prNorm,
          runs: [
            {
              text: applyTextTransform(pseudoText, pcs.textTransform),
              fontFamily: parsePrimaryFont(pcs.fontFamily),
              fontSizePx: parseFloat(pcs.fontSize),
              bold: pWeightNum >= 600,
              weightNum: pWeightNum,
              italic: pcs.fontStyle === 'italic' || pcs.fontStyle === 'oblique',
              color: rgbToHex(pcs.color),
              transparency: alphaToTransparency(
                alphaOf(pcs.color) * (isNaN(pseudoOpacity) ? 1 : pseudoOpacity)
              ),
              letterSpacingPx: pcs.letterSpacing === 'normal' ? 0 : parseFloat(pcs.letterSpacing) || 0,
              monospace: isMonospaceStack(pcs.fontFamily),
            },
          ],
          // single rendered line by construction — freeze so PowerPoint can't wrap it
          frozenLines: true,
          align: pAlign,
          valign: pValign,
          lineHeightPx: pLh === 'normal' ? null : parseFloat(pLh),
          paddingPx: [
            parseFloat(pcs.paddingTop) || 0,
            parseFloat(pcs.paddingRight) || 0,
            parseFloat(pcs.paddingBottom) || 0,
            parseFloat(pcs.paddingLeft) || 0,
          ],
          bullet: false,
        });
      }
    }

    // ---------- TEXT ----------
    const consumedByParent =
      isInlineDisplay(cs) &&
      htmlEl.parentElement !== null &&
      htmlEl.parentElement !== container &&
      hasDirectText(htmlEl.parentElement);

    if (hasDirectText(htmlEl) && !consumedByParent) {
      let runs = collectFrozenRuns(htmlEl);
      let frozenLines = true;
      if (runs === null) {
        warnings.push(`<${tag}>: line freezing not applicable — text may re-wrap in PowerPoint`);
        runs = collectRuns(htmlEl);
        frozenLines = false;
      }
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
          frozenLines,
        });
      }
    }

    el = walker.nextNode() as Element | null;
  }

  if (excludedNotes.length > 0) {
    warnings.push(
      `excluded ${excludedNotes.length} navigation/chrome element(s): ${excludedNotes.join(', ')}`
    );
  }

  return {
    widthPx: container.offsetWidth,
    heightPx: container.offsetHeight,
    background,
    elements,
    warnings,
  } as SlideIR;
}
