import { createDocxTextRangeResolver } from "@extend-ai/react-docx";
import type { DocxStreamText } from "@extend-ai/react-docx/agent";

const DURATION_MS = 360;
const PHASES = 16;
let nextPainter = 0;

interface Arrival extends DocxStreamText {
  born: number;
  ranges: Array<{ range: Range; ink: Ink }>;
  phase: number;
}

interface Ink {
  prefix: string;
  phases: Highlight[];
  style: HTMLStyleElement;
}

/** Paints recent arrivals without inserting markup into editable text. */
export function createStreamPaint(root: HTMLElement, hosts: (block: string) => Iterable<HTMLElement>) {
  const name = `docx-stream-${++nextPainter}-`;
  const doc = root.ownerDocument;
  const motion = matchMedia("(prefers-reduced-motion: reduce)");
  const inks = new Map<string, Ink>();
  let arrivals: Arrival[] = [];
  let frame = 0;
  let dirty = true;
  const observer = new MutationObserver(() => { dirty = true; });

  function inkFor(color: string): Ink {
    const existing = inks.get(color);
    if (existing) return existing;
    const prefix = `${name}${inks.size}-`;
    const phases = Array.from({ length: PHASES }, (_, i) => {
      const highlight = new Highlight();
      CSS.highlights.set(prefix + i, highlight);
      return highlight;
    });
    const style = doc.createElement("style");
    style.textContent = phases.map((_, i) => {
      const strength = (1 - i / PHASES) ** 2;
      return `::highlight(${prefix}${i}) { color: color-mix(in srgb, ${color}, rgb(0 120 212 / 72%) ${22 * strength}%); }`;
    }).join("\n");
    doc.head.append(style);
    const ink = { prefix, phases, style };
    inks.set(color, ink);
    return ink;
  }

  function clear() {
    cancelAnimationFrame(frame);
    frame = 0;
    arrivals = [];
    observer.disconnect();
    for (const { prefix, phases, style } of inks.values()) {
      for (let i = 0; i < phases.length; i++) CSS.highlights.delete(prefix + i);
      style.remove();
    }
    inks.clear();
  }

  function paint(now: number) {
    frame = 0;
    const resolvers = new Map<string, ReturnType<typeof createDocxTextRangeResolver>[]>();
    const byElement = new Map<Element, Ink>();
    arrivals = arrivals.filter(item => {
      const age = Math.max(0, now - item.born) / DURATION_MS;
      const phase = Math.min(PHASES - 1, Math.floor(age * PHASES));
      if (!dirty && age < 1 && item.phase === phase) return true;
      if (item.phase >= 0) {
        for (const { range, ink } of item.ranges) ink.phases[item.phase]!.delete(range);
      }
      if (age >= 1) return false;
      if (dirty || item.phase < 0) {
        let forBlock = resolvers.get(item.block);
        if (!forBlock) {
          forBlock = Array.from(hosts(item.block), createDocxTextRangeResolver);
          resolvers.set(item.block, forBlock);
        }
        item.ranges = forBlock.flatMap(resolve => resolve(item.start, item.start + item.text.length, item.text))
          .map(range => {
            const element = range.startContainer.parentElement!;
            let ink = byElement.get(element);
            if (!ink) {
              ink = inkFor(getComputedStyle(element).color);
              byElement.set(element, ink);
            }
            return { range, ink };
          });
      }
      for (const { range, ink } of item.ranges) ink.phases[phase]!.add(range);
      item.phase = phase;
      return true;
    });
    dirty = false;
    if (arrivals.length) frame = requestAnimationFrame(paint);
    else clear();
  }

  function add({ block, start, text }: DocxStreamText) {
    const ink = text.trim();
    if (!ink || motion.matches || typeof Highlight === "undefined" || !CSS.highlights) return;
    if (!arrivals.length) {
      dirty = true;
      observer.observe(root, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ["style", "class"] });
    }
    const now = performance.now();
    arrivals.push({ block, start: start + text.indexOf(ink), text: ink, born: now, ranges: [], phase: -1 });
    if (!frame) frame = requestAnimationFrame(paint);
  }

  motion.addEventListener("change", clear);
  return {
    add,
    dispose() { clear(); motion.removeEventListener("change", clear); },
  };
}

/** Reveals committed insertions without changing the selection or the document model. */
export function revealTrackedInsertions(root: HTMLElement, additions: readonly DocxStreamText[]) {
  const motion = matchMedia("(prefers-reduced-motion: reduce)");
  if (motion.matches || typeof Highlight === "undefined" || !CSS.highlights) return;
  const doc = root.ownerDocument;
  if (root.contains(doc.activeElement)) return;
  const byBlock = new Map<string, DocxStreamText[]>();
  for (const addition of additions) {
    const entries = byBlock.get(addition.block) ?? [];
    entries.push(addition);
    byBlock.set(addition.block, entries);
  }
  const name = `docx-reveal-${++nextPainter}`;
  const hidden = new Highlight();
  CSS.highlights.set(name, hidden);
  const style = doc.createElement("style");
  style.textContent = `::highlight(${name}) { color: transparent; text-decoration-color: transparent; }`;
  doc.head.append(style);

  let words: Array<{ range: Range; starts: number[]; first: number }> = [];
  let count = 0;
  let dirty = true;
  const observer = new MutationObserver(() => { dirty = true; });
  observer.observe(root, { subtree: true, childList: true, characterData: true });
  const started = performance.now();
  let frame = 0;
  function clear() {
    cancelAnimationFrame(frame);
    observer.disconnect();
    root.removeEventListener("focusin", clear);
    root.removeEventListener("pointerdown", clear, true);
    motion.removeEventListener("change", clear);
    CSS.highlights.delete(name);
    style.remove();
  }
  function paint(now: number) {
    if (dirty) {
      words = [];
      count = 0;
      for (const host of root.querySelectorAll<HTMLElement>("[data-docx-paragraph-host][data-docx-source-id]")) {
        const entries = byBlock.get(host.dataset.docxSourceId!);
        if (!entries) continue;
        const resolve = createDocxTextRangeResolver(host);
        for (const { start, text } of entries) {
          for (const range of resolve(start, start + text.length, text)) {
            const starts = Array.from(range.toString().matchAll(/\S+/gu), match => range.startOffset + match.index);
            words.push({ range, starts, first: count });
            count += starts.length;
          }
        }
      }
      dirty = false;
    }
    const elapsed = now - started;
    const duration = Math.min(800, count * 45);
    const visible = duration ? Math.floor(count * elapsed / duration) : 0;
    hidden.clear();
    if (elapsed >= 850 || (count > 0 && visible >= count)) return clear();
    for (const { range, starts, first } of words) {
      const start = starts[Math.max(0, visible - first)];
      if (start === undefined) continue;
      range.setStart(range.startContainer, start);
      hidden.add(range);
    }
    frame = requestAnimationFrame(paint);
  }
  motion.addEventListener("change", clear);
  root.addEventListener("focusin", clear);
  root.addEventListener("pointerdown", clear, true);
  paint(started);
  return clear;
}
