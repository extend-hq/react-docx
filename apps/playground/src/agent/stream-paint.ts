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
