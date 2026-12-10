import { createDocxTextRangeResolver } from "@extend-ai/react-docx";
import type { DocxStreamText } from "@extend-ai/react-docx/agent";

const DURATION_MS = 360;
const PHASES = 16;
let nextPainter = 0;

interface Arrival extends DocxStreamText {
  born: number;
  ranges: Range[];
  phase: number;
}

/** Paints recent arrivals without inserting markup into editable text. */
export function createStreamPaint(root: HTMLElement, hosts: (block: string) => Iterable<HTMLElement>) {
  const name = `docx-stream-${++nextPainter}-`;
  const doc = root.ownerDocument;
  const motion = matchMedia("(prefers-reduced-motion: reduce)");
  const palette: Highlight[] = [];
  const style = doc.createElement("style");
  let arrivals: Arrival[] = [];
  let frame = 0;
  let dirty = true;
  const observer = new MutationObserver(() => { dirty = true; });

  function clear() {
    cancelAnimationFrame(frame);
    frame = 0;
    arrivals = [];
    observer.disconnect();
    for (let i = 0; i < palette.length; i++) CSS.highlights.delete(name + i);
    palette.length = 0;
    style.remove();
  }

  function paint(now: number) {
    frame = 0;
    const resolvers = new Map<string, ReturnType<typeof createDocxTextRangeResolver>[]>();
    arrivals = arrivals.filter(item => {
      const age = Math.max(0, now - item.born) / DURATION_MS;
      const phase = Math.min(PHASES - 1, Math.floor(age * PHASES));
      if (!dirty && age < 1 && item.phase === phase) return true;
      if (item.phase >= 0) {
        for (const range of item.ranges) palette[item.phase]!.delete(range);
      }
      if (age >= 1) return false;
      if (dirty || item.phase < 0) {
        let forBlock = resolvers.get(item.block);
        if (!forBlock) {
          forBlock = Array.from(hosts(item.block), createDocxTextRangeResolver);
          resolvers.set(item.block, forBlock);
        }
        item.ranges = forBlock.flatMap(resolve => resolve(item.start, item.start + item.text.length));
      }
      for (const range of item.ranges) palette[phase]!.add(range);
      item.phase = phase;
      return true;
    });
    dirty = false;
    if (arrivals.length) frame = requestAnimationFrame(paint);
    else clear();
  }

  function add({ block, start, text }: DocxStreamText) {
    if (!text.trim() || motion.matches || typeof Highlight === "undefined" || !CSS.highlights) return;
    if (!palette.length) {
      const rules: string[] = [];
      for (let i = 0; i < PHASES; i++) {
        const strength = (1 - i / PHASES) ** 2;
        rules.push(`::highlight(${name}${i}) { color: color-mix(in srgb, currentColor, rgb(0 120 212 / 58%) ${28 * strength}%); background-color: rgb(0 120 212 / ${0.055 * strength}); }`);
        const highlight = new Highlight();
        palette.push(highlight);
        CSS.highlights.set(name + i, highlight);
      }
      style.textContent = rules.join("\n");
      doc.head.append(style);
      observer.observe(root, { subtree: true, childList: true, characterData: true });
    }
    const now = performance.now();
    // Stagger the first few words of a burst and paint the rest together.
    const words = /\S+\s*/gu;
    for (let i = 0, match; (match = words.exec(text)); i++) {
      const piece = i === 5 ? text.slice(match.index) : match[0];
      arrivals.push({ block, start: start + match.index, text: piece, born: now + i * 12, ranges: [], phase: -1 });
      if (i === 5) break;
    }
    if (!frame) frame = requestAnimationFrame(paint);
  }

  motion.addEventListener("change", clear);
  return {
    add,
    dispose() { clear(); motion.removeEventListener("change", clear); },
  };
}
