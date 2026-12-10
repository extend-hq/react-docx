const segmenter = typeof Intl.Segmenter === "function"
  ? new Intl.Segmenter(undefined, { granularity: "word" })
  : undefined;

/** Holds the unfinished word until the provider sends a boundary. */
export function streamingTextPrefix(text: string, shown = 0): string {
  if (!text || /\s$/u.test(text)) return text;
  const last = segmenter?.segment(text).containing(text.length - 1);
  const start = last ? (last.isWordLike ? last.index : text.length)
    : /[\p{L}\p{M}\p{N}_]+$/u.exec(text)?.index ?? text.length;
  let end = start + Math.floor((text.length - start) / 48) * 48;
  if (end > 0 && /[\uD800-\uDBFF]/.test(text[end - 1]!)) end--;
  return text.slice(0, Math.max(shown, end));
}

function* wordStarts(text: string): Generator<number> {
  if (segmenter) {
    for (const part of segmenter.segment(text)) {
      if (part.isWordLike || /\p{Extended_Pictographic}/u.test(part.segment)) yield part.index;
    }
  } else {
    for (const word of text.matchAll(/\S+/gu)) yield word.index;
  }
}

export function countWords(text: string): number {
  let count = 0;
  for (const _ of wordStarts(text)) count++;
  return count;
}

/** All text operations in a call share the same allowance for this frame. */
export interface WordFrame {
  words: number;
  pending: boolean;
}

export function revealWords(text: string, shown: number, frame: WordFrame): string {
  if (!Number.isFinite(frame.words) || shown >= text.length) return text;
  for (const start of wordStarts(text.slice(shown))) {
    if (frame.words === 0) {
      frame.pending = true;
      return text.slice(0, shown + start);
    }
    frame.words--;
  }
  return text;
}

/** Limits a rewrite to the part that differs from the existing text. */
export function changedSpan(original: string, target: string, complete: boolean): { start: number; end: number } {
  const limit = Math.min(original.length, target.length);
  let start = 0;
  while (start < limit && original[start] === target[start]) start++;
  if (start > 0 && start < target.length && /[\uDC00-\uDFFF]/.test(target[start]!)) start--;
  let suffix = 0;
  while (complete && suffix < limit - start && original.at(-1 - suffix) === target.at(-1 - suffix)) suffix++;
  let end = target.length - suffix;
  if (end < target.length && /[\uDC00-\uDFFF]/.test(target[end]!)) end++;
  return { start, end };
}
