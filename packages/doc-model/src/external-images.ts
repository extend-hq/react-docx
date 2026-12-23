import type { DocModel } from "./types";

// The frame drawn in place of a picture that is not loaded. It carries the
// picture's address, percent-encoded, so that whatever copies `src` while the
// document is edited also copies what saving has to put back.
const FRAME_START = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(
  '<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" data-docx-linked-picture="'
)}`;
const FRAME_END = encodeURIComponent(
  '"><rect width="100%" height="100%" fill="#f3f4f6" stroke="#d1d5db" stroke-width="2"/></svg>'
);

/** Whether showing this source would make the browser request something. */
function isExternalSource(source: string): boolean {
  return !/^\s*(?:data|blob):/i.test(source);
}

function frameFor(source: string): string {
  // A lone surrogate has no percent-encoding.
  const address = source.replace(/[\ud800-\udfff]/gu, "\ufffd");
  return `${FRAME_START}${encodeURIComponent(encodeURIComponent(address))}${FRAME_END}`;
}

function framedSource(source: string): string | undefined {
  if (!source.startsWith(FRAME_START) || !source.endsWith(FRAME_END)) {
    return undefined;
  }
  try {
    return decodeURIComponent(decodeURIComponent(
      source.slice(FRAME_START.length, source.length - FRAME_END.length)
    ));
  } catch {
    return undefined;
  }
}

/**
 * Replaces every picture that lives outside the file with an empty frame, so
 * showing the document contacts nobody. A document can link a picture from its
 * body, headers, notes, text boxes and tables, so this covers the whole model
 * rather than one kind of node.
 */
export function blockExternalImages(model: DocModel): void {
  const seen = new Set<object>();
  const pending: object[] = [model];
  while (pending.length > 0) {
    const value = pending.pop()!;
    if (seen.has(value) || ArrayBuffer.isView(value)) continue;
    seen.add(value);
    const record = value as Record<string, unknown>;
    if (typeof record.src === "string" && record.src && isExternalSource(record.src)) {
      record.src = frameFor(record.src);
    }
    for (const child of Object.values(record)) {
      if (child && typeof child === "object") pending.push(child);
    }
  }
}

/**
 * The model with the addresses `blockExternalImages` took out, for saving.
 * Copies only what leads to a blocked picture, and nothing if there is none.
 */
export function restoreExternalImages<T extends object>(value: T): T {
  if (ArrayBuffer.isView(value)) return value;
  let copy: Record<string, unknown> | undefined;
  for (const [key, child] of Object.entries(value)) {
    const restored = key === "src" && typeof child === "string"
      ? framedSource(child) ?? child
      : child && typeof child === "object" ? restoreExternalImages(child) : child;
    if (restored === child) continue;
    copy ??= (Array.isArray(value) ? value.slice() : { ...value }) as unknown as Record<string, unknown>;
    copy[key] = restored;
  }
  return (copy as T | undefined) ?? value;
}
