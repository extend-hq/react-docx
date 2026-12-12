import type {
  FormFieldRunNode,
  ParagraphNode,
} from "@extend-ai/react-docx-doc-model";

function formFieldText(field: FormFieldRunNode): string {
  switch (field.fieldType) {
    case "checkbox":
      return field.checked ?? field.widget?.checkbox?.defaultChecked
        ? field.checkedSymbol ?? "☒"
        : field.uncheckedSymbol ?? "☐";
    case "dropdown":
      return field.value ?? field.options?.[0]?.displayText ?? "";
    case "date":
    case "text":
      return field.value ?? field.widget?.text?.defaultText ?? "";
    default:
      return "";
  }
}

/**
 * A paragraph's text as the edit functions see it: run text, plus what each
 * form field shows. Images count for nothing. Offsets into this string are the
 * offsets those functions take, so it must stay in step with them; the tests
 * check that it does.
 */
export function paragraphText(paragraph: ParagraphNode): string {
  let text = "";
  for (const child of paragraph.children) {
    if (child.type === "text") {
      text += child.text;
    } else if (child.type === "form-field") {
      text += formFieldText(child);
    }
  }
  return text;
}

export interface AnchoredChild {
  kind: "image" | "form field" | "note reference";
  /** Where the child sits in the paragraph's text, and how much of it is its. */
  offset: number;
  length: number;
}

/**
 * Children that hold a place in the text without being plain text. An edit may
 * change the text around one but not through it.
 */
export function anchoredChildren(paragraph: ParagraphNode): AnchoredChild[] {
  const anchored: AnchoredChild[] = [];
  let offset = 0;
  for (const child of paragraph.children) {
    if (child.type === "image") {
      anchored.push({ kind: "image", offset, length: 0 });
    } else if (child.type === "form-field") {
      const length = formFieldText(child).length;
      anchored.push({ kind: "form field", offset, length });
      offset += length;
    } else {
      if (child.noteReference) {
        anchored.push({
          kind: "note reference",
          offset,
          length: child.text.length,
        });
      }
      offset += child.text.length;
    }
  }
  return anchored;
}

const FOLDED: Record<string, string> = {
  "‘": "'",
  "’": "'",
  "‚": "'",
  "‛": "'",
  "′": "'",
  "“": '"',
  "”": '"',
  "„": '"',
  "‟": '"',
  "″": '"',
  " ": " ",
  " ": " ",
  " ": " ",
  " ": " ",
  " ": " ",
  " ": " ",
  " ": " ",
  " ": " ",
  "\t": " ",
  "\n": " ",
  "\u000B": " ",
  "‐": "-",
  "‑": "-",
};

/**
 * Replaces the characters a model most often gets wrong when quoting (curly
 * quotes, non-breaking spaces and hyphens, tabs, line breaks) with their plain
 * forms. One character in, one out, so offsets in the folded string are
 * offsets in the original.
 */
export function foldForMatching(value: string): string {
  let folded = "";
  for (const char of value) {
    folded += FOLDED[char] ?? char;
  }
  return folded;
}

/** Start offsets of `find` in `text`, left to right, without overlap. */
export function occurrencesOf(text: string, find: string): number[] {
  const starts: number[] = [];
  if (!find) {
    return starts;
  }
  let cursor = 0;
  while (cursor <= text.length - find.length) {
    const match = text.indexOf(find, cursor);
    if (match < 0) {
      break;
    }
    starts.push(match);
    cursor = match + find.length;
  }
  return starts;
}

export type QuoteLocation =
  | { ok: true; start: number; end: number }
  | { ok: false; code: "text_not_found" | "text_ambiguous"; count: number };

/**
 * Finds the quoted text. An exact match wins; failing that, one that differs
 * only in the characters `foldForMatching` evens out.
 */
export function locateQuote(
  text: string,
  find: string,
  occurrence?: number
): QuoteLocation {
  let starts = occurrencesOf(text, find);
  if (starts.length === 0) {
    starts = occurrencesOf(foldForMatching(text), foldForMatching(find));
  }
  if (starts.length === 0) {
    return { ok: false, code: "text_not_found", count: 0 };
  }
  if (occurrence === undefined) {
    if (starts.length > 1) {
      return { ok: false, code: "text_ambiguous", count: starts.length };
    }
    return { ok: true, start: starts[0]!, end: starts[0]! + find.length };
  }
  const start = starts[occurrence - 1];
  if (start === undefined) {
    return { ok: false, code: "text_not_found", count: starts.length };
  }
  return { ok: true, start, end: start + find.length };
}
