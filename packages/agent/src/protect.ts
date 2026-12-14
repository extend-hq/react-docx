import type {
  ParagraphNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import type { DocxProtectedKind } from "./types";

/**
 * The engine keeps a paragraph's original markup through a change of its text
 * wherever it can: it patches the new text in when the file is saved, or it
 * rewrites the text elements of that markup and nothing else. Everything
 * around the text is then saved as the file had it. Where it can do neither,
 * and for every change of style, it writes the paragraph out afresh from the
 * model, and whatever the model does not carry is gone from the file.
 *
 * The patterns below are the things a paragraph written afresh loses. An edit
 * is judged by what it did, not by these alone: a bookmark is only reported
 * as lost when the paragraph that held it came back without its markup. Each
 * pattern is pinned by a test that looks at the saved file.
 */
const PATTERNS: ReadonlyArray<readonly [DocxProtectedKind, RegExp]> = [
  ["bookmark", /<w:bookmarkStart\b(?![^>]*\bw:name=["']_GoBack["'])/g],
  ["comment", /<w:comment(?:RangeStart|RangeEnd|Reference)\b/g],
  [
    "trackedChange",
    /<w:(?:ins|del|moveFrom|moveTo|moveFromRangeStart|moveToRangeStart|rPrChange|pPrChange|sectPrChange|tblPrChange|tblGridChange|trPrChange|tcPrChange|numberingChange|cellIns|cellDel|cellMerge)\b/g,
  ],
  ["field", /<w:(?:fldChar|fldSimple|instrText)\b/g],
  ["contentControl", /<w:sdt\b/g],
  ["pageBreak", /<w:br\b[^>]*\bw:type=["'](?:page|column)["']/g],
  ["sectionBreak", /<w:sectPr\b/g],
  ["permission", /<w:perm(?:Start|End)\b/g],
  ["drawing", /<w:(?:drawing|pict|object)\b|<mc:AlternateContent\b/g],
  ["customXml", /<w:(?:customXml|subDoc|altChunk)\b/g],
];

/** Ranges that may open in one paragraph and close in another. */
const RANGES: ReadonlyArray<readonly [DocxProtectedKind, RegExp, RegExp]> = [
  ["bookmark", /<w:bookmarkStart\b/g, /<w:bookmarkEnd\b/g],
  ["comment", /<w:commentRangeStart\b/g, /<w:commentRangeEnd\b/g],
  ["permission", /<w:permStart\b/g, /<w:permEnd\b/g],
  [
    "field",
    /<w:fldChar\b[^>]*\bw:fldCharType=["']begin["']/g,
    /<w:fldChar\b[^>]*\bw:fldCharType=["']end["']/g,
  ],
  [
    "trackedChange",
    /<w:move(?:From|To)RangeStart\b/g,
    /<w:move(?:From|To)RangeEnd\b/g,
  ],
];

const PARAGRAPH_XML = /<w:p(?=[\s>/])(?:[^>]*\/>|[\s\S]*?<\/w:p>)/g;

const LABELS: Record<DocxProtectedKind, string> = {
  bookmark: "a bookmark",
  comment: "a comment",
  trackedChange: "tracked changes",
  field: "a field (such as a date, page number or cross-reference)",
  contentControl: "a content control",
  pageBreak: "a page or column break",
  sectionBreak: "a section break",
  permission: "an editing-permission range",
  drawing: "a shape, text box or embedded object",
  customXml: "custom XML markup",
};

function count(xml: string, pattern: RegExp): number {
  return xml.match(pattern)?.length ?? 0;
}

/**
 * What a rewrite of this paragraph would drop. Images and form fields carry
 * their own markup and are written back as they were, so anything inside one
 * is safe and does not count.
 */
export function protectedKindsInParagraph(
  paragraph: ParagraphNode
): DocxProtectedKind[] {
  const xml = paragraph.sourceXml;
  if (!xml) {
    return [];
  }
  const carried = paragraph.children
    .map((child) => (child.type === "text" ? "" : child.sourceXml ?? ""))
    .join("");
  return PATTERNS.filter(
    ([, pattern]) => count(xml, pattern) > count(carried, pattern)
  ).map(([kind]) => kind);
}

/**
 * What a rewrite of this table would drop from the table's own markup: the
 * parts between and around its paragraphs, which keep their markup themselves.
 */
export function protectedKindsInTableFrame(
  table: TableNode
): DocxProtectedKind[] {
  const xml = table.sourceXml;
  if (!xml) {
    return [];
  }
  const frame = xml.replace(PARAGRAPH_XML, "");
  return PATTERNS.filter(([, pattern]) => count(frame, pattern) > 0).map(
    ([kind]) => kind
  );
}

export function protectedTableContents(table: TableNode): DocxProtectedKind[] {
  const kinds = new Set(protectedKindsInTableFrame(table));
  if (table.reviewRows?.length) kinds.add("trackedChange");
  for (const row of table.rows) {
    for (const cell of row.cells) {
      for (const node of cell.nodes) {
        const nested = node.type === "table" ? protectedTableContents(node) : protectedKindsInParagraph(node);
        for (const kind of nested) kinds.add(kind);
      }
    }
  }
  return [...kinds];
}

/** Ranges with one end in this markup and the other end somewhere else. */
export function openRangeKinds(xml: string | undefined): DocxProtectedKind[] {
  if (!xml) {
    return [];
  }
  return RANGES.filter(
    ([, start, end]) => count(xml, start) !== count(xml, end)
  ).map(([kind]) => kind);
}

export function describeProtectedKinds(
  kinds: readonly DocxProtectedKind[]
): string {
  const labels = kinds.map((kind) => LABELS[kind]);
  if (labels.length <= 1) {
    return labels[0] ?? "";
  }
  return `${labels.slice(0, -1).join(", ")} and ${labels[labels.length - 1]}`;
}

export function withoutAllowed(
  kinds: readonly DocxProtectedKind[],
  allowLoss: readonly DocxProtectedKind[] | "all" | undefined
): DocxProtectedKind[] {
  if (allowLoss === "all") {
    return [];
  }
  const allowed = new Set(allowLoss ?? []);
  return [...new Set(kinds)].filter((kind) => !allowed.has(kind));
}
