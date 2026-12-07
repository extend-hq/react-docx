import type { DocModel, ParagraphNode, TableCellContentNode, TableNode } from "@extend-ai/react-docx-doc-model";

const PAGE_BREAK_XML_PATTERN = /<w:br\b[^>]*w:type="page"[^>]*\/?>/i;
const PAGE_BREAK_BEFORE_XML_PATTERN = /<w:pageBreakBefore\b[^>]*\/?>/i;

export interface TableExplicitPageBreakInfo {
  startRowIndexes: number[];
  breakAfterTable: boolean;
}

const tableExplicitPageBreakInfoBySourceXml = new Map<string, TableExplicitPageBreakInfo>();

function isOnOffTagEnabled(tagXml: string | undefined): boolean {
  if (!tagXml) {
    return false;
  }

  const valueMatch = tagXml.match(/\bw:val="([^"]+)"/i)?.[1]?.trim().toLowerCase();
  if (!valueMatch) {
    return true;
  }

  return !["0", "false", "off", "no"].includes(valueMatch);
}

function paragraphHasExplicitPageBreak(paragraph: Pick<ParagraphNode, "sourceXml">): boolean {
  const sourceXml = paragraph.sourceXml ?? "";
  return sourceXml.length > 0 && PAGE_BREAK_XML_PATTERN.test(sourceXml);
}

function decodeXmlText(text: string): string {
  return text.replace(
    /&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi,
    (entity: string, hex: string | undefined, decimal: string | undefined, named: string | undefined) => {
      if (hex || decimal) {
        const codePoint = Number.parseInt(hex ?? decimal ?? "", hex ? 16 : 10);
        return Number.isFinite(codePoint) && codePoint >= 0 && codePoint <= 0x10ffff
          ? String.fromCodePoint(codePoint)
          : entity;
      }
      const namedEntities: Record<string, string> = {
        amp: "&", lt: "<", gt: ">", quot: '"', apos: "'"
      };
      return namedEntities[named?.toLowerCase() ?? ""] ?? entity;
    }
  );
}

export function collectParagraphExplicitPageBreakOffsets(
  paragraph: ParagraphNode
): number[] | undefined {
  if (!paragraphHasExplicitPageBreak(paragraph)) {
    return [];
  }
  if (paragraph.children.some((child) => child.type !== "text" || child.noteReference)) {
    return undefined;
  }

  const offsets: number[] = [];
  let sourceText = "";
  const tokenPattern = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<a:t\b[^>]*>([\s\S]*?)<\/a:t>|<(?:w|a):tab\b[^>]*\/>|<(?:w|a):br\b[^>]*\/>|<w:cr\b[^>]*\/>/gi;
  for (const match of (paragraph.sourceXml ?? "").matchAll(tokenPattern)) {
    if (match[1] !== undefined || match[2] !== undefined) {
      sourceText += decodeXmlText(match[1] ?? match[2] ?? "");
    } else if (/^<(?:w|a):tab\b/i.test(match[0])) {
      sourceText += "\t";
    } else {
      if (PAGE_BREAK_XML_PATTERN.test(match[0])) {
        offsets.push(sourceText.length);
      }
      sourceText += "\n";
    }
  }

  const paragraphText = paragraph.children
    .map((child) => child.type === "text" ? child.text : "")
    .join("");
  // Retained XML can differ after an edit or contain content omitted on import.
  // Only use its offsets when they match the current model's source positions.
  return sourceText === paragraphText ? offsets : undefined;
}

export function paragraphHasTrailingExplicitPageBreak(paragraph: ParagraphNode): boolean {
  const offsets = collectParagraphExplicitPageBreakOffsets(paragraph);
  if (!offsets) {
    return paragraphHasExplicitPageBreak(paragraph);
  }
  const textLength = paragraph.children.reduce(
    (length, child) => length + (child.type === "text" ? child.text.length : 0),
    0
  );
  return offsets.some((offset) => offset + 1 === textLength);
}

export interface ParagraphJustifiedLineBreaks {
  /** Number of breaks in the paragraph's text. */
  breakCount: number;
  /** Position among those breaks of the last one that stretches its line. */
  lastBreakIndex: number;
  /** Index of the child holding that break. */
  lastBreakChildIndex: number;
}

/**
 * The breaks of this justified paragraph that make Word stretch the line ending at
 * them, or undefined when none does. A manual line break stretches the line before
 * it. A page break only does so in compatibility mode (below 15) when the paragraph
 * continues after it; a trailing page break never does. The line after the last such
 * break ends the paragraph and keeps its natural width.
 */
export function paragraphJustifiedLineBreaks(
  paragraph: ParagraphNode,
  compatibilityMode: number | undefined
): ParagraphJustifiedLineBreaks | undefined {
  let breakCount = 0;
  let lastBreakChildIndex = -1;
  paragraph.children.forEach((child, childIndex) => {
    const childBreakCount = child.type === "text" ? child.text.split("\n").length - 1 : 0;
    if (childBreakCount > 0) {
      breakCount += childBreakCount;
      lastBreakChildIndex = childIndex;
    }
  });
  if (breakCount === 0) {
    return undefined;
  }

  const breaks = paragraphHasExplicitPageBreak(paragraph)
    ? (paragraph.sourceXml ?? "").match(/<w:(?:br|cr)\b[^>]*>/gi) ?? []
    : [];
  // Without page breaks every break is a line break. Retained XML can also differ
  // after an edit; without a one-to-one mapping, keep treating every break as one.
  if (breaks.length !== breakCount) {
    return { breakCount, lastBreakIndex: breakCount - 1, lastBreakChildIndex };
  }

  const pageBreakStretchesWhenContinued = (compatibilityMode ?? 0) < 15;
  let result: ParagraphJustifiedLineBreaks | undefined;
  let pendingPageBreak: ParagraphJustifiedLineBreaks | undefined;
  let breakIndex = 0;
  paragraph.children.forEach((child, childIndex) => {
    if (child.type !== "text") {
      result = pendingPageBreak ?? result;
      pendingPageBreak = undefined;
      return;
    }
    for (const character of child.text) {
      if (character !== "\n") {
        result = pendingPageBreak ?? result;
        pendingPageBreak = undefined;
        continue;
      }
      const stretchingBreak = { breakCount, lastBreakIndex: breakIndex, lastBreakChildIndex: childIndex };
      if (!PAGE_BREAK_XML_PATTERN.test(breaks[breakIndex] ?? "")) {
        result = stretchingBreak;
        pendingPageBreak = undefined;
      } else if (pageBreakStretchesWhenContinued) {
        pendingPageBreak = stretchingBreak;
      }
      breakIndex += 1;
    }
  });
  return result;
}

function paragraphHasPageBreakBefore(
  paragraph: Pick<ParagraphNode, "sourceXml" | "style">
): boolean {
  if (paragraph.style?.pageBreakBefore === true) {
    return true;
  }

  const sourceXml = paragraph.sourceXml ?? "";
  if (!sourceXml) {
    return false;
  }

  return isOnOffTagEnabled(sourceXml.match(PAGE_BREAK_BEFORE_XML_PATTERN)?.[0]);
}

function paragraphHasVisibleText(paragraph: ParagraphNode): boolean {
  return paragraph.children.some(
    (child) =>
      (child.type === "text" && child.text.trim().length > 0) ||
      (child.type === "form-field" && (child.value ?? "").trim().length > 0)
  );
}

function paragraphHasImage(paragraph: ParagraphNode): boolean {
  return paragraph.children.some((child) => child.type === "image");
}

function paragraphHasFormField(paragraph: ParagraphNode): boolean {
  return paragraph.children.some((child) => child.type === "form-field");
}

function paragraphIsOnlyExplicitPageBreak(paragraph: ParagraphNode): boolean {
  return (
    paragraphHasExplicitPageBreak(paragraph) &&
    !paragraphHasVisibleText(paragraph) &&
    !paragraphHasImage(paragraph) &&
    !paragraphHasFormField(paragraph)
  );
}

function tableCellDirectParagraphs(nodeContent: TableCellContentNode[]): ParagraphNode[] {
  return nodeContent.filter((entry): entry is ParagraphNode => entry.type === "paragraph");
}

function tableRowHasSubstantiveContentOutsideBreakOnlyParagraphs(row: TableNode["rows"][number]): boolean {
  return row.cells.some((cell) =>
    tableCellDirectParagraphs(cell.nodes).some((paragraph) => {
      if (paragraphIsOnlyExplicitPageBreak(paragraph)) {
        return false;
      }

      return (
        paragraphHasVisibleText(paragraph) ||
        paragraphHasImage(paragraph) ||
        paragraphHasFormField(paragraph) ||
        paragraphHasExplicitPageBreak(paragraph)
      );
    })
  );
}

function tableRowSubstantiveCellIndexes(row: TableNode["rows"][number]): number[] {
  const indexes: number[] = [];
  row.cells.forEach((cell, cellIndex) => {
    const substantive = tableCellDirectParagraphs(cell.nodes).some((paragraph) => {
      if (paragraphIsOnlyExplicitPageBreak(paragraph)) {
        return false;
      }

      return (
        paragraphHasVisibleText(paragraph) ||
        paragraphHasImage(paragraph) ||
        paragraphHasFormField(paragraph) ||
        paragraphHasExplicitPageBreak(paragraph)
      );
    });
    if (substantive) {
      indexes.push(cellIndex);
    }
  });
  return indexes;
}

function tableRowUsesTrailingSignatureCellBreakPattern(
  table: TableNode,
  row: TableNode["rows"][number]
): boolean {
  if (table.rows.length !== 1 || row.cells.length < 4) {
    return false;
  }

  const substantiveIndexes = tableRowSubstantiveCellIndexes(row);
  return substantiveIndexes.length === 1 && substantiveIndexes[0] >= row.cells.length - 1;
}

export function collectTableExplicitPageBreakInfo(table: TableNode): TableExplicitPageBreakInfo {
  const sourceXml = table.sourceXml ?? "";
  if (sourceXml) {
    const cached = tableExplicitPageBreakInfoBySourceXml.get(sourceXml);
    if (cached) {
      return cached;
    }
  }

  const startRowIndexes = new Set<number>();
  let breakAfterTable = false;

  table.rows.forEach((row, rowIndex) => {
    let rowBreakTarget: number | undefined;

    row.cells.forEach((cell) => {
      tableCellDirectParagraphs(cell.nodes).forEach((paragraph) => {
        if (!paragraphHasExplicitPageBreak(paragraph)) {
          return;
        }

        if (
          paragraphIsOnlyExplicitPageBreak(paragraph) &&
          rowIndex === 0 &&
          tableRowHasSubstantiveContentOutsideBreakOnlyParagraphs(row) &&
          !tableRowUsesTrailingSignatureCellBreakPattern(table, row)
        ) {
          return;
        }

        const breakTarget =
          paragraphIsOnlyExplicitPageBreak(paragraph) ? rowIndex : rowIndex + 1;
        if (rowBreakTarget === undefined || breakTarget < rowBreakTarget) {
          rowBreakTarget = breakTarget;
        }
      });
    });

    if (rowBreakTarget === undefined) {
      return;
    }

    if (rowBreakTarget >= table.rows.length) {
      breakAfterTable = true;
      return;
    }

    startRowIndexes.add(Math.max(0, rowBreakTarget));
  });

  const info: TableExplicitPageBreakInfo = {
    startRowIndexes: [...startRowIndexes].sort((left, right) => left - right),
    breakAfterTable
  };

  if (sourceXml) {
    tableExplicitPageBreakInfoBySourceXml.set(sourceXml, info);
  }

  return info;
}

export function collectTopLevelExplicitPageBreakStartNodeIndexes(
  nodes: DocModel["nodes"]
): Set<number> {
  const breaks = new Set<number>();

  for (let nodeIndex = 0; nodeIndex < nodes.length; nodeIndex += 1) {
    const node = nodes[nodeIndex];
    const hasNextNode = nodeIndex + 1 < nodes.length;

    if (node.type === "paragraph") {
      if (paragraphHasPageBreakBefore(node)) {
        breaks.add(nodeIndex);
      }

      const explicitBreakOffsets = collectParagraphExplicitPageBreakOffsets(node);
      if (
        explicitBreakOffsets?.[0] === 0 &&
        node.children.reduce(
          (length, child) => length + (child.type === "text" ? child.text.length : 0),
          0
        ) > 1
      ) {
        breaks.add(nodeIndex);
      }

      if (hasNextNode && paragraphHasTrailingExplicitPageBreak(node)) {
        breaks.add(nodeIndex + 1);
      }
      continue;
    }

    const tableBreakInfo = collectTableExplicitPageBreakInfo(node);
    if (tableBreakInfo.startRowIndexes.includes(0) && nodeIndex > 0) {
      breaks.add(nodeIndex);
    }

    if (hasNextNode && tableBreakInfo.breakAfterTable) {
      breaks.add(nodeIndex + 1);
    }
  }

  for (const breakIndex of [...breaks]) {
    if (breakIndex <= 0 || breakIndex >= nodes.length) {
      breaks.delete(breakIndex);
    }
  }

  return breaks;
}
