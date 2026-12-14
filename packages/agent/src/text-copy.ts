import { escapeXmlText, type DocModel, type TableCellContentNode } from "@extend-ai/react-docx-doc-model";
import { createMinimalDocxPackage, packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import { deletedTableCells } from "./blocks";
import { paragraphText } from "./text";

function bodyText(nodes: readonly TableCellContentNode[]): string {
  return nodes.map(node => {
    if (node.type === "paragraph") return paragraphText(node);
    const deleted = deletedTableCells(node);
    return node.rows.map((row, r) => row.cells
      .filter((_, c) => !deleted?.[r]?.has(c))
      .map(cell => bodyText(cell.nodes))
      .join("\t")
    ).join("\n");
  }).join("\n");
}

/** Snapshots body text for inspection. No source parts are copied. Sensitive text must still be reviewed. */
export function createDocxTextCopy(model: DocModel) {
  const text = bodyText(model.nodes)
    .replace(/\r\n?/g, "\n")
    .replace(/[^\t\n\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, "\uFFFD");
  return {
    text,
    getDocxBytes(): Promise<ArrayBuffer> {
      const body = text.split("\n").map(line => {
        const runs = line.split("\t").map(value =>
          `<w:t xml:space="preserve">${escapeXmlText(value)}</w:t>`
        ).join("<w:tab/>");
        return `<w:p><w:r>${runs}</w:r></w:p>`;
      }).join("");
      const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:body>${body}</w:body></w:document>`;
      return packageToArrayBuffer(createMinimalDocxPackage(xml));
    },
  };
}
