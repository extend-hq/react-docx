import type { TableCellNode, TableNode, TableRowNode } from "./types";
import { scanBalancedXml, xmlAttribute, type XmlElementRange } from "./xml";

/** Direct cell properties in model order, excluding deleted rows and nested tables. */
export function sourceTableCells(table: TableNode) {
  if (!table.sourceXml) return;
  const scan = scanBalancedXml(table.sourceXml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== "w:tbl") return;
  const children = new Map<number, XmlElementRange[]>();
  for (const el of scan.elements) {
    if (el.parentStart === undefined) continue;
    const group = children.get(el.parentStart);
    if (group) group.push(el);
    else children.set(el.parentStart, [el]);
  }
  const direct = (el: XmlElementRange) => children.get(el.start) ?? [];
  const rows = direct(root).filter(
    (row) =>
      row.tagName === "w:tr" &&
      !direct(row).some(
        (props) => props.tagName === "w:trPr" && direct(props).some((el) => el.tagName === "w:del")
      )
  );
  if (rows.length !== table.rows.length) return;
  const cells = rows.map((row) =>
    direct(row)
      .filter((el) => el.tagName === "w:tc")
      .map((tc) => {
        const props = direct(tc).find((el) => el.tagName === "w:tcPr");
        return { tc, props, children: props ? direct(props) : [] };
      })
  );
  if (cells.some((row, i) => row.length !== table.rows[i]!.cells.length)) return;
  return cells;
}

/** An explicit nil overrides inherited cell and row fills. */
export function normalizeCellShading(table: TableNode) {
  if (!table.sourceXml || !/<w:shd\b[^>]*\bw:val\s*=\s*["']nil["']/.test(table.sourceXml)) return;
  sourceTableCells(table)?.forEach((row, r) =>
    row.forEach(({ children }, c) => {
      const shading = children.find((el) => el.tagName === "w:shd");
      if (shading && xmlAttribute(shading.openTag, "w:val") === "nil") {
        const cell = table.rows[r]!.cells[c]!;
        cell.style = { ...cell.style, backgroundColor: undefined, noShading: true };
      }
    })
  );
}

export function tableCellBackgroundColor(
  cell: TableCellNode,
  row: TableRowNode,
  merged?: TableCellNode
) {
  if (cell.style?.backgroundColor || cell.style?.noShading) return cell.style.backgroundColor;
  if (merged?.style?.backgroundColor || merged?.style?.noShading)
    return merged.style.backgroundColor;
  return row.style?.backgroundColor;
}
