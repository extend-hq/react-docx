import {
  sourceTableCells,
  tableCellBackgroundColor,
  xmlAttribute,
  type TableCellNode,
  type TableNode,
} from "@extend-ai/react-docx-doc-model";
import { deletedTableCells, type DocxBlockEntry, type DocxBlockIndex } from "./blocks";
import { inside } from "./revision-xml";
import type { DocxOp } from "./types";

type Shading = Extract<DocxOp, { op: "formatTableCells" }>;
type Cell = { row: number; column: number; cell: TableCellNode };
type CellSources = NonNullable<ReturnType<typeof sourceTableCells>>;
type Failure = (message: string) => Error;

export function cellBackground(table: TableNode, row: number, column: number) {
  const tr = table.rows[row]!;
  return tableCellBackgroundColor(tr.cells[column]!, tr);
}

function coordinates(ref: string) {
  const match = /^(?:r([1-9]\d*))?(?:c([1-9]\d*))?$/i.exec(ref);
  if (!match || !ref) return;
  return { row: Number(match[1] ?? 0), column: Number(match[2] ?? 0) };
}

/** Resolve the same one-based positions exposed by reads, skipping deleted cells. */
export function shadingCells(table: TableNode, range: string, invalid: Failure): Cell[] {
  const [start, end = start, extra] = range.split(":", 3);
  const from = range === "all" ? { row: 0, column: 0 } : coordinates(start!);
  const to = range === "all" ? from : coordinates(end!);
  if (
    !from ||
    !to ||
    extra !== undefined ||
    !!from.row !== !!to.row ||
    !!from.column !== !!to.column ||
    from.row > to.row ||
    from.column > to.column
  )
    throw invalid('Use "all", r1, c1, r1c1 or an inclusive range with matching endpoints.');
  const last = to.row || table.rows.length;
  if (last > table.rows.length) throw invalid("Row outside the table.");
  const deleted = deletedTableCells(table);
  const cells: Cell[] = [];
  for (let row = (from.row || 1) - 1; row < last; row++) {
    const tr = table.rows[row]!;
    let visible = 0;
    for (const [column, cell] of tr.cells.entries()) {
      if (deleted?.[row]?.has(column)) continue;
      visible++;
      if (!from.column || (visible >= from.column && visible <= to.column))
        cells.push({ row, column, cell });
    }
    if (visible < to.column) throw invalid("Column outside the table in row " + (row + 1) + ".");
  }
  if (!cells.length) throw invalid("The range contains no visible cells.");
  return cells;
}

const afterShading = new Set([
  "w:noWrap",
  "w:tcMar",
  "w:textDirection",
  "w:tcFitText",
  "w:vAlign",
  "w:hideMark",
  "w:headers",
  "w:cellIns",
  "w:cellDel",
  "w:cellMerge",
  "w:tcPrChange",
]);

function patchShading(
  rows: CellSources,
  xml: string,
  changes: Cell[],
  color: string | undefined,
  unsupported: Failure
) {
  const shd = color
    ? '<w:shd w:val="clear" w:color="auto" w:fill="' + color.slice(1) + '"/>'
    : '<w:shd w:val="nil" w:fill="auto"/>';
  let result = "",
    cursor = 0;
  for (const { row, column } of changes) {
    const { tc, props, children } = rows[row]![column]!;
    if (children.some((el) => el.tagName === "w:tcPrChange"))
      throw unsupported("The cell has a pending formatting revision. Leave it for review.");
    if (!props || props.selfClosing) {
      result +=
        xml.slice(cursor, props?.start ?? tc.openEnd) +
        (props ? inside(props, shd) : "<w:tcPr>" + shd + "</w:tcPr>");
      cursor = props?.end ?? tc.openEnd;
      continue;
    }
    const previous = children.find((el) => el.tagName === "w:shd");
    const at =
      previous?.start ??
      children.find((el) => afterShading.has(el.tagName))?.start ??
      props.closeStart;
    result += xml.slice(cursor, at) + shd;
    cursor = previous?.end ?? at;
  }
  return result + xml.slice(cursor);
}

export function shadeTable(
  table: TableNode,
  op: Shading,
  invalid: Failure,
  unsupported: Failure
): TableNode {
  const cells = shadingCells(table, op.range, invalid);
  const source = sourceTableCells(table);
  if (table.sourceXml && !source)
    throw unsupported("Cannot safely map the table cells to their original markup.");
  const color = op.backgroundColor === "none" ? undefined : op.backgroundColor.toUpperCase();
  const changes = cells.filter(({ row, column }) => {
    if (cellBackground(table, row, column)?.toUpperCase() !== color) return true;
    const shd = source?.[row]?.[column]?.children.find((el) => el.tagName === "w:shd");
    if (!shd) return false;
    const pattern = xmlAttribute(shd.openTag, "w:val");
    return (
      pattern !== "nil" &&
      (!!xmlAttribute(shd.openTag, "w:themeFill") || (pattern !== undefined && pattern !== "clear"))
    );
  });
  if (!changes.length) return table;
  const rows = table.rows.slice();
  for (const { row, column, cell } of changes) {
    const original = table.rows[row]!;
    if (rows[row] === original) rows[row] = { ...original, cells: original.cells.slice() };
    rows[row]!.cells[column] = {
      ...cell,
      style: { ...cell.style, backgroundColor: color, noShading: color ? undefined : true },
    };
  }
  const sourceXml = source && patchShading(source, table.sourceXml!, changes, color, unsupported);
  return { ...table, rows, sourceXml };
}

/** Keep enclosing source markup consistent with a nested table's updated cells. */
export function replaceNestedTable(
  index: DocxBlockIndex,
  entry: DocxBlockEntry,
  updated: TableNode,
  unsupported: Failure
): TableNode {
  if (!entry.parent) return updated;
  const parent = index.byId.get(entry.parent.table);
  const failure = () => unsupported("Cannot safely locate this nested table.");
  if (parent?.node.type !== "table") throw failure();
  const table = parent.node;
  const { rowIndex } = entry.parent;
  const row = table.rows[rowIndex]!;
  const column = row.cells.findIndex((cell) => cell.nodes.includes(entry.node));
  if (column < 0) throw failure();
  const cell = row.cells[column]!;
  const rows = table.rows.slice();
  const cells = row.cells.slice();
  rows[rowIndex] = { ...row, cells };
  cells[column] = { ...cell, nodes: cell.nodes.map((n) => (n === entry.node ? updated : n)) };
  let sourceXml = table.sourceXml;
  if (sourceXml) {
    const before = entry.node.sourceXml;
    if (!before || !updated.sourceXml) throw failure();
    const at = sourceXml.indexOf(before);
    if (at < 0 || at !== sourceXml.lastIndexOf(before)) throw failure();
    sourceXml = sourceXml.slice(0, at) + updated.sourceXml + sourceXml.slice(at + before.length);
  }
  return replaceNestedTable(index, parent, { ...table, rows, sourceXml }, unsupported);
}
