import type {
  DocModel,
  ParagraphNode,
  TableCellContentNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import { xmlTree } from "./revision-xml";
import type { DocxBlockId } from "./types";

export interface DocxBlockEntry {
  /** The block's id, or "" for a node that was never given one. */
  id: DocxBlockId;
  node: ParagraphNode | TableNode;
  /** Index in `model.nodes` of the body block that is, or contains, this one. */
  bodyIndex: number;
  /** 0 in the body, 1 inside a table, 2 inside a table in a table. */
  depth: number;
  /** Where the block sits in the table directly containing it. */
  parent?: { table: DocxBlockId; rowIndex: number; cellIndex: number };
  /**
   * How the edit functions address a paragraph inside a body-level table: the
   * row and cell of that table, then the paragraph's position among all the
   * paragraphs in the cell, nested tables included.
   */
  cellPath?: { rowIndex: number; cellIndex: number; paragraphIndex: number };
}

export interface DocxBlockIndex {
  /** Every paragraph and table of the body, in document order. */
  entries: DocxBlockEntry[];
  byId: Map<DocxBlockId, DocxBlockEntry>;
  /** The start that body block ids share, which short ids leave off. */
  prefix: string;
  /**
   * A few characters that stand for this copy of the file in short ids, taken
   * from the hash its ids start with. A copy that is saved and opened again
   * has another hash and so another tag, which is what makes an id from the
   * earlier copy name nothing instead of naming whatever block now sits at
   * that position. Empty for a document whose ids carry no hash.
   */
  tag: string;
}

const BODY_ID = /^(.*\/)body\/\d+$/;
const BODY = "body/";
const HASH_START = /^docx:([0-9a-f]{3})/;
const TAGGED = /^[0-9a-f]{3}\//;

export function deletedTableCells(table: TableNode) {
  if (!table.sourceXml?.includes("<w:cellDel")) return;
  const tree = xmlTree(table.sourceXml);
  const rows = tree
    .children(tree.root)
    .filter(
      (r) =>
        r.tagName === "w:tr" &&
        !tree
          .children(r)
          .some(
            (p) =>
              p.tagName === "w:trPr" &&
              tree.children(p).some((change) => change.tagName === "w:del")
          )
    );
  if (rows.length !== table.rows.length) return;
  return rows.map((r, i) => {
    const cells = tree.children(r).filter((c) => c.tagName === "w:tc");
    if (cells.length !== table.rows[i]!.cells.length) return new Set<number>();
    return new Set(
      cells.flatMap((c, j) =>
        tree
          .children(c)
          .some(
            (p) =>
              p.tagName === "w:tcPr" &&
              tree.children(p).some((change) => change.tagName === "w:cellDel")
          )
          ? [j]
          : []
      )
    );
  });
}

export function indexDocxBlocks(model: DocModel): DocxBlockIndex {
  const entries: DocxBlockEntry[] = [];
  const byId = new Map<DocxBlockId, DocxBlockEntry>();
  let prefix: string | undefined;

  const add = (entry: DocxBlockEntry): void => {
    entries.push(entry);
    if (entry.id && !byId.has(entry.id)) {
      byId.set(entry.id, entry);
    }
  };

  model.nodes.forEach((node, bodyIndex) => {
    const id = node.blockId ?? "";
    prefix ??= BODY_ID.exec(id)?.[1];
    add({ id, node, bodyIndex, depth: 0 });
    if (node.type !== "table") {
      return;
    }

    const deleted=deletedTableCells(node);
    node.rows.forEach((row, rowIndex) => {
      let column = 0;
      row.cells.forEach((cell, cellIndex) => {
        if (deleted?.[rowIndex]?.has(cellIndex)) return;
        let paragraphIndex = 0;
        const visit = (
          nodes: TableCellContentNode[],
          depth: number,
          parent: NonNullable<DocxBlockEntry["parent"]>
        ): void => {
          for (const child of nodes) {
            const childId = child.blockId ?? "";
            if (child.type === "paragraph") {
              add({
                id: childId,
                node: child,
                bodyIndex,
                depth,
                parent,
                cellPath: { rowIndex, cellIndex, paragraphIndex },
              });
              paragraphIndex += 1;
              continue;
            }
            add({ id: childId, node: child, bodyIndex, depth, parent });
            child.rows.forEach((childRow, childRowIndex) => {
              childRow.cells.forEach((childCell, childCellIndex) => {
                visit(childCell.nodes, depth + 1, {
                  table: childId,
                  rowIndex: childRowIndex,
                  cellIndex: childCellIndex,
                });
              });
            });
          }
        };
        visit(cell.nodes, 1, { table: id, rowIndex, cellIndex: column++ });
      });
    });
  });

  return {
    entries,
    byId,
    prefix: prefix ?? "",
    tag: HASH_START.exec(prefix ?? "")?.[1] ?? "",
  };
}

/**
 * Finds a block by its full id or by its short form. The path under the
 * document's prefix, such as "body/12", is accepted as well, for code that
 * has the model in hand and knows which copy it is talking about.
 */
export function findDocxBlock(
  index: DocxBlockIndex,
  ref: DocxBlockId
): DocxBlockEntry | undefined {
  const exact = index.byId.get(ref);
  if (exact) {
    return exact;
  }
  if (index.tag && ref.startsWith(`${index.tag}/`)) {
    const rest = ref.slice(index.tag.length + 1);
    return index.byId.get(index.prefix + BODY + rest) ?? index.byId.get(rest);
  }
  return index.byId.get(index.prefix + ref);
}

/**
 * The id as a model should see it: the tag of this copy of the file, then
 * the block's place in it, such as "7f2/12". A block added since the file was
 * opened keeps the id it was given: "7f2/b5".
 */
export function shortDocxBlockId(
  index: DocxBlockIndex,
  id: DocxBlockId
): DocxBlockId {
  if (!index.tag) {
    return index.prefix && id.startsWith(index.prefix)
      ? id.slice(index.prefix.length)
      : id;
  }
  if (TAGGED.test(id)) {
    // Already short: an id a caller passed in and got back in an error.
    return id;
  }
  const body = index.prefix + BODY;
  return `${index.tag}/${id.startsWith(body) ? id.slice(body.length) : id}`;
}

/** Whether a short id was handed out for another copy of the file. */
export function isStaleDocxBlockId(
  index: DocxBlockIndex,
  ref: DocxBlockId
): boolean {
  return (
    index.tag !== "" && TAGGED.test(ref) && !ref.startsWith(`${index.tag}/`)
  );
}

/**
 * The paragraph the edit functions reach through a `cellPath`. Walks the cell
 * in the same order they do.
 */
export function paragraphAtCellPath(
  model: DocModel,
  bodyIndex: number,
  path: NonNullable<DocxBlockEntry["cellPath"]>
): ParagraphNode | undefined {
  const table = model.nodes[bodyIndex];
  if (!table || table.type !== "table") {
    return undefined;
  }
  const cell = table.rows[path.rowIndex]?.cells[path.cellIndex];
  if (!cell) {
    return undefined;
  }
  let cursor = 0;
  const visit = (nodes: TableCellContentNode[]): ParagraphNode | undefined => {
    for (const node of nodes) {
      if (node.type === "paragraph") {
        if (cursor === path.paragraphIndex) {
          return node;
        }
        cursor += 1;
        continue;
      }
      for (const row of node.rows) {
        for (const nested of row.cells) {
          const found = visit(nested.nodes);
          if (found) {
            return found;
          }
        }
      }
    }
    return undefined;
  };
  return visit(cell.nodes);
}
