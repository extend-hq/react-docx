import type {
  DocModel,
  DocNode,
  ParagraphNode,
  TableCellContentNode,
  TableNode,
} from "@extend-ai/react-docx-doc-model";
import { sourceTableCells } from "@extend-ai/react-docx-doc-model";
import type { DocxBlockId } from "./types";

export const DOCX_STORIES = ["body", "header", "footer", "footnote", "endnote", "textBox", "all"] as const;
export type DocxStory = typeof DOCX_STORIES[number];
type SideStory = Exclude<DocxStory, "body" | "all">;

export interface DocxStoryLocation {
  story: SideStory;
  section?: number;
  /** Linked sections share a single editable part. */
  sections?: number[];
  variant?: string;
  noteId?: number;
}

export interface DocxStorySource {
  location: DocxStoryLocation;
  key: string;
  nodes: DocNode[];
  textBox?: { parent?: DocxStorySource; paragraph: ParagraphNode; childIndex: number };
}

export interface DocxBlockEntry {
  /** When present, bodyIndex is relative to these nodes. */
  story?: DocxStorySource;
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
  /** Every paragraph and table of the selected stories, in document order. */
  entries: DocxBlockEntry[];
  byId: Map<DocxBlockId, DocxBlockEntry>;
  /** Ambiguous shortened paths are deliberately left unresolved. */
  storyAliases?: Map<DocxBlockId, DocxBlockEntry | undefined>;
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

/** Local ids need only be unique within their own story. */
export function storyBlockId(story: SideStory, key: string, id: string): string {
  return `story/${story}/${encodeURIComponent(key)}/${id}`;
}

export function localStoryBlockId(story: SideStory, key: string, id: string): string | undefined {
  const prefix = storyBlockId(story, key, "");
  return id.startsWith(prefix) ? id.slice(prefix.length) : undefined;
}

export function storyOfBlock(id: string): SideStory | undefined {
  return /^(?:[0-9a-f]{3}\/)?story\/(header|footer|footnote|endnote|textBox)\//.exec(id)?.[1] as SideStory | undefined;
}

function storyAlias(id: string): string {
  const match = /^story\/(\w+)\/([^/]+)\/docx:[^/]+\/(.+)$/.exec(id);
  if (!match) return id;
  const [, kind, key, path] = match;
  const local = /\/((?:\d+)(?:\/row\/\d+\/cell\/\d+\/\d+)*)$/.exec(path)?.[1];
  return local ? `story/${kind}/${key.replace(/^docx%3A[0-9a-f]+%2F/, "")}/${local}` : id;
}

function* textBoxes(nodes: DocNode[], parent?: DocxStorySource): Generator<DocxStorySource> {
  for (const node of nodes) {
    if (node.type === "table") {
      for (const row of node.rows) {
        for (const cell of row.cells) yield* textBoxes(cell.nodes, parent);
      }
      continue;
    }
    for (const [childIndex, child] of node.children.entries()) {
      if (child.type !== "image" || !child.contentNodes?.length) continue;
      const id = child.blockId ?? `${node.blockId}/child/${childIndex}`;
      const key = parent ? storyBlockId(parent.location.story, parent.key, id) : id;
      const box: DocxStorySource = {
        location: { ...parent?.location, story: "textBox" },
        key,
        nodes: child.contentNodes,
        textBox: { parent, paragraph: node, childIndex },
      };
      yield box;
      yield* textBoxes(box.nodes, box);
    }
  }
}

export function* sideStories(model: DocModel, filter: DocxStory = "all"): Generator<DocxStorySource> {
  const { metadata } = model;
  for (const story of ["header", "footer"] as const) {
    if (filter !== "all" && filter !== "textBox" && filter !== story) continue;
    const prop = story === "header" ? "headerSections" : "footerSections";
    const parts = new Map<string, DocxStorySource>();
    for (const part of metadata[prop]) {
      parts.set(part.partName, {
        key: part.partName, nodes: part.nodes, location: { story, variant: part.referenceType ?? "default" },
      });
    }
    const inherited = new Map<string, DocxStorySource>();
    metadata.sections?.forEach((section, i) => {
      for (const part of section[prop]) {
        const source: DocxStorySource = parts.get(part.partName) ?? {
          key: part.partName, nodes: part.nodes, location: { story },
        };
        const variant = part.referenceType ?? source.location.variant ?? "default";
        if (!source.location.section) source.location.variant = variant;
        inherited.set(variant, source);
        parts.set(part.partName, source);
      }
      for (const source of inherited.values()) {
        const info = source.location;
        if (!info.section) info.section = i + 1;
        else if (info.section !== i + 1) {
          const sections = info.sections ??= [info.section];
          if (sections.at(-1) !== i + 1) sections.push(i + 1);
        }
      }
    });
    for (const part of parts.values()) {
      if (!metadata.sections?.length) part.location.section = 1;
      yield part;
    }
  }
  for (const story of ["footnote", "endnote"] as const) {
    if (filter !== "all" && filter !== "textBox" && filter !== story) continue;
    for (const note of metadata[story === "footnote" ? "footnotes" : "endnotes"] ?? []) {
      if (note.id < 0) continue;
      yield {
        key: String(note.id),
        location: { story, noteId: note.id },
        nodes: note.nodes?.length ? note.nodes : [{
          type: "paragraph", blockId: "text", children: [{ type: "text", text: note.text }],
        }],
      };
    }
  }
}

export function deletedTableCells(table: TableNode) {
  if (!table.sourceXml?.includes("<w:cellDel")) return;
  return sourceTableCells(table)?.map(row => new Set(
    row.flatMap(({ children }, i) => children.some(el => el.tagName === "w:cellDel") ? [i] : [])
  ));
}

export function indexDocxBlocks(model: DocModel, story: DocxStory = "body"): DocxBlockIndex {
  if (story !== "body" && !DOCX_STORIES.includes(story)) throw new RangeError("Unknown document story.");
  const entries: DocxBlockEntry[] = [];
  const byId = new Map<DocxBlockId, DocxBlockEntry>();
  let storyAliases: DocxBlockIndex["storyAliases"];
  let prefix: string | undefined;

  const add = (entry: DocxBlockEntry): void => {
    entries.push(entry);
    if (entry.id && !byId.has(entry.id)) {
      byId.set(entry.id, entry);
    }
  };

  function visitBlock(node: DocNode, bodyIndex: number) {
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
  }

  if (story === "body" || story === "all") model.nodes.forEach(visitBlock);
  else {
    for (const node of model.nodes) {
      prefix = BODY_ID.exec(node.blockId ?? "")?.[1];
      if (prefix) break;
    }
  }

  const include = (source: DocxStorySource) => {
    const inner = indexDocxBlocks({ ...model, nodes: source.nodes });
    const qualify = (id: string) => storyBlockId(source.location.story, source.key, id);
    for (const entry of inner.entries) {
      entry.story = source;
      entry.id = qualify(entry.id);
      if (entry.parent) entry.parent = { ...entry.parent, table: qualify(entry.parent.table) };
      const alias = storyAlias(entry.id);
      if (alias !== entry.id) {
        storyAliases ??= new Map();
        storyAliases.set(alias, storyAliases.has(alias) ? undefined : entry);
      }
      add(entry);
    }
  };
  if (story !== "body") {
    const boxes = story === "all" || story === "textBox";
    for (const source of sideStories(model, story)) {
      if (story !== "textBox") include(source);
      if (boxes) for (const box of textBoxes(source.nodes, source)) include(box);
    }
    if (boxes) for (const box of textBoxes(model.nodes)) include(box);
  }

  return {
    entries,
    byId,
    ...(storyAliases && { storyAliases }),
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
    if (rest.startsWith("story/")) return index.byId.get(rest) ?? index.storyAliases?.get(rest);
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
  if (id.startsWith("story/")) {
    const alias = storyAlias(id);
    const ambiguous = alias !== id && (index.byId.has(alias) ||
      (index.storyAliases?.has(alias) && index.storyAliases.get(alias)?.id !== id));
    return `${index.tag}/${ambiguous ? id : alias}`;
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
