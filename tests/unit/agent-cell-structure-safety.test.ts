import { describe, expect, it } from "vitest";
import { applyDocxOps, indexDocxBlocks, shortDocxBlockId } from "@extend-ai/react-docx-agent";
import { loadDocx, p, savedBody, table } from "./agent-fixtures";

const cell = "body/0/row/0/cell/0/0";
const adjacent = "body/0/row/0/cell/1/0";
const insert = (after: string) => ({ op: "insertParagraphs", after, paragraphs: [{ text: "Added" }] });

describe("cell block safety", () => {
  it("keeps a trailing paragraph and refuses joins across cell boundaries", async () => {
    const { model } = await loadDocx(table([["A", "B"]]) + p("C"));
    for (const op of [
      { op: "deleteBlock", block: cell },
      { op: "insertTable", after: cell, rows: [["nested"]] },
      { op: "joinParagraphs", block: cell, next: adjacent },
      { op: "joinParagraphs", block: adjacent, next: "body/1" },
    ]) {
      expect(applyDocxOps(model, [op])).toMatchObject({
        ok: false, error: { code: "unsupported_target" },
      });
    }
  });

  it("checks pinned ids against the entire document and rejects stale short ids", async () => {
    const { model } = await loadDocx(table([["A", "B"]]) + p("C"));
    const index = indexDocxBlocks(model);
    const ids = index.entries.map(entry => entry.id);
    for (const id of [ids[0], ids[2], ids[3]]) {
      expect(applyDocxOps(model, [{ ...insert(cell), ids: [id] }])).toMatchObject({
        ok: false, error: { code: "invalid_op" },
      });
    }
    const tag = index.tag === "abc" ? "def" : "abc";
    const stale = shortDocxBlockId(index, ids[1]!).replace(/^[\da-f]{3}\//, tag + "/");
    expect(applyDocxOps(model, [insert(stale)])).toMatchObject({
      ok: false, error: { code: "block_not_found" },
    });
  });

  it("does not split, join or delete across an open bookmark", async () => {
    const start = p("A B").replace("<w:p>", '<w:p><w:bookmarkStart w:id="7" w:name="range"/>');
    const end = p("C").replace("</w:p>", '<w:bookmarkEnd w:id="7"/></w:p>');
    const { model, pkg } = await loadDocx(table([[start + end]]));
    const before = await savedBody(model, pkg);
    for (const op of [
      { op: "deleteBlock", block: cell },
      { op: "splitParagraph", block: cell, find: "B" },
      { op: "joinParagraphs", block: cell, next: "body/0/row/0/cell/0/1" },
    ]) {
      expect(applyDocxOps(model, [op])).toMatchObject({
        ok: false, error: { code: "protected_content", protected: ["bookmark"] },
      });
    }
    expect(await savedBody(model, pkg)).toBe(before);
  });

  it("cannot insert into deleted cells or vertical merge continuations", async () => {
    const body = table([["A", "B"], ["", "D"]])
      .replace("</w:tcPr>" + p("A"), '<w:vMerge w:val="restart"/></w:tcPr>' + p("A"))
      .replace("</w:tcPr>" + p(""), "<w:vMerge/></w:tcPr>" + p(""))
      .replace("</w:tcPr>" + p("B"), '<w:cellDel w:id="1" w:author="A"/></w:tcPr>' + p("B"));
    const { model } = await loadDocx(body);
    const grid = model.nodes[0]!;
    if (grid.type !== "table") throw new Error("Expected a table");
    const deleted = grid.rows[0]!.cells[1]!.nodes[0]!.blockId!;
    const continuation = grid.rows[1]!.cells[0]!.nodes[0]!.blockId!;
    expect(applyDocxOps(model, [insert(deleted)])).toMatchObject({
      ok: false, error: { code: "block_not_found" },
    });
    expect(applyDocxOps(model, [insert(continuation)])).toMatchObject({
      ok: false, error: { code: "unsupported_target" },
    });
  });
});
