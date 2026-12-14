import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxAgent,
  diffDocxBlocks,
  openDocxAgentDocument,
  readDocx,
  type DocxAgentOptions,
} from "@extend-ai/react-docx/agent";
import { extractDocumentReview, type DocModel } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, table } from "./agent-fixtures";

const grid = table([
  ["Item", "Cost", "Date"],
  ["One", "2", ""],
  ["Two", "4", ""],
]);
const fill = (range: string, backgroundColor = "#22cc55", block = "body/0") =>
  ({ op: "formatTableCells", block, range, backgroundColor } as const);

async function setup(body = grid, options: DocxAgentOptions = {}) {
  const { pkg } = await loadDocx(body);
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const agent = createDocxAgent(store, options);
  return {
    store,
    agent,
    edit: (...ops: unknown[]) => agent.callTool("docx_edit", { ops }),
    xml: async () =>
      (await parseDocx(await store.getDocxBytes())).parts.get("word/document.xml")!.content,
    reopen: async () => (await openDocxAgentDocument(await store.getDocxBytes())).getModel(),
  };
}

function colors(model: DocModel) {
  const node = model.nodes[0]!;
  if (node.type !== "table") throw new Error("Missing table");
  return node.rows.map((row) =>
    row.cells.map((cell) => cell.style?.backgroundColor?.toUpperCase() ?? "-")
  );
}

describe("agent table cell shading", () => {
  it("shades all cells with one operation without touching other formatting", async () => {
    const marker = '<w:bookmarkStart w:id="1" w:name="title"/>';
    const title =
      '<w:p><w:pPr><w:shd w:fill="ABCDEF"/></w:pPr>' +
      marker +
      '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Item</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
    const body = grid
      .replace(p("Item"), title)
      .replace(
        "</w:tcPr>",
        '<w:tcBorders><w:top w:val="single"/></w:tcBorders><w:shd w:fill="445566" w:themeFill="accent1"/><w:noWrap/></w:tcPr>'
      )
      .replace('<w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>', "<w:tcPr/>")
      .replace('<w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>', "");
    const { agent, store, edit, xml, reopen } = await setup(body);
    const before = store.getModel();
    const id = readDocx(before).blocks[0]!.id;
    const result = await edit(fill("all", "#22cc55", id));
    expect(result.content[0]!.text).toBe("Applied 1 edit.");
    expect(result.structuredContent?.results).toMatchObject([
      { op: "formatTableCells", changed: [id] },
    ]);
    expect(diffDocxBlocks(before, store.getModel()).changed).toEqual([before.nodes[0]!.blockId]);
    expect(colors(before)[0]![0]).toBe("#445566");
    expect(colors(store.getModel()).flat()).toEqual(Array(9).fill("#22CC55"));
    const saved = await xml();
    expect(saved).toContain(title);
    expect(saved).not.toContain("themeFill=");
    expect(saved).toMatch(/<\/w:tcBorders><w:shd [^>]+\/><w:noWrap\/>/);
    expect(saved.match(/w:fill="22CC55"/g)).toHaveLength(9);
    expect(colors(await reopen())).toEqual(colors(store.getModel()));
    const read = await agent.callTool("docx_read", { formatting: true });
    expect(read.content[0]!.text).toMatch(
      /cellFill=#22CC55 .*backgroundColor=#ABCDEF .*highlight=yellow/i
    );
    const same = await edit(fill("all"));
    expect(same.structuredContent?.applied).toBe(false);
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(before);
    expect(store.redo()).toBe(true);
    expect(await xml()).toBe(saved);
  });

  it("composes row, column, rectangle, single-cell and clear operations in order", async () => {
    const { edit, store, reopen } = await setup();
    const result = await edit(
      fill("r1"),
      fill("C2", "#223344"),
      fill("r2c1:r3c2", "#123456"),
      fill("r2:r3", "#112233"),
      fill("c2:c3", "#334455"),
      fill("r2c2:r3c3", "#667788"),
      fill("r3c3", "none")
    );
    expect(result.structuredContent?.refused).toEqual([]);
    const expected = [
      ["#22CC55", "#334455", "#334455"],
      ["#112233", "#667788", "#667788"],
      ["#112233", "#667788", "-"],
    ];
    expect(colors(store.getModel())).toEqual(expected);
    expect(colors(await reopen())).toEqual(expected);
    expect(store.undo()).toBe(true);
    expect(colors(store.getModel()).flat()).toEqual(Array(9).fill("-"));
  });

  it.each(["apply", "propose"] as const)(
    "tracks cell properties independently of text in %s mode",
    async (edits) => {
      const body = grid.replace("</w:tcPr>", '<w:shd w:val="clear" w:fill="123456"/></w:tcPr>');
      const { agent, store, edit, xml, reopen } = await setup(body, {
        edits,
        trackChanges: { author: "Editor" },
      });
      const initial = store.getModel();
      const block = readDocx(initial).blocks[1]!.id;
      const result = await edit(
        { op: "replaceText", block, find: "Item", replace: "Product" },
        fill("r1c1", "none"),
        fill("r2c2")
      );
      expect(result.structuredContent?.refused).toEqual([]);
      const saved = await xml();
      expect(saved.match(/<w:tcPrChange /g)).toHaveLength(2);
      expect(saved).toMatch(
        /<w:tcPrChange [^>]*w:author="Editor"[^>]*><w:tcPr><w:tcW [^>]*\/><w:shd [^>]*w:fill="123456"/
      );
      expect(saved).toContain("<w:ins ");
      expect(saved).toContain("<w:del ");
      const model = await reopen();
      expect(colors(model)[0]![0]).toBe("-");
      expect(colors(model)[1]![1]).toBe("#22CC55");
      const review = await extractDocumentReview(model);
      expect(review.revisions.filter((r) => r.kind === "formatting")).toHaveLength(2);
      if (edits === "propose") {
        expect(store.getModel()).toBe(initial);
        const proposal = agent.getProposal()!;
        expect(proposal.getSnapshot().edits[1]).toMatchObject({
          label: "Change cell shading",
          after: "none",
        });
        expect(colors(proposal.preview)).toEqual(colors(model));
        expect(proposal.accept({ only: [2] }).ok).toBe(true);
        expect(await xml()).not.toContain("tcPrChange");
        expect(colors(await reopen())[0]![0]).toBe("#123456");
        expect(colors(await reopen())[1]![1]).toBe("#22CC55");
      }
      expect(store.undo()).toBe(true);
      expect(store.getModel()).toBe(initial);
    }
  );

  it("protects a proposal against changes between mixed sets of colors", async () => {
    const body = grid.replace("</w:tcPr>", '<w:shd w:fill="FFFF00"/></w:tcPr>');
    const { agent, store, edit, xml } = await setup(body, { edits: "propose" });
    await edit(fill("all"));
    const proposal = agent.getProposal()!;
    expect(proposal.getSnapshot().edits[0]?.before).toBe("Mixed");
    await createDocxAgent(store).callTool("docx_edit", { ops: [fill("r3c3", "#445566")] });
    expect(proposal.accept().ok).toBe(false);
    proposal.discard();
    expect(await xml()).not.toContain("22CC55");
  });

  it("preserves hidden rows, deleted cells and existing revisions inside cells", async () => {
    const hiddenRow = '<w:tr><w:trPr><w:del w:id="1" w:author="A"/></w:trPr>';
    const hiddenCell = '<w:cellDel w:id="2" w:author="A"/>';
    const insertion = '<w:ins w:id="3" w:author="A"><w:r><w:t>2</w:t></w:r></w:ins>';
    const body = grid
      .replace("<w:tr>", hiddenRow)
      .replace("</w:tcPr>" + p("One"), hiddenCell + "</w:tcPr>" + p("One"))
      .replace(p("2"), "<w:p>" + insertion + "</w:p>");
    const { edit, xml, reopen } = await setup(body);
    const result = await edit(fill("r1c1"));
    expect(result.structuredContent?.refused).toEqual([]);
    const saved = await xml();
    expect(saved).toContain(hiddenRow);
    expect(saved).toContain(hiddenCell);
    expect(saved).toContain(insertion);
    expect(saved.match(/<w:shd /g)).toHaveLength(1);
    const read = readDocx(await reopen(), { formatting: true });
    expect(read.text).toMatch(/r1c1 \[.*cellFill=#22CC55.*\] 2/i);
  });

  it("targets nested tables and tables inserted without source markup", async () => {
    const body = grid.replace(p("One"), table([["Inner"]]) + p("One"));
    const { store, edit, reopen, xml } = await setup(body);
    const blocks = readDocx(store.getModel()).blocks;
    const nested = blocks.find((b) => b.type === "table" && b.cell)!;
    const result = await edit(fill("all", "#001122", nested.id), {
      op: "insertTable",
      rows: [["New"]],
    });
    const added = (result.structuredContent?.results as { created: string[] }[])[1]!.created[0]!;
    await edit(fill("all", "#224466", added));
    const saved = await xml();
    expect(saved.match(/<w:shd /g)).toHaveLength(2);
    const text = readDocx(await reopen(), { formatting: true }).text;
    expect(text).toMatch(/cellFill=#001122.*\] Inner/);
    expect(text).toMatch(/cellFill=#224466.*\] New/);
  });

  it("refuses unsafe cells and invalid targets without a wider edit", async () => {
    const { model } = await loadDocx(grid);
    for (const range of [
      "",
      "r0",
      "c4",
      "r4",
      "r1c2:r1c1",
      "r1:c2",
      "r2c1:",
      "r1:r2:r3",
      "r2c4",
      "r-2",
    ]) {
      expect(applyDocxOps(model, [fill(range)])).toMatchObject({
        ok: false,
        error: { code: "invalid_op" },
      });
    }
    for (const op of [
      fill("all", "green"),
      fill("all", "#00FF00", "body/0/row/0/cell/0/0"),
      { ...fill("all"), range: undefined },
      { ...fill("all"), backgroundColor: null },
    ])
      expect(applyDocxOps(model, [op]).ok).toBe(false);
    const prior = '<w:tcPrChange w:id="6" w:author="Other"><w:tcPr/></w:tcPrChange>';
    const { store, edit } = await setup(grid.replace("</w:tcPr>", prior + "</w:tcPr>"));
    expect((await edit(fill("all"))).isError).toBe(true);
    expect(store.canUndo()).toBe(false);
  });

  it("overrides inherited shading and retains explicit no-fill on reopening", async () => {
    const body = grid.replace(
      "<w:tblPr>",
      '<w:tblPr><w:tblStyle w:val="Header"/><w:tblLook w:firstRow="1"/>'
    );
    const styles =
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="table" w:styleId="Header"><w:tblStylePr w:type="firstRow">' +
      '<w:tcPr><w:shd w:val="clear" w:fill="AAEECC"/></w:tcPr></w:tblStylePr></w:style></w:styles>';
    const { pkg } = await loadDocx(body, {
      parts: { "word/styles.xml": styles },
      relationships: [["rId1", "styles", "styles.xml"]],
      contentTypes: [["word/styles.xml", "styles"]],
    });
    const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    expect(colors(store.getModel())[0]).toEqual(Array(3).fill("#AAEECC"));
    const agent = createDocxAgent(store, { trackChanges: true });
    await agent.callTool("docx_edit", { ops: [fill("r1c1", "none"), fill("r1c2")] });
    const reopened = await openDocxAgentDocument(await store.getDocxBytes());
    expect(colors(reopened.getModel())[0]).toEqual(["-", "#22CC55", "#AAEECC"]);
    expect(colors(store.getModel())).toEqual(colors(reopened.getModel()));
  });

  it("revises a previous fill without nesting or losing the original cell properties", async () => {
    const { edit, xml, reopen } = await setup(grid, { trackChanges: true });
    await edit(fill("r1"));
    const next = await edit(fill("r1c1", "#112244"));
    expect(next.isError, next.content[0]!.text).toBeFalsy();
    expect(colors(await reopen())[0]).toEqual(["#112244", "#22CC55", "#22CC55"]);
    expect((await xml()).match(/<w:tcPrChange /g)).toHaveLength(3);
  });

  it("coalesces proposed fills on either side of a text change", async () => {
    const { store, edit, xml, reopen } = await setup(grid, { edits: "propose" });
    const block = readDocx(store.getModel()).blocks[1]!.id;
    await edit(fill("r1c1"));
    await edit({ op: "replaceText", block, find: "Item", replace: "Product" });
    await edit(fill("r1c1", "#112244"));
    const saved = await xml();
    expect(saved.match(/<w:tcPrChange /g)).toHaveLength(1);
    expect(saved).toContain("Product");
    expect(colors(await reopen())[0]![0]).toBe("#112244");
  });

  it("locates tables with compact reads and carries table IDs into page and cursor reads", async () => {
    const { agent, store, edit } = await setup(grid + p("Outside") + table([["Last"]]), {
      getPage: () => ({
        totalPages: 2,
        ranges: [{ block: "body/0/row/1/cell/0/0", start: 0, end: 3 }],
      }),
    });
    const first = await agent.callTool("docx_read", { tables: true, limit: 1 });
    const block = readDocx(store.getModel()).blocks[0]!.id;
    expect(first.content[0]!.text).toContain(`[${block} table 3x3] "Item | Cost | Date"`);
    expect(first.content[0]!.text).not.toContain("Outside");
    const second = await agent.callTool("docx_read", {
      tables: true,
      from: first.structuredContent?.next,
    });
    expect(second.content[0]!.text).toContain("Last");
    expect(second.structuredContent?.next).toBeUndefined();
    const page = await agent.callTool("docx_read", { page: 2 });
    expect(page.content[0]!.text).toContain(`table=${block}`);
    expect(page.content[0]!.text).toContain("r2c1");
    await edit(fill("r2c1", "#AA22FF", block));
    const from = readDocx(store.getModel()).blocks[4]!.id;
    const part = await agent.callTool("docx_read", { from, limit: 1, formatting: true });
    expect(part.content[0]!.text).toContain(`table=${block} cellFill=#AA22FF`);
    expect(part.structuredContent?.blocks).toHaveLength(1);
    expect(part.structuredContent?.next).toBeDefined();
    const find = await agent.callTool("docx_find", { query: "t", limit: 1 });
    expect(find.structuredContent?.matches).toHaveLength(1);
    expect(find.structuredContent?.total).toBeGreaterThan(1);
    for (const limit of [0, -1, 1.5, "10"]) {
      expect((await agent.callTool("docx_read", { limit })).isError).toBe(true);
      expect((await agent.callTool("docx_find", { query: "t", limit })).isError).toBe(true);
    }
  });

  it("keeps formatting reports short while retaining refusals and structured change details", async () => {
    const { edit } = await setup(p("First paragraph") + p("Second paragraph") + grid);
    const result = await edit(
      { op: "formatText", block: "body/0", style: { bold: true } },
      { op: "setParagraphStyle", block: "body/1", align: "center" },
      fill("r1", "#005544", "body/2"),
      fill("c5", "#005544", "body/2")
    );
    expect(result.structuredContent?.touched).toHaveLength(3);
    expect(result.structuredContent?.refused).toMatchObject([{ index: 3, code: "invalid_op" }]);
    const text = result.content[0]!.text;
    expect(text).toContain("Applied 3 of 4 edits");
    expect(text).toContain("Edit 4");
    expect(text).not.toContain("paragraph");
  });

  it("advertises and enforces the operation allowlist", async () => {
    const { agent, edit } = await setup(grid, { operations: ["formatTableCells"] });
    const tool = agent.tools.find((t) => t.name === "docx_edit")!;
    expect(Object.keys(tool.inputSchema.properties!.ops!.items!.properties!).sort()).toEqual([
      "backgroundColor",
      "block",
      "op",
      "range",
    ]);
    expect(tool.description).toContain("formatTableCells");
    expect(tool.description).not.toContain("formatText");
    expect((await edit(fill("c1"))).isError).toBeFalsy();
    const restricted = await setup(grid, { operations: ["formatText"], streaming: true });
    expect((await restricted.edit(fill("all"))).isError).toBe(true);
    restricted.agent.stream?.settle();
    expect(restricted.store.canUndo()).toBe(false);
  });
});
