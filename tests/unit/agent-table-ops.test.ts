import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxAgent,
  openDocxAgentDocument,
  readDocx,
  type DocxAgentOptions,
  type DocxOp,
} from "@extend-ai/react-docx/agent";
import { collectDuplicateDocModelBlockIds, type DocModel } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, reopen, table } from "./agent-fixtures";

const block = "body/0";
const grid = table([
  ["A", "B", "C"],
  ["D", "E", "F"],
  ["G", "H", "I"],
]);
function first(model: DocModel) {
  const node = model.nodes[0]!;
  if (node.type !== "table") throw new Error("Expected a table.");
  return node;
}
function run(model: DocModel, ...ops: DocxOp[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result;
}
function text(model: DocModel) {
  return first(model).rows.map((row) =>
    row.cells.map((cell) =>
      cell.nodes
        .map((node) =>
          node.type === "table"
            ? "*"
            : node.children.map((run) => (run.type === "text" ? run.text : "")).join("")
        )
        .join("/")
    )
  );
}
async function setup(body = grid, options: DocxAgentOptions = {}) {
  const { pkg } = await loadDocx(body);
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const agent = createDocxAgent(store, options);
  return {
    store,
    agent,
    edit: (...ops: unknown[]) => agent.callTool("docx_edit", { ops }),
    xml: async () => (await parseDocx(await store.getDocxBytes())).parts.get("word/document.xml")!.content,
    reopen: async () => (await openDocxAgentDocument(await store.getDocxBytes())).getModel(),
  };
}

const rowEdit = {
  op: "formatTableRows",
  block,
  range: "r1",
  table: { heightTwips: 500, heightRule: "exact", isHeader: true, cantSplit: true },
} as const;
const columnEdit = {
  op: "formatTableColumns",
  block,
  range: "c2:c3",
  table: { columnWidthsTwips: [1500, 2500] },
} satisfies DocxOp;
const tableEdit = {
  op: "formatTable",
  block,
  table: {
    alignment: "center",
    cellMarginTwips: { rightTwips: 80 },
    cellSpacingTwips: 20,
    borders: { insideH: { type: "double", color: "#BB6622", sizeEighthPt: 8 } },
  },
} as const;
const cellEdit = {
  op: "setTableCellStyle",
  block,
  range: "r1c1:r2c2",
  table: {
    verticalAlign: "center",
    textDirection: "btLr",
    marginTwips: { bottomTwips: 50 },
    noWrap: true,
    borders: { bottom: { type: "single", color: "#224466", sizeEighthPt: 12 } },
  },
} as const;
const merge = { op: "mergeTableCells", block, range: "r1c1:r2c2" } as const;
const split = { op: "splitTableCell", block, range: "r1c1" } as const;

describe("table editing", () => {
  it("inserts a visible grid and preserves its widths and styling on reopen", async () => {
    for (const operation of [
      { op: "insertTable", before: block, rows: [["A", "B"], ["C", "D"]] },
      { op: "insertHtml", before: block, rich: { html: "<table><tr><td>A</td><td>B</td></tr></table>" } },
    ]) {
      const ctx = await setup(p("End"));
      const edit = await ctx.edit(operation);
      expect(edit.structuredContent?.refused, edit.content[0]!.text).toEqual([]);
      for (const model of [ctx.store.getModel(), await ctx.reopen()]) {
        const t = first(model);
        for (const edge of ["top", "right", "bottom", "left", "insideH", "insideV"] as const)
          expect(t.style?.borders?.[edge]).toMatchObject({ type: "single", sizeEighthPt: 4 });
        expect(t.style?.preferredWidth).toEqual({ type: "pct", value: 100 });
        expect(t.rows[0]!.cells[0]!.style?.preferredWidth).toEqual({ type: "pct", value: 50 });
      }
      const read = await ctx.agent.callTool("docx_read", { tables: true, formatting: true });
      expect(read.content[0]!.text).toContain("insideV");
      expect(read.content[0]!.text).toContain("single/0.5pt");
      expect(await ctx.xml()).toContain("<w:tblBorders>");
    }
  });

  it("sets all borders with per-edge overrides on insert and existing tables", async () => {
    const ctx = await setup(p("End"));
    const borders = {
      all: { type: "dotted", color: "#cc6622", sizeEighthPt: 12 },
      insideV: { type: "double" },
    };
    const result = await ctx.edit({ op: "insertTable", before: block, rows: [["A", "B"]], table: { borders } });
    expect(result.structuredContent?.refused, result.content[0]!.text).toEqual([]);
    const t = first(await ctx.reopen());
    expect(t.style?.borders?.insideV?.type).toEqual("double");
    expect(t.style?.borders?.insideH).toMatchObject({ type: "dotted", color: "#CC6622", sizeEighthPt: 12 });
    expect(await ctx.xml()).not.toContain("<w:all");
    const existing = await setup();
    expect(first(existing.store.getModel()).style?.borders).toBeUndefined();
    const edited = await existing.edit(
      { op: "formatTable", block, table: { borders } },
      { op: "setTableCellStyle", block, range: "r1", table: { borders: { all: { type: "double" } } } }
    );
    expect(edited.structuredContent?.refused, edited.content[0]!.text).toEqual([]);
    const styled = first(await existing.reopen());
    expect(styled.style?.borders?.left?.type).toBe("dotted");
    expect(Object.keys(styled.rows[0]!.cells[0]!.style!.borders!).sort()).toEqual(["bottom", "left", "right", "top"]);
    await existing.edit({ op: "formatTable", block, table: { borders: { all: { type: "none" } } } });
    const xml = await existing.xml();
    expect(xml.match(/w:val="none"/g)).toHaveLength(6);
    expect(xml).toContain("<w:tcBorders>");
  });

  it("updates conditional style flags without dropping unrelated options or band sizes", async () => {
    const ctx = await setup(grid.replace("</w:tblPr>",
      '<w:tblStyleRowBandSize w:val="2"/><w:tblLook w:val="04A0" w:firstColumn="0"/></w:tblPr>'));
    const look = { lastRow: true, bandedRows: false, bandedColumns: true };
    const edit = await ctx.edit({ op: "formatTable", block, table: { look } });
    expect(edit.structuredContent?.refused, edit.content[0]!.text).toEqual([]);
    for (const model of [ctx.store.getModel(), await ctx.reopen()]) {
      expect(first(model).style?.sourceLook).toMatchObject({
        firstRow: true, lastRow: true, firstCol: false, noHBand: true, noVBand: false, rowBandSize: 2,
      });
    }
    expect(await ctx.xml()).toContain('<w:tblLook w:val="0260"/>');
  });

  it("discovers document table styles, applies inherited formatting and clears the style", async () => {
    const { pkg } = await loadDocx(grid, {
      parts: { "word/styles.xml": `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="table" w:styleId="Accent"><w:name w:val="Blue grid"/>
          <w:tblPr><w:tblBorders><w:top w:val="double" w:sz="12" w:color="1122AA"/></w:tblBorders></w:tblPr>
        </w:style></w:styles>` },
      relationships: [["rIdStyle", "styles", "styles.xml"]],
      contentTypes: [["/word/styles.xml", "styles"]],
    });
    const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(store);
    expect((await agent.callTool("docx_read", { tableStyles: true })).structuredContent?.tableStyles)
      .toEqual([{ id: "Accent", name: "Blue grid" }]);
    const set = (styleId: string) => agent.callTool("docx_edit", {
      ops: [{ op: "formatTable", block, table: { styleId } }],
    });
    expect((await set("missing")).isError).toBe(true);
    const edited = await set("Accent");
    expect(edited.structuredContent?.refused, edited.content[0]!.text).toEqual([]);
    for (const model of [store.getModel(), (await openDocxAgentDocument(await store.getDocxBytes())).getModel()]) {
      expect(first(model).style).toMatchObject({ styleId: "Accent", borders: { top: { type: "double", color: "#1122AA" } } });
    }
    await set("none");
    expect(first(store.getModel()).style?.styleId).toBeUndefined();
    expect(first(store.getModel()).style?.borders?.top).toBeUndefined();
    expect((await parseDocx(await store.getDocxBytes())).parts.get("word/document.xml")!.content).not.toContain("<w:tblStyle ");
    const inserted = await agent.callTool("docx_edit", {
      ops: [{ op: "insertTable", before: block, rows: [["New", "Grid"]] }],
    });
    expect(inserted.structuredContent?.refused).toEqual([]);
    const newId = first(store.getModel()).blockId!;
    const update = (styleId: string) => agent.callTool("docx_edit", {
      ops: [{ op: "formatTable", block: newId, table: { styleId } }],
    });
    const result = await update("Accent");
    expect(result.structuredContent?.refused, result.content[0]!.text).toEqual([]);
    expect(first(store.getModel()).style?.borders?.top?.type).toBe("double");
    await update("none");
    expect(first(store.getModel()).style?.borders?.top).toBeUndefined();
    expect(first((await openDocxAgentDocument(await store.getDocxBytes())).getModel()).style?.borders?.top).toBeUndefined();
  });

  it("changes the physical grid and individual properties while retaining other markup", async () => {
    const body = grid
      .replace(
        "</w:tblPr>",
        '<w:tblCellMar><w:top w:w="90" w:type="dxa"/></w:tblCellMar><w:tblCaption w:val="Caption"/></w:tblPr>'
      )
      .replace(
        "</w:tcPr>",
        '<w:tcBorders><w:top w:val="dotted"/></w:tcBorders><w:shd w:fill="AABBCC"/><w:tcMar><w:left w:w="120" w:type="dxa"/></w:tcMar></w:tcPr>'
      );
    const ctx = await setup(body);
    const before = ctx.store.getModel();
    const edited = await ctx.edit(tableEdit, rowEdit, columnEdit, cellEdit);
    expect(edited.structuredContent?.refused, edited.content[0]!.text).toEqual([]);
    for (const model of [ctx.store.getModel(), await ctx.reopen()]) {
      const t = first(model);
      expect(t.style).toMatchObject({
        ...tableEdit.table,
        cellMarginTwips: { topTwips: 90, rightTwips: 80 },
        widthTwips: 7000,
        layout: "fixed",
        columnWidthsTwips: [3000, 1500, 2500],
      });
      expect(t.rows[0]!.style).toMatchObject(rowEdit.table);
      expect(t.rows[1]!.style?.isHeader).toBeFalsy();
      const cell = t.rows[0]!.cells[0]!;
      expect(cell.style).toMatchObject(cellEdit.table);
      expect(cell.style?.marginTwips?.leftTwips).toBe(120);
      expect(cell.style?.borders?.top?.type).toBe("dotted");
      expect(t.rows[1]!.cells[1]!.style).toMatchObject({ ...cellEdit.table, widthTwips: 1500 });
      expect(t.rows[1]!.cells[2]!.style?.verticalAlign).toBeUndefined();
    }
    const xml = await ctx.xml();
    expect(xml).toContain('<w:tblCaption w:val="Caption"/>');
    expect(xml).toContain('<w:shd w:fill="AABBCC"/>');
    expect(xml.match(/<w:tcW [^>]*w:w="1500"/g)).toHaveLength(3);
    expect((await ctx.edit(tableEdit, rowEdit, columnEdit, cellEdit)).structuredContent?.applied).toBe(false);
    expect(ctx.store.undo()).toBe(true);
    expect(ctx.store.getModel()).toBe(before);
  });

  it("preserves paragraphs, fields and identities when merging a rectangle, then unmerging", async () => {
    const marker = '<w:bookmarkStart w:id="1" w:name="place"/><w:bookmarkEnd w:id="1"/>';
    const field = '<w:fldSimple w:instr="PAGE"><w:r><w:t>D</w:t></w:r></w:fldSimple>';
    const ctx = await setup(
      grid
        .replace(p("B"), p("B").replace("<w:p>", "<w:p>" + marker))
        .replace(p("D"), "<w:p>" + field + "</w:p>")
    );
    const before = ctx.store.getModel();
    const id = first(before).rows[1]!.cells[1]!.nodes[0]!.blockId!;
    const result = await ctx.edit({ op: "replaceText", block: id, find: "E", replace: "Edited" }, merge);
    expect(result.structuredContent?.refused, result.content[0]!.text).toEqual([]);
    for (const model of [ctx.store.getModel(), await ctx.reopen()]) {
      expect(text(model)).toEqual([
        ["A/B/D/Edited", "C"],
        ["", "F"],
        ["G", "H", "I"],
      ]);
      expect(first(model).rows[0]!.cells[0]!.style).toMatchObject({
        widthTwips: 6000,
        rowSpan: 2,
        gridSpan: 2,
      });
      expect(first(model).rows[1]!.cells[0]!.style).toMatchObject({ vMergeContinuation: true, gridSpan: 2 });
      expect(collectDuplicateDocModelBlockIds(model)).toEqual([]);
    }
    expect(first(ctx.store.getModel()).rows[0]!.cells[0]!.nodes[3]!.blockId).toBe(id);
    expect(await ctx.xml()).toContain(marker);
    expect(await ctx.xml()).toContain(field);
    const unmerge = await createDocxAgent(ctx.store).callTool("docx_edit", { ops: [split] });
    expect(unmerge.structuredContent?.refused).toEqual([]);
    const unmerged = await ctx.reopen();
    expect(text(unmerged)).toEqual([
      ["A/B/D/Edited", "", "C"],
      ["", "", "F"],
      ["G", "H", "I"],
    ]);
    expect(await ctx.xml()).not.toMatch(/<w:(vMerge|gridSpan)\b/);
    expect(ctx.store.undo()).toBe(true);
    expect(first(ctx.store.getModel()).rows[0]!.cells[0]!.style?.rowSpan).toBe(2);
    expect(ctx.store.undo()).toBe(true);
    expect(ctx.store.getModel()).toBe(before);
  });

  it("subdivides a single cell while preserving the footprint of neighboring cells", async () => {
    const { model, pkg } = await loadDocx(grid);
    const op = { ...split, range: "r2c2", table: { columns: 3, rows: 2 } };
    const height = { ...rowEdit, range: "r2", table: { heightRule: "exact" as const, heightTwips: 601 } };
    const result = run(model, height, op);
    expect(result.results[1]!.created).toHaveLength(7);
    const replay = run(model, height, { ...op, ids: result.results[1]!.created });
    expect(replay.model).toEqual(result.model);
    for (const edited of [result.model, (await reopen(result.model, pkg)).model]) {
      const t = first(edited);
      expect(text(edited)).toEqual([
        ["A", "B", "C"],
        ["D", "E", "", "", "F"],
        ["", "", "", "", ""],
        ["G", "H", "I"],
      ]);
      expect(t.style!.columnWidthsTwips).toEqual([3000, 1000, 1000, 1000, 3000]);
      expect(t.rows[0]!.cells[1]!.style?.gridSpan).toBe(3);
      expect(t.rows[1]!.cells[0]!.style?.rowSpan).toBe(2);
      expect(t.rows.slice(1, 3).map((row) => row.style?.heightTwips)).toEqual([301, 300]);
      expect(t.rows[2]!.cells[4]!.style?.vMergeContinuation).toBe(true);
      expect(collectDuplicateDocModelBlockIds(edited)).toEqual([]);
    }
    expect(text(model)[1]).toEqual(["D", "E", "F"]);
  });

  it("composes with inserted tables and nested tables", async () => {
    const { model, pkg } = await loadDocx(grid.replace(p("B"), table([["a", "b"]]) + p("B")));
    const nested = readDocx(model).blocks.find((b) => b.type === "table" && b.cell)!.id;
    const update = run(
      model,
      { ...merge, block: nested, range: "r1" },
      {
        op: "insertTable",
        rows: [
          ["X", "Y"],
          ["Z", "W"],
        ],
      }
    );
    const created = update.results[1]!.created[0]!;
    const next = run(
      update.model,
      { ...rowEdit, block: created },
      { ...merge, block: created },
      { ...cellEdit, block: created, range: "r1c1" }
    );
    const final = (await reopen(next.model, pkg)).model;
    const inner = first(final).rows[0]!.cells[1]!.nodes[0]!;
    if (inner.type !== "table") throw new Error();
    expect(inner.rows[0]!.cells).toHaveLength(1);
    expect(inner.rows[0]!.cells[0]!.nodes).toHaveLength(2);
    const outer = final.nodes[1]!;
    if (outer.type !== "table") throw new Error();
    expect(outer.rows[0]!.cells[0]!.nodes).toHaveLength(4);
    expect(outer.rows[0]!.cells[0]!.style).toMatchObject(cellEdit.table);
    expect(outer.rows[0]!.style).toMatchObject(rowEdit.table);
  });

  it("refuses invalid ranges, properties, unsafe merges and pending revisions atomically", async () => {
    const { model } = await loadDocx(grid);
    for (const op of [
      { ...merge, range: "r1c1" },
      { ...merge, range: "r1c1:r2c6" },
      split,
      { ...rowEdit, range: "r2" },
      { ...rowEdit, range: "r1c1" },
      { ...columnEdit, table: { columnWidthsTwips: [2000] } },
      { ...columnEdit, table: { widthTwips: -200 } },
      { ...cellEdit, table: { verticalAlign: "left" } },
      { ...tableEdit, table: { cellMarginTwips: { leftTwips: "9" } } },
      { ...tableEdit, table: { borders: { top: { type: 'single"/>' } } } },
      { ...rowEdit, table: { isHeader: 1 } },
      { ...split, table: { rows: 999999 } },
      { ...merge, ids: ["body/0"] },
    ])
      expect(applyDocxOps(model, [tableEdit, op])).toMatchObject({
        ok: false,
        error: { code: "invalid_op" },
      });
    const { model: prior } = await loadDocx(
      grid.replace("</w:tcPr>", '<w:tcPrChange w:id="1" w:author="A"><w:tcPr/></w:tcPrChange></w:tcPr>')
    );
    for (const op of [cellEdit, merge, columnEdit])
      expect(applyDocxOps(prior, [op])).toMatchObject({ ok: false, error: { code: "unsupported_target" } });
    const changed = run(model, merge).model;
    expect(applyDocxOps(changed, [merge]).ok).toBe(false);
    expect(applyDocxOps(changed, [{ ...split, range: "r2c1" }]).ok).toBe(false);
    expect(first(model).style?.alignment).toBeUndefined();
  });

  it("edits merged widths and geometry using physical column numbers", async () => {
    const { model, pkg } = await loadDocx(grid);
    const result = run(model, merge, columnEdit);
    for (const updated of [result.model, (await reopen(result.model, pkg)).model]) {
      const t = first(updated);
      expect(t.rows[0]!.cells.map((c) => c.style?.widthTwips)).toEqual([4500, 2500]);
      expect(t.rows[1]!.cells.map((c) => c.style?.widthTwips)).toEqual([4500, 2500]);
      expect(t.rows[2]!.cells.map((c) => c.style?.widthTwips)).toEqual([3000, 1500, 2500]);
    }
  });

  it("keeps a proposed structural edit out of the store until accepted", async () => {
    const ctx = await setup(grid, { edits: "propose" });
    const before = ctx.store.getModel();
    const result = await ctx.edit({ ...split, table: { columns: 2 } });
    expect(result.structuredContent?.refused, result.content[0]!.text).toEqual([]);
    const proposal = ctx.agent.getProposal()!;
    const added = first(proposal.preview).rows[0]!.cells[1]!.nodes[0]!.blockId!;
    expect(ctx.store.getModel()).toBe(before);
    expect(proposal.accept().ok).toBe(true);
    expect(first(ctx.store.getModel()).rows[0]!.cells[1]!.nodes[0]!.blockId).toBe(added);
    expect(
      (
        await createDocxAgent(ctx.store).callTool("docx_edit", {
          ops: [{ op: "setText", block: added, text: "New" }],
        })
      ).isError
    ).toBeFalsy();
    expect(text(await ctx.reopen())[0]).toEqual(["A", "New", "B", "C"]);
  });

  it("records native revisions for property changes", async () => {
    const ctx = await setup(grid, { trackChanges: { author: "Editor" } });
    const result = await ctx.edit(rowEdit, columnEdit, tableEdit, cellEdit);
    expect(result.structuredContent?.refused, result.content[0]!.text).toEqual([]);
    const xml = await ctx.xml();
    for (const prop of ["tblPr", "tblGrid", "trPr", "tcPr"]) expect(xml).toContain("<w:" + prop + "Change ");
    const t = first(await ctx.reopen());
    expect(t.style?.columnWidthsTwips).toEqual([3000, 1500, 2500]);
    expect(t.rows[0]!.cells[0]!.style).toMatchObject(cellEdit.table);
  });

  it("materializes missing properties and clears settings without replacing unrelated markup", async () => {
    const body =
      "<w:tbl><w:tr><w:tc>" + p("A") + "</w:tc><w:tc><w:tcPr/>" + p("B") + "</w:tc></w:tr></w:tbl>";
    const { pkg, model } = await loadDocx(body);
    const result = run(
      model,
      { ...columnEdit, range: "all", table: { widthTwips: 2000 } },
      { ...cellEdit, range: "all" },
      rowEdit,
      { ...rowEdit, table: { heightRule: "auto", cantSplit: false, isHeader: false } },
      { ...cellEdit, range: "c2", table: { noWrap: false, verticalAlign: "top" } }
    );
    const edited = first((await reopen(result.model, pkg)).model);
    expect(edited.style?.columnWidthsTwips).toEqual([2000, 2000]);
    expect(edited.rows[0]!.cells[0]!.style?.noWrap).toBe(true);
    expect(edited.rows[0]!.cells[1]!.style?.noWrap).toBeFalsy();
    expect(edited.rows[0]!.style?.isHeader).toBeFalsy();
    expect(edited.rows[0]!.style?.cantSplit).toBeFalsy();
    expect(edited.rows[0]!.style?.heightRule).toBe("auto");
    expect(edited.sourceXml).toContain(p("A"));
    expect(edited.sourceXml).toContain(p("B"));
  });

  it("does not move bookmarks across cells or replace wrapped paragraphs", async () => {
    const spanning = grid
      .replace(p("A"), p("A").replace("<w:p>", '<w:p><w:bookmarkStart w:id="2" w:name="place"/>'))
      .replace(p("F"), p("F").replace("</w:p>", '<w:bookmarkEnd w:id="2"/></w:p>'));
    const wrapped = grid.replace(p("B"), "<w:sdt><w:sdtContent>" + p("B") + "</w:sdtContent></w:sdt>");
    for (const body of [spanning, wrapped]) {
      const ctx = await setup(body);
      const before = ctx.store.getModel();
      expect((await ctx.edit(merge)).isError).toBe(true);
      expect(ctx.store.getModel()).toBe(before);
      expect(ctx.store.canUndo()).toBe(false);
      expect(await ctx.xml()).toContain(body);
    }
  });

  it("uses visible cell coordinates and replaces logical margin aliases without touching deleted content", async () => {
    const hidden = '<w:cellDel w:author="A" w:id="9"/>';
    const prior = '<w:tcMar><w:start w:w="60" w:type="dxa"/></w:tcMar>';
    const body = grid
      .replace("</w:tcPr>" + p("A"), hidden + "</w:tcPr>" + p("A"))
      .replace("</w:tcPr>" + p("B"), prior + "</w:tcPr>" + p("B"));
    const ctx = await setup(body);
    const edited = await ctx.edit({ ...cellEdit, range: "r1c1", table: { marginTwips: { leftTwips: 120 } } });
    expect(edited.structuredContent?.refused).toEqual([]);
    expect(first(await ctx.reopen()).rows[0]!.cells[1]!.style?.marginTwips?.leftTwips).toBe(120);
    const xml = await ctx.xml();
    expect(xml).toContain(hidden + "</w:tcPr>" + p("A"));
    expect(xml).not.toContain(prior);
  });
});

it("updates accessible table text without modifying cells or duplicating properties", async () => {
  const { model, pkg } = await loadDocx(grid);
  const initial = run(model, { op: "formatTable", block, table: { caption: "Summary", description: "Earlier" } });
  const next = run(initial.model, { op: "formatTable", block, table: { description: 'New & "current"' } });
  const saved = await reopen(next.model, pkg);
  const xml = saved.pkg.parts.get("word/document.xml")!.content;
  expect(xml).toContain('w:tblCaption w:val="Summary"');
  expect(xml).toContain('w:tblDescription w:val="New &amp; &quot;current&quot;"');
  expect(xml).not.toContain("Earlier");
  expect(xml.match(/<w:tblDescription/g)).toHaveLength(1);
  const cleared = run(saved.model, { op: "formatTable", block, table: { description: "" } });
  expect(first(cleared.model).sourceXml).not.toContain("tblDescription");
});

it("reports accessible property hits separately from editable text", async () => {
  const { agent, edit } = await setup(grid, { edits: "apply" });
  await edit({ op: "formatTable", block, table: { description: "Original total" } });
  const hit = await agent.callTool("docx_find", { query: "original" });
  expect(hit.structuredContent).toMatchObject({ total: 0, matches: [], metadata: [{ field: "description", context: "Original total" }] });
  expect(hit.content[0]?.text).toContain("formatTable");
  const miss = await agent.callTool("docx_find", { query: "original", caseSensitive: true });
  expect(miss.content[0]?.text).toContain("No match");
});
