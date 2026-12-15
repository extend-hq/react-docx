import { describe, expect, it } from "vitest";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, pinDocxOps } from "../../packages/agent/src/apply";
import { findDocxBlock, indexDocxBlocks, shortDocxBlockId } from "../../packages/agent/src/blocks";
import { findInDocx, readDocx, renderDocxBlocks } from "../../packages/agent/src/read";
import { resolveDocxInsertionConflict } from "../../packages/agent/src/extension";
import { createDocxMemoryStore } from "../../packages/agent/src/store";
import type { DocxOpError } from "../../packages/agent/src/types";
import { bodyTexts, loadDocx, p, reopen, table, W_NS } from "./agent-fixtures";

const edge = '<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="first" r:id="f"/><w:titlePg/></w:sectPr>';
const box = (text: string) =>
  '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
  '<v:shape type="#_x0000_t202" style="width:210pt;height:45pt"><v:textbox><w:txbxContent>' +
  p(text) + '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>';

function open() {
  return loadDocx(p("Shared body", edge) + p("Another body"), {
    parts: {
      "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${p("Shared header") + table([["Top left", "Top right"]])}</w:hdr>`,
      "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}">${p("Shared footer")}</w:ftr>`,
    },
    sectionProperties: edge,
    relationships: [["h", "header", "header1.xml"], ["f", "footer", "footer1.xml"]],
    contentTypes: [["word/header1.xml", "header"], ["word/footer1.xml", "footer"]],
  });
}

function edit(model: DocModel, ...ops: unknown[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result;
}

describe("document stories", () => {
  it("discovers shared parts once, preserving defaults and paginating within the requested scope", async () => {
    const { model } = await open();
    expect(readDocx(model).total).toEqual(2);
    expect(findInDocx(model, "Shared").total).toEqual(1);
    expect(findInDocx(model, "Shared", { story: "all" }).total).toEqual(3);
    const read = readDocx(model, { story: "header" });
    expect(read.total).toBe(2);
    expect(read.blocks).toHaveLength(4);
    expect(read.blocks[0]).toMatchObject({ story: "header", variant: "default", section: 1, sections: [1, 2] });
    expect(read.text).toContain("sections=1,2");
    expect(read.blocks[3]).toMatchObject({ cell: { table: read.blocks[1]!.id, row: 1, column: 2 } });
    const page = readDocx(model, { story: "header", limit: 1 });
    const next = readDocx(model, { story: "header", from: page.next });
    expect(next.blocks).toEqual(read.blocks.slice(1));
    const [footer] = findInDocx(model, "Shared", { story: "footer" }).matches;
    expect(footer).toMatchObject({ story: "footer", variant: "first", occurrence: 1 });
    const all = indexDocxBlocks(model, "all");
    expect(new Set(all.entries.map(e => e.id)).size).toBe(all.entries.length);
    for (const entry of all.entries) {
      expect(findDocxBlock(all, shortDocxBlockId(all, entry.id))).toBe(entry);
    }
    expect(() => readDocx(model, { story: "header" }, [])).toThrow(/page/);
    expect(() => readDocx(model, { from: page.next })).toThrow();
  });

  it("patches paragraphs and nested cells, synchronizes linked sections and preserves the body on export", async () => {
    const { model, pkg } = await open();
    const [header, , , right] = readDocx(model, { story: "header" }).blocks;
    const [footer] = readDocx(model, { story: "footer" }).blocks;
    const updated = edit(model,
      { op: "replaceText", block: header.id, find: "Shared", replace: "Updated" },
      { op: "formatText", block: header.id, find: "Updated", style: { bold: true } },
      { op: "setText", block: right.id, text: "New right" },
      { op: "setText", block: footer.id, text: "New footer" },
      { op: "setParagraphStyle", block: footer.id, align: "right" },
    );
    expect(updated.model.nodes).toBe(model.nodes);
    expect(updated.bodyEdits).toEqual([]);
    expect(renderDocxBlocks(updated.model, updated.touched)).toHaveLength(3);
    expect(readDocx(model, { story: "header" }).text).toContain("Shared header");
    for (const section of updated.model.metadata.sections!) {
      expect(section.headerSections[0].nodes).toBe(updated.model.metadata.headerSections[0].nodes);
      expect(section.footerSections[0].nodes).toBe(updated.model.metadata.footerSections[0].nodes);
    }
    const next = (await reopen(updated.model, pkg)).model;
    expect(bodyTexts(next)).toEqual(bodyTexts(model));
    expect(next.metadata.headerSections[0].nodes[0]).toMatchObject({
      children: [{ text: "Updated", style: { bold: true } }, { text: " header" }],
    });
    expect(readDocx(next, { story: "header" }).blocks.map(b => b.text)).toEqual(["Updated header", undefined, "Top left", "New right"]);
    expect(next.metadata.footerSections[0].nodes[0]).toMatchObject({
      style: { align: "right" }, children: [{ text: "New footer" }],
    });
    expect(applyDocxOps(next, [{ op: "setText", block: header.id, text: "Old address" }])).toMatchObject({
      ok: false, error: { code: "block_not_found" },
    });
  });

  it("keeps inserted ids stable on replay, rejects cross-part edits, and never shifts body boundaries", async () => {
    const { model, pkg } = await open();
    const header = readDocx(model, { story: "header" }).blocks[0]!.id;
    const footer = readDocx(model, { story: "footer" }).blocks[0]!.id;
    const ops = [
      { op: "insertParagraphs", after: header, paragraphs: [{ text: "Extra" }] },
      { op: "insertTable", before: footer, rows: [["A", "B"]] },
    ];
    const inserted = edit(model, ...ops);
    expect(inserted.bodyEdits).toEqual([]);
    expect(inserted.model.metadata.sections!.map(s => s.startNodeIndex)).toEqual([0, 1]);
    const again = edit(model, ...pinDocxOps(ops, inserted.results));
    expect(again.model).toEqual(inserted.model);
    const extra = inserted.results[0]!.created[0]!;
    const top = edit(again.model, { op: "setText", block: extra, text: "Fresh" });
    const next = (await reopen(top.model, pkg)).model;
    expect(findInDocx(next, "Fresh", { story: "header" }).total).toBe(1);
    expect(readDocx(next, { story: "footer", tables: true }).blocks[0]?.preview).toBe("A | B");
    for (const bad of [
      { op: "joinParagraphs", block: header, next: footer },
      { op: "joinParagraphs", block: header, next: "body/0" },
      { op: "joinParagraphs", block: "body/0", next: footer },
      { op: "setPageSetup", block: header, pageSetup: { orientation: "landscape" } },
      { op: "insertBreak", block: footer, pageSetup: { breakType: "section" } },
    ]) expect(applyDocxOps(model, [bad]).ok).toBe(false);
  });

  it("resolves pending insertions in a header cell only after an explicit host decision", async () => {
    const inserted = '<w:ins w:id="5" w:author="Author"><w:r><w:t>Current</w:t></w:r></w:ins>';
    const { model, pkg } = await loadDocx(p("Current"), {
      parts: {
        "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${table([["<w:p>" + inserted + "</w:p>"]])}</w:hdr>`,
      },
      relationships: [["h", "header", "header1.xml"]],
      contentTypes: [["word/header1.xml", "header"]],
      sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>',
    });
    const store = createDocxMemoryStore(model);
    const cell = readDocx(model, { story: "header" }).blocks[1]!;
    expect(cell.pendingInsertion).toBe(true);
    const result = applyDocxOps(model, [{ op: "replaceText", block: cell.id, find: "Current", replace: "Final" }]);
    if (result.ok) throw new Error("The pending change must be protected.");
    expect(result.error).toMatchObject({ code: "protected_content", insertions: [{ id: "5" }] });
    expect(result.error.message).toContain(cell.id);
    const conflict = result.error as Required<DocxOpError>;
    expect(resolveDocxInsertionConflict(store, conflict)).toBeDefined();
    expect(resolveDocxInsertionConflict(store, conflict)).toBeUndefined();
    const next = await reopen(store.getModel(), pkg);
    expect(bodyTexts(next.model)).toEqual(["Current"]);
    expect(readDocx(next.model, { story: "header" }).blocks[1]?.text).toBe("Final");
    expect(next.pkg.parts.get("word/header1.xml")!.content).not.toContain("<w:ins");
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(model);
  });

  it("tracks inherited parts and keeps pictures, links and live fields in their own stories", async () => {
    const { model, pkg } = await loadDocx(p("A", edge) + p("B"), {
      parts: {
        "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${p("Top") + p("Website")}</w:hdr>`,
        "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}">${p("Page ")}</w:ftr>`,
      },
      relationships: [["h", "header", "header1.xml"], ["f", "footer", "footer1.xml"]],
      contentTypes: [["word/header1.xml", "header"], ["word/footer1.xml", "footer"]],
    });
    const [logo, link] = readDocx(model, { story: "header" }).blocks;
    const [footer] = readDocx(model, { story: "footer" }).blocks;
    expect(logo.sections).toEqual([1, 2]);
    const image = {
      dataBase64: "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==",
      widthPx: 120, alt: "Symbol", crop: { leftFraction: 0.2 },
    };
    const updated = edit(model,
      { op: "insertImage", block: logo.id, image },
      { op: "formatText", block: link.id, style: { link: "https://example.org/" } },
      { op: "insertField", block: footer.id, field: { code: "PAGE" } },
    );
    const next = await reopen(updated.model, pkg);
    const headerView = readDocx(next.model, { story: "header", formatting: true });
    expect(headerView.blocks[0].pictures).toMatchObject([
      { index: 1, widthPx: 120, alt: "Symbol", crop: { leftFraction: 0.2 } },
    ]);
    expect(headerView.text).toContain("Symbol");
    expect(next.model.metadata.headerSections[0].nodes[1]).toMatchObject({
      children: [{ text: "Website", link: "https://example.org/" }],
    });
    expect(readDocx(next.model, { story: "footer", formatting: true }).blocks[0].fields)
      .toMatchObject([{ index: 1, code: expect.stringContaining("PAGE") }]);
    expect(bodyTexts(next.model)).toEqual(["A", "B"]);
  });

  it("moves a picture between header paragraphs and exposes chart data in detailed reads", async () => {
    const { model, pkg } = await open();
    const [header, , left] = readDocx(model, { story: "header" }).blocks;
    const [footer] = readDocx(model, { story: "footer" }).blocks;
    const inserted = edit(model, {
      op: "insertImage", block: header.id,
      image: { dataBase64: "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==", alt: "Badge" },
    });
    const move = { op: "moveImage", block: header.id, image: { index: 1 } };
    expect(applyDocxOps(inserted.model, [{ ...move, next: footer.id }]).ok).toBe(false);
    const chart = { chartType: "column", categories: ["Jan", "Feb"], series: [{ name: "Cost", values: [5, 8] }] };
    const updated = edit(inserted.model,
      { ...move, next: left.id },
      { op: "insertDrawing", block: "body/1", drawing: { kind: "chart", chart } },
    );
    const next = await reopen(updated.model, pkg);
    const pictures = readDocx(next.model, { story: "header", formatting: true }).blocks;
    expect(pictures[0].images).toBeUndefined();
    expect(pictures[2].pictures).toMatchObject([{ index: 1, alt: "Badge" }]);
    const read = readDocx(next.model, { formatting: true });
    expect(read.text).toContain('"categories":["Jan","Feb"]');
    expect(read.text).toContain('"values":["5","8"]');
    expect(read.blocks[1].pictures?.[0].chartData?.series[0].name).toBe("Cost");
  });

  it.each(["footnote", "endnote"] as const)("edits an existing %s, retaining its numeric reference", async kind => {
    const name = "word/" + kind + "s.xml";
    const markup = `<w:${kind}s xmlns:w="${W_NS}"><w:${kind} w:id="7"><w:p><w:r><w:${kind}Ref/></w:r><w:r><w:t>Original note</w:t></w:r></w:p></w:${kind}></w:${kind}s>`;
    const { model, pkg } = await loadDocx(`<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:${kind}Reference w:id="7"/></w:r></w:p>`, {
      parts: { [name]: markup },
      relationships: [["n", kind + "s", kind + "s.xml"]],
      contentTypes: [[name, kind + "s"]],
    });
    const found = findInDocx(model, "Original", { story: kind }).matches[0]!;
    expect(found).toMatchObject({ story: kind, noteId: 7 });
    const updated = edit(model,
      { op: "replaceText", block: found.block, find: found.text, replace: "Edited" },
      { op: "insertParagraphs", after: found.block, paragraphs: [{ text: "More" }] },
    );
    expect(updated.model.metadata[kind === "footnote" ? "footnotes" : "endnotes"]![0]).toMatchObject({
      text: "Edited note\nMore", edited: true,
    });
    const next = await reopen(updated.model, pkg);
    expect(readDocx(next.model).blocks[0].noteReferences).toEqual([{ kind, id: 7 }]);
    expect(readDocx(next.model, { story: kind }).blocks.map(b => b.text)).toEqual(["Edited note", "More"]);
    expect(next.pkg.parts.get(name)!.content).toContain("<w:" + kind + "Ref");
  });

  it("updates only the targeted text frame, even inside a table", async () => {
    const { model, pkg } = await loadDocx(box("First") + table([[box("Second")]]));
    const found = findInDocx(model, "Second", { story: "textBox" }).matches[0]!;
    const updated = edit(model,
      { op: "replaceText", block: found.block, find: "Second", replace: "New second" },
      { op: "formatText", block: found.block, style: { italic: true } },
    );
    expect(updated.model.nodes[0]).toBe(model.nodes[0]);
    const next = await reopen(updated.model, pkg);
    expect(readDocx(next.model, { story: "textBox" }).blocks.map(b => b.text)).toEqual(["First", "New second"]);
    expect(readDocx(next.model, { formatting: true }).blocks[0]?.pictures?.[0]).toMatchObject({ kind: "textBox", index: 1 });
    expect(next.pkg.parts.get("word/document.xml")!.content).toContain("<w:i");
  });
});
