import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxMemoryStore,
  createDocxReview,
  createDocxSession,
  diffDocxBlocks,
  indexDocxBlocks,
  readDocx,
  revertDocxBlocks,
  shortDocxBlockId,
} from "@extend-ai/react-docx-agent";
import type { DocModel, ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { bodyTexts, loadDocx, p, reopen, table, W_NS } from "./agent-fixtures";

function edit(model: DocModel, ...ops: unknown[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result;
}

const header = '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>';

describe("comparing and reverting story blocks", () => {
  it("can discard a newly created header without discarding a later footer or page settings", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const first = edit(model, { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Header" });
    const next = edit(first.model,
      { op: "setHeaderFooter", headerFooter: { type: "footer" }, text: "Footer" },
      { op: "setPageSetup", block: "body/0", pageSetup: { columns: 2 } });
    const restored = revertDocxBlocks(next.model, model, first.results[0]!.created);
    const saved = (await reopen(restored, pkg)).model;
    expect(saved.metadata.headerSections).toHaveLength(0);
    expect(readDocx(saved, { story: "footer" }).blocks[0]?.text).toBe("Footer");
    expect(saved.metadata.sectionPropertiesXml).toContain('w:num="2"');
    expect(restored.metadata.headerFooterEdits?.map(edit => edit.type)).toEqual(["footer"]);
  });

  it("discards only selected cells of a shared header and leaves other edits intact", async () => {
    const { model, pkg } = await loadDocx(p("Body", header) + p("Last"), {
      parts: { "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${table([["A", "B"]])}</w:hdr>` },
      relationships: [["h", "header", "header1.xml"]],
      contentTypes: [["word/header1.xml", "header"]],
      sectionProperties: header,
    });
    const index = indexDocxBlocks(model, "header");
    const [, first, second] = index.entries;
    const session = createDocxSession(createDocxMemoryStore(model));
    const review = createDocxReview(session);
    const outcome = session.apply([
      { op: "setText", block: first!.id, text: "New A" },
      { op: "setText", block: second!.id, text: "New B" },
      { op: "setText", block: "body/1", text: "Edited last" },
    ]);
    expect(outcome.ok).toBe(true);
    expect(review.pending.map(item => item.block)).toContain(first!.id);
    expect(review.discard([first!.id])).toBe(true);
    const result = session.getModel();
    expect(diffDocxBlocks(model, result).changed).toEqual([model.nodes[1]!.blockId, second!.id]);
    const next = (await reopen(result, pkg)).model;
    expect(readDocx(next, { story: "header" }).blocks.map(block => block.text)).toEqual([undefined, "A", "New B"]);
    expect(bodyTexts(next)).toEqual(["Body", "Edited last"]);
    expect(next.metadata.sections?.map(section => section.headerSections[0]?.partName)).toEqual([
      "word/header1.xml", "word/header1.xml",
    ]);
    const restored = revertDocxBlocks(result, model, [shortDocxBlockId(index, second!.id)]);
    expect(diffDocxBlocks(model, restored).changed).toEqual([model.nodes[1]!.blockId]);
    review.close();
  });

  it("reverts insertion, deletion and text changes in a note independently", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const created = edit(model, {
      op: "insertNote", block: "body/0", text: "One\nTwo\nThree", note: { kind: "footnote" },
    });
    const initial = await reopen(created.model, pkg);
    const [one, two, three] = indexDocxBlocks(initial.model, "footnote").entries;
    const changed = edit(initial.model,
      { op: "setText", block: one!.id, text: "New" },
      { op: "deleteBlock", block: two!.id },
      { op: "insertParagraphs", after: three!.id, paragraphs: [{ text: "Four" }] });
    const added = changed.results[2]!.created[0]!;
    expect(diffDocxBlocks(initial.model, changed.model)).toEqual({
      changed: [one!.id], created: [added], removed: [two!.id],
    });
    const partial = revertDocxBlocks(changed.model, initial.model, [added, two!.id]);
    expect(diffDocxBlocks(initial.model, partial)).toEqual({ changed: [one!.id], created: [], removed: [] });
    const saved = (await reopen(partial, initial.pkg)).model;
    expect(readDocx(saved, { story: "footnote" }).blocks.map(block => block.text)).toEqual(["New", "Two", "Three"]);
    const restored = revertDocxBlocks(partial, initial.model, [one!.id]);
    expect(restored.metadata.footnotes![0]).toBe(initial.model.metadata.footnotes![0]);
  });

  it("restores a paragraph in a native text box while retaining another paragraph", async () => {
    const drawing = '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">' +
      '<v:shape type="#_x0000_t202" style="width:210pt;height:45pt"><v:textbox><w:txbxContent>' +
      p("First") + p("Second") + '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>';
    const { model, pkg } = await loadDocx(drawing);
    const [first, second] = indexDocxBlocks(model, "textBox").entries;
    const edited = edit(model,
      { op: "setText", block: first!.id, text: "New first" },
      { op: "setText", block: second!.id, text: "New second" });
    const partial = revertDocxBlocks(edited.model, model, [first!.id]);
    const next = (await reopen(partial, pkg)).model;
    expect(readDocx(next, { story: "textBox" }).blocks.map(block => block.text)).toEqual(["First", "New second"]);
    const restored = revertDocxBlocks(partial, model, [second!.id]);
    expect(diffDocxBlocks(model, restored)).toEqual({ changed: [], created: [], removed: [] });
  });

  it("detects changed image bytes with unchanged source markup without exposing content", async () => {
    const { model } = await loadDocx(p("Body"));
    const paragraph = model.nodes[0] as ParagraphNode;
    const withImage = (byte: number): DocModel => ({
      ...model,
      nodes: [{ ...paragraph, children: [...paragraph.children,
        { type: "image", alt: "private", data: new Uint8Array([0, 1, byte]) }] }],
    });
    const base = withImage(2);
    expect(diffDocxBlocks(base, structuredClone(base)).changed).toEqual([]);
    const edited = withImage(3);
    const diff = diffDocxBlocks(base, edited);
    expect(diff).toEqual({ changed: [paragraph.blockId], created: [], removed: [] });
    expect(revertDocxBlocks(edited, base, diff.changed).nodes[0]).toBe(base.nodes[0]);
  });

  it("can discard an accepted table change that left visible formatting intact", async () => {
    const pending = '<w:tcPrChange w:id="6" w:author="Reviewer"><w:tcPr/></w:tcPrChange>';
    const { model } = await loadDocx(table([["Before"]]).replace("</w:tcPr>", pending + "</w:tcPr>"));
    const edited = edit(model, { op: "review", review: { action: "acceptAll" } });
    expect(edited.model.nodes[0]!.sourceXml).not.toContain("w:tcPrChange");
    const diff = diffDocxBlocks(model, edited.model);
    expect(diff.changed).toEqual([model.nodes[0]!.blockId]);
    expect(revertDocxBlocks(edited.model, model, diff.changed).nodes[0]).toBe(model.nodes[0]);
  });
});
