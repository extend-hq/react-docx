import { describe, expect, it } from "vitest";
import { applyDocxOps, indexDocxBlocks, pinDocxOps } from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { bodyTexts, idAt, loadDocx, p, reopen, table, W_NS } from "./agent-fixtures";

function edit(model: DocModel, ...ops: unknown[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(JSON.stringify(result.error));
  return result;
}

const foot = { kind: "footnote" };
const end = { kind: "endnote" };

describe("native footnotes and endnotes", () => {
  it("anchors numbered notes inside formatted text and keeps both sets of relationships", async () => {
    const { model, pkg } = await loadDocx(
      '<w:p><w:bookmarkStart w:id="4" w:name="data"/><w:r><w:rPr><w:b/></w:rPr><w:t>One two two.</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>'
    );
    const block = idAt(model, 0);
    const result = edit(model,
      { op: "insertNote", block, find: "two", occurrence: 2, note: foot, text: "A & B\nMore <detail>" },
      { op: "insertNote", block, find: "two", occurrence: 1, note: { ...end, position: "before" }, text: "See also" },
    );
    expect(model.metadata.footnotes).toBeUndefined();
    expect(pkg.parts.has("word/footnotes.xml")).toBe(false);
    const next = await reopen(result.model, pkg);
    expect(bodyTexts(next.model)).toEqual(["One two two."]);
    const xml = next.pkg.parts.get("word/document.xml")!.content;
    expect(xml).toContain('w:name="data"');
    expect(xml).toMatch(/One <\/w:t>.*?<w:endnoteReference w:id="1"\/>.*?>two two<\/w:t>.*?<w:footnoteReference w:id="1"\/>.*?>\.<\/w:t>/s);
    expect(next.model.metadata.footnotes).toMatchObject([{ id: 1, text: "A & B\nMore <detail>" }]);
    expect(next.model.metadata.endnotes).toMatchObject([{ id: 1, text: "See also" }]);
    const rels = next.pkg.parts.get("word/_rels/document.xml.rels")!.content;
    for (const kind of ["footnote", "endnote"]) {
      expect(rels).toContain("/" + kind + 's"');
      expect(next.pkg.parts.get("[Content_Types].xml")!.content).toContain("." + kind + "s+xml");
      const part = next.pkg.parts.get("word/" + kind + "s.xml")!.content;
      expect(part).toContain("<w:" + kind + "Ref/>");
      expect(part).toContain("<w:separator/>");
      expect(part).toContain("<w:continuationSeparator/>");
    }
    expect(next.pkg.parts.get("word/footnotes.xml")!.content).toContain("&lt;detail&gt;");
    const again = await reopen(next.model, next.pkg);
    expect(again.pkg.parts.get("word/footnotes.xml")).toEqual(next.pkg.parts.get("word/footnotes.xml"));
  });

  it("retains existing notes, separators and custom part paths when reordering and deleting", async () => {
    const original = '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Older</w:t></w:r></w:p></w:footnote>';
    const separator = '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>';
    const name = "word/custom/notes.xml";
    const { model, pkg } = await loadDocx(
      p("Top") + '<w:p><w:r><w:t>Bottom</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
      {
        parts: { [name]: `<w:footnotes xmlns:w="${W_NS}">${separator}${original}</w:footnotes>` },
        relationships: [["rId1", "footnotes", "custom/notes.xml"]],
        contentTypes: [[name, "footnotes"]],
      }
    );
    const added = edit(model, { op: "insertNote", block: idAt(model, 0), text: "Earlier", note: foot });
    expect(added.model.metadata.footnotes?.map((note) => note.id)).toEqual([2, 1]);
    const next = await reopen(added.model, pkg);
    expect(next.model.metadata.footnotes).toMatchObject([{ id: 1, text: "Earlier" }, { id: 2, text: "Older" }]);
    expect(added.model.metadata.footnotes?.map((note) => note.id)).toEqual([2, 1]);
    const originalRenumbered = original.replace('w:id="1"', 'w:id="2"');
    expect(next.pkg.parts.get(name)!.content).toContain(originalRenumbered);
    expect(next.pkg.parts.has("word/footnotes.xml")).toBe(false);
    const removed = edit(next.model, { op: "deleteNote", note: { ...foot, id: 1 } });
    expect(removed.results[0].removed).toHaveLength(1);
    const saved = await reopen(removed.model, next.pkg);
    expect(saved.model.metadata.footnotes).toMatchObject([{ id: 2, text: "Older" }]);
    expect(saved.pkg.parts.get(name)!.content).toContain(separator + originalRenumbered);
    expect(saved.pkg.parts.get("word/document.xml")!.content).not.toContain('<w:footnoteReference w:id="1"/>');
    expect(bodyTexts(saved.model)).toEqual(["Top", "Bottom"]);
  });

  it("edits a pinned note story, retains the table and removes the last definition on deletion", async () => {
    const { model, pkg } = await loadDocx(table([["First", "Second"]]));
    const block = indexDocxBlocks(model).entries[2].id;
    const ops = [{ op: "insertNote", block, note: end, text: "New note" }];
    const inserted = edit(model, ...ops);
    const pinned = pinDocxOps(ops, inserted.results);
    const noteBlock = inserted.results[0].created[0];
    const updated = edit(model, ...pinned, { op: "replaceText", block: noteBlock, find: "New", replace: "Updated" });
    const next = await reopen(updated.model, pkg);
    expect(next.model.metadata.endnotes).toMatchObject([{ text: "Updated note" }]);
    expect(next.pkg.parts.get("word/document.xml")!.content).toMatch(/Second<\/w:t>.*?<w:endnoteReference/s);
    const removed = edit(next.model, { op: "deleteNote", note: { ...end, id: 1 } });
    const saved = await reopen(removed.model, next.pkg);
    expect(saved.model.metadata.endnotes ?? []).toEqual([]);
    expect(saved.pkg.parts.get("word/endnotes.xml")!.content).not.toContain("Updated note");
    expect(saved.pkg.parts.get("word/document.xml")!.content).not.toContain("w:endnoteReference");
    expect(saved.model.nodes[0]).toMatchObject({ type: "table", rows: [{ cells: [{}, {}] }] });
  });

  it("preserves a native number on later edits to the imported note", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const inserted = edit(model, { op: "insertNote", block: idAt(model, 0), note: foot, text: "Text" });
    const next = await reopen(inserted.model, pkg);
    const block = indexDocxBlocks(next.model, "footnote").entries[0].id;
    const updated = edit(next.model,
      { op: "setText", block, text: "Revised" },
      { op: "formatText", block, style: { italic: true } }
    );
    const saved = await reopen(updated.model, next.pkg);
    expect(saved.model.metadata.footnotes).toMatchObject([{ text: "Revised", nodes: [{ children: [{ style: { italic: true } }] }] }]);
    expect(saved.pkg.parts.get("word/footnotes.xml")!.content.match(/<w:footnoteRef\/>/g)).toHaveLength(1);
  });

  it("does not touch unordered note ids on unrelated edits or discard protected content", async () => {
    const notes = `<w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="5">${p("Five")}</w:footnote>` +
      '<w:footnote w:id="3"><w:p><w:bookmarkStart w:id="2" w:name="n"/><w:r><w:t>Three</w:t></w:r>' +
      '<w:bookmarkEnd w:id="2"/></w:p></w:footnote></w:footnotes>';
    const refs = '<w:p><w:r><w:footnoteReference w:id="5"/></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>';
    const { model, pkg } = await loadDocx(refs + p("Body"), {
      parts: { "word/footnotes.xml": notes },
      relationships: [["rId1", "footnotes", "footnotes.xml"]],
      contentTypes: [["word/footnotes.xml", "footnotes"]],
    });
    const changed = edit(model, { op: "setText", block: idAt(model, 1), text: "More" });
    const next = await reopen(changed.model, pkg);
    expect(next.pkg.parts.get("word/footnotes.xml")!.content).toBe(notes);
    expect(next.pkg.parts.get("word/document.xml")!.content).toContain(refs);
    expect(applyDocxOps(model, [{ op: "deleteNote", note: { ...foot, id: 3 } }])).toMatchObject({
      ok: false, error: { code: "protected_content", protected: ["bookmark"] },
    });
  });

  it("keeps hyperlinks on both sides of the marker and supports fresh paragraphs", async () => {
    const body = '<w:p><w:hyperlink r:id="rId1"><w:r><w:t>Link text</w:t></w:r></w:hyperlink></w:p>';
    const { model, pkg } = await loadDocx(body, {
      relationships: [["rId1", "hyperlink", "https://example.org/"]],
    });
    const updated = edit(model,
      { op: "insertNote", block: idAt(model, 0), find: "Link", note: foot, text: "Source" },
      { op: "insertParagraphs", paragraphs: [{ text: "New" }], ids: ["fresh"] },
      { op: "insertNote", block: "fresh", note: end, text: "Details" }
    );
    const next = await reopen(updated.model, pkg);
    expect(next.pkg.parts.get("word/document.xml")!.content).toMatch(
      /<\/w:hyperlink><w:r>.*?<w:footnoteReference w:id="1"\/><\/w:r><w:hyperlink r:id="rId1">/s
    );
    expect(bodyTexts(next.model)).toEqual(["Link text", "New"]);
    expect(next.model.nodes[1]).toMatchObject({
      children: [{ text: "New" }, { noteReference: { kind: "endnote", id: 1 } }],
    });
  });

  it("rejects invalid note targets and ambiguous quotes without mutating the model", async () => {
    const { model } = await loadDocx(p("A and A"));
    const insert = { op: "insertNote", block: idAt(model, 0), note: foot, text: "Note" };
    for (const op of [
      { ...insert, note: { kind: "custom" } }, { ...insert, note: { ...foot, id: 1 } },
      { ...insert, occurrence: 1 }, { ...insert, text: "\0" },
      { op: "deleteNote", note: { ...end, id: -1 } },
    ]) expect(applyDocxOps(model, [op])).toMatchObject({ ok: false, error: { code: "invalid_op" } });
    expect(applyDocxOps(model, [{ ...insert, find: "A" }])).toMatchObject({ ok: false, error: { code: "text_ambiguous" } });
    expect(applyDocxOps(model, [insert, { op: "deleteNote", note: { ...end, id: 1 } }])).toMatchObject({
      ok: false, error: { code: "block_not_found" },
    });
    expect(model.metadata.footnotes).toBeUndefined();
  });

  it("requires explicit removal of a note before deleting its only anchor block", async () => {
    const { model, pkg } = await loadDocx(p("First") + p("Last"));
    const block = idAt(model, 0);
    const added = edit(model, { op: "insertNote", block, text: "Keep", note: foot });
    const remove = { op: "deleteBlock", block };
    expect(applyDocxOps(added.model, [remove])).toMatchObject({
      ok: false, error: { code: "unsupported_target", message: expect.stringContaining("deleteNote") },
    });
    const removed = edit(added.model, { op: "deleteNote", note: { ...foot, id: 1 } }, remove);
    const saved = await reopen(removed.model, pkg);
    expect(saved.model.metadata.footnotes ?? []).toEqual([]);
    expect(bodyTexts(saved.model)).toEqual(["Last"]);
  });
});

it("reuses a native note from a table cell without duplicating the note body", async () => {
  const { model, pkg } = await loadDocx(p("Source") + table([["Heading"]]));
  const first = edit(model, { op: "insertNote", block: idAt(model, 0), note: foot, text: "Definition" });
  const block = indexDocxBlocks(first.model).entries.find(entry => entry.cellPath)!.id;
  const note = { ...foot, id: first.model.metadata.footnotes![0]!.id };
  const second = edit(first.model, { op: "insertNote", block, note });
  const saved = await reopen(second.model, pkg);
  expect(saved.model.metadata.footnotes).toHaveLength(1);
  expect(saved.pkg.parts.get("word/document.xml")!.content.match(/<w:footnoteReference\b/g)).toHaveLength(2);
  expect(applyDocxOps(first.model, [{ op: "insertNote", block, note, text: "Replacement" }]).ok).toBe(false);
  expect(applyDocxOps(first.model, [{ op: "insertNote", block, note: { ...foot, id: 999 } }]).ok).toBe(false);
});
