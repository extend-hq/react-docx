import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { DocxEditorViewer, useDocxEditor } from "../../packages/react-viewer/src/editor";
import { describe, it, expect } from "vitest";
import { applyDocxOps, readDocx } from "@extend-ai/react-docx-agent";
import { loadDocx, p, table, savedBody, reopen, bodyTexts, type LoadedDocx } from "./agent-fixtures";

function edit({ model, pkg }: LoadedDocx, ...ops: unknown[]) {
  const result = applyDocxOps(model, ops, { basePackage: pkg });
  if (!result.ok) throw new Error(JSON.stringify(result.error));
  return result.model;
}

const block = "body/0";

describe("Word fields and bookmarks", () => {
  it("inserts cached page counters at a quote and updates or unlinks them after reopening", async () => {
    const doc = await loadDocx("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Page N of N</w:t></w:r></w:p>");
    const changed = edit(
      doc,
      { op: "insertField", block, find: "N", occurrence: 1, field: { code: "PAGE" }, text: "3" },
      { op: "insertField", block, find: "N", field: { code: "NUMPAGES" }, text: "7" }
    );
    const opened = await reopen(changed, doc.pkg);
    expect(bodyTexts(opened.model)).toEqual(["Page 3 of 7"]);
    expect(readDocx(opened.model, { formatting: true }).blocks[0]!.fields).toEqual([
      { index: 1, kind: "field", code: "PAGE", result: "3" },
      { index: 2, kind: "field", code: "NUMPAGES", result: "7" },
    ]);
    const updated = edit(
      opened,
      { op: "editField", block, field: { index: 2, code: "SECTIONPAGES", format: "ROMAN" }, text: "X" },
      { op: "deleteField", block, field: { index: 1, keepText: true } }
    );
    const saved = await savedBody(updated, opened.pkg);
    expect(saved).toContain(" SECTIONPAGES \\* ROMAN ");
    expect(saved).not.toContain("> PAGE ");
    const second = await reopen(updated, opened.pkg);
    expect(bodyTexts(second.model)).toEqual(["Page 3 of X"]);
    expect(second.model.nodes[0]).toMatchObject({
      children: [
        { text: "Page ", style: { bold: true } },
        { text: "3", style: { bold: true } },
        { text: " of ", style: { bold: true } },
        { text: "X", style: { bold: true } },
      ],
    });
    expect(bodyTexts(edit(second, { op: "deleteField", block, field: { index: 1 } }))).toEqual([
      "Page 3 of ",
    ]);
    expect(bodyTexts(doc.model)).toEqual(["Page N of N"]);
  });

  it("creates bookmark anchors across formatted runs, linked references and TOC fields", async () => {
    const doc = await loadDocx(
      "<w:p><w:r><w:t>Before ta</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>rget after</w:t></w:r></w:p>" +
        p("See ") +
        p("") +
        p("Chapter", '<w:pStyle w:val="Heading1"/><w:outlineLvl w:val="0"/>')
    );
    const model = edit(
      doc,
      { op: "addBookmark", block, find: "target", field: { name: "Mark_1" } },
      { op: "insertField", block: "body/1", field: { code: "REF", name: "Mark_1" } },
      { op: "insertField", block: "body/1", field: { code: "PAGEREF", name: "Mark_1" }, text: "4" },
      { op: "insertField", block: "body/2", field: { code: "TOC", levels: 2 } }
    );
    const xml = await savedBody(model, doc.pkg);
    expect(xml).toContain('w:dirty="true"');
    expect(xml).toContain(' TOC \\o "1-2" \\h \\z \\u ');
    expect(xml).toContain(" REF Mark_1 \\h ");
    const opened = await reopen(model, doc.pkg);
    expect(bodyTexts(opened.model)).toEqual(["Before target after", "See target4", "Chapter", "Chapter"]);
    expect(readDocx(opened.model, { formatting: true }).blocks[0]!.fields).toEqual([
      { index: 1, kind: "bookmark", name: "Mark_1", result: "target" },
    ]);
    expect(opened.model.nodes[1]).toMatchObject({
      children: [{ text: "See " }, { text: "target", link: "#Mark_1" }, { text: "4", link: "#Mark_1" }],
    });
    const without = edit(opened, { op: "deleteBookmark", block, field: { name: "Mark_1" } });
    expect(await savedBody(without, opened.pkg)).not.toContain("<w:bookmark");
    expect(bodyTexts(without)).toEqual(bodyTexts(opened.model));
  });

  it("supports simple fields inside cells and fields in newly inserted paragraphs", async () => {
    const doc = await loadDocx(
      table([['<w:p><w:fldSimple w:instr=" DATE "><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>']])
    );
    const id = readDocx(doc.model).blocks[1]!.id;
    const updated = edit(
      doc,
      { op: "editField", block: id, field: { index: 1 }, text: "A & B" },
      { op: "insertParagraphs", paragraphs: [{ text: "New" }], ids: ["new"] },
      { op: "insertField", block: "new", field: { code: "PAGE", position: "before" } }
    );
    const opened = await reopen(updated, doc.pkg);
    expect(readDocx(opened.model).blocks.map((view) => view.text)).toEqual([undefined, "A & B", "1New"]);
  });

  it("keeps page fields dynamic inside a footer", async () => {
    const doc = await loadDocx(p("Body") + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + p("Next"), {
      relationships: [["rId2", "footer", "footer1.xml"]],
      sectionProperties: '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/></w:sectPr>',
      parts: {
        "word/footer1.xml":
          '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          p("Page ") +
          "</w:ftr>",
      },
      contentTypes: [["word/footer1.xml", "footer"]],
    });
    const id = readDocx(doc.model, { story: "footer", formatting: true }).blocks[0]!.id;
    const model = edit(doc, { op: "insertField", block: id, field: { code: "PAGE" } });
    const models = [model, (await reopen(model, doc.pkg)).model];
    function Viewer({ model }: Pick<LoadedDocx, "model">) {
      return createElement(DocxEditorViewer, {
        editor: useDocxEditor({ starterModel: model }),
        mode: "read-only",
      });
    }
    for (const current of models) {
      expect(readDocx(current, { story: "footer", formatting: true }).blocks[0]!.fields).toEqual([
        { index: 1, kind: "field", code: "PAGE", result: "1" },
      ]);
      const pages = renderToStaticMarkup(createElement(Viewer, { model: current })).split(
        'data-docx-page-index="'
      );
      expect(pages[1]).toContain(">1<");
      expect(pages[2]).toContain(">2<");
    }
  });

  it("targets live fields in new sections before the first export", async () => {
    const doc = await loadDocx(p("Body"));
    const created = edit(
      doc,
      { op: "addBookmark", block, field: { name: "Title" } },
      { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Page {PAGE} of {NUMPAGES}" }
    );
    const view = readDocx(created, { story: "header", formatting: true }).blocks[0]!;
    const changed = edit(
      { model: created, pkg: doc.pkg },
      { op: "editField", block: view.id, field: { index: 2, code: "SECTIONPAGES" }, text: "5" },
      { op: "insertField", block: view.id, field: { code: "REF", name: "Title" } }
    );
    const opened = await reopen(changed, doc.pkg);
    expect(
      readDocx(opened.model, { story: "header", formatting: true }).blocks[0]!.fields?.map((i) => i.code)
    ).toEqual(["PAGE", "SECTIONPAGES", "REF Title \\h"]);
    expect(view.fields?.map((i) => i.code)).toEqual(["PAGE", "NUMPAGES"]);
  });

  it("round-trips native content controls with unique ids and edited values", async () => {
    const doc = await loadDocx(p("Name"));
    const changed = edit(
      doc,
      { op: "insertControl", block, find: "Name", field: { kind: "text", tag: "name" } },
      { op: "insertControl", block, field: { kind: "checkbox" } },
      { op: "insertControl", block, field: { kind: "dropdown", options: ["one", "two"] } },
      { op: "editControl", block, field: { index: 1, title: "A & B" }, text: "new" },
      { op: "editControl", block, field: { index: 2, checked: true } },
      { op: "editControl", block, field: { index: 3 }, text: "two" }
    );
    const opened = await reopen(changed, doc.pkg);
    const fields = readDocx(opened.model, { formatting: true }).blocks[0]!.fields!;
    expect(fields.map((field) => field.control?.id)).toEqual([1, 2, 3]);
    expect(fields.map((field) => field.result)).toEqual(["new", "☒", "two"]);
    expect(opened.model.nodes[0]).toMatchObject({
      children: [
        { type: "form-field", title: "A & B", tag: "name", value: "new" },
        { type: "form-field", checked: true },
        { type: "form-field", value: "two" },
      ],
    });
    const deleted = edit(opened, { op: "deleteControl", block, field: { index: 1, keepText: true } });
    expect(readDocx(deleted).blocks[0]).toMatchObject({ text: "new☒two" });
    expect(readDocx(deleted, { formatting: true }).blocks[0]!.fields).toHaveLength(2);
  });

  it("removes both ends of an imported multi-paragraph bookmark without disturbing other markers", async () => {
    const doc = await loadDocx(
      '<w:p><w:bookmarkStart w:id="42" w:name="Span"/><w:r><w:t>Left</w:t></w:r></w:p>' +
        p("Center") +
        '<w:p><w:r><w:t>Right</w:t></w:r><w:bookmarkEnd w:id="42"/><w:bookmarkStart w:id="43" w:name="Other"/><w:bookmarkEnd w:id="43"/></w:p>'
    );
    const changed = edit(doc, { op: "deleteBookmark", block, field: { name: "Span" } });
    const saved = await savedBody(changed, doc.pkg);
    expect(saved).not.toContain('w:id="42"');
    expect(saved).toContain('w:name="Other"');
    expect(bodyTexts((await reopen(changed, doc.pkg)).model)).toEqual(["Left", "Center", "Right"]);
  });

  it("wraps mixed formatting in rich text and retains both styles when unwrapping", async () => {
    const doc = await loadDocx(
      "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>two</w:t></w:r></w:p>"
    );
    const changed = edit(doc, { op: "insertControl", block, field: { kind: "richText" }, find: "onetwo" });
    const opened = await reopen(changed, doc.pkg);
    const removed = edit(opened, { op: "deleteControl", block, field: { index: 1, keepText: true } });
    expect((await reopen(removed, opened.pkg)).model.nodes[0]).toMatchObject({
      children: [
        { text: "one", style: { bold: true } },
        { text: "two", style: { italic: true } },
      ],
    });
  });

  it("rejects external instructions, missing or duplicate anchors and protected edits atomically", async () => {
    const doc = await loadDocx(
      '<w:p><w:bookmarkStart w:id="2" w:name="Mark"/><w:r><w:t>text</w:t></w:r><w:bookmarkEnd w:id="2"/>' +
        '<w:fldSimple w:instr=" PAGE " w:fldLock="1"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'
    );
    for (const op of [
      { op: "insertField", block, field: { code: "INCLUDETEXT" } },
      { op: "insertField", block, field: { code: "REF", name: 'Mark \\h "injection"' } },
      { op: "insertField", block, field: { code: "PAGE", extra: true } },
      { op: "insertField", block, field: { code: "REF", name: "Absent" } },
      { op: "addBookmark", block, field: { name: "mark" } },
      { op: "editField", block, field: { index: 2 }, text: "3" },
      { op: "deleteControl", block, field: { index: 1 } },
      { op: "insertControl", block, field: { kind: "date" }, text: "2025-02-30" },
    ]) {
      expect(applyDocxOps(doc.model, [op])).toMatchObject({ ok: false });
    }
    expect(bodyTexts(doc.model)).toEqual(["text1"]);
  });
});
