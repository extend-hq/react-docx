import { describe, expect, it } from "vitest";
import type { DocModel, ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { editInlineBreak } from "../../packages/agent/src/inline-break";
import { apply, parse } from "../../packages/agent/src/layout-ops";
import { paragraphText } from "../../packages/agent/src/text";
import { loadDocx, p, reopen, savedBody } from "./agent-fixtures";

function first(model: DocModel) {
  const paragraph = model.nodes[0];
  if (paragraph?.type !== "paragraph") throw new Error("Expected a paragraph");
  return paragraph;
}

describe("inline breaks", () => {
  it("preserves formatting, anchors, and XML escaping across insertion, removal and reopen", async () => {
    const { model, pkg } = await loadDocx(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A &amp; B</w:t></w:r>' +
      '<w:bookmarkStart w:id="2" w:name="Next"/><w:r><w:t>C</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>'
    );
    const original = first(model);
    const edited = editInlineBreak(original, "insert", "page", 2);
    expect(paragraphText(original)).toBe("A & BC");
    expect(edited).toMatchObject({ bookmarks: [{ childIndex: 3 }] });
    const saved = await reopen({ ...model, nodes: [edited] }, pkg);
    const next = first(saved.model);
    expect(paragraphText(next)).toBe("A \n& BC");
    expect(next.children).toEqual(edited.children);
    expect(next.sourceXml).toContain('<w:t xml:space="preserve">A </w:t><w:br w:type="page"/>');
    expect(next.sourceXml).toContain("&amp; B");
    expect(next).toMatchObject({ bookmarks: [{ childIndex: 3 }] });
    const removed = editInlineBreak(next, "remove", "page");
    expect(removed).toMatchObject({ bookmarks: [{ childIndex: 2 }] });
    const final = await reopen({ ...saved.model, nodes: [removed] }, saved.pkg);
    expect(paragraphText(first(final.model))).toBe("A & BC");
    expect(first(final.model).sourceXml).not.toContain("<w:br");
  });

  it("disambiguates repeated breaks by UTF-16 offset and ignores other break kinds", async () => {
    const { model, pkg } = await loadDocx(
      '<w:p><w:r><w:t>🌎</w:t><w:cr/><w:br w:type="column"/><w:br/><w:br w:type="column"/>' +
      '<w:br w:type="page"/><w:br w:type="textWrapping"/></w:r></w:p>'
    );
    const original = first(model);
    expect(() => editInlineBreak(original, "remove", "column")).toThrow(/offset/);
    expect(() => editInlineBreak(original, "remove", "page", 3)).toThrow(/matching/);
    const removed = editInlineBreak(original, "remove", "column", 5);
    const noCr = editInlineBreak(removed, "remove", "line", 2);
    const line = editInlineBreak(noCr, "insert", "line", 2);
    const xml = await savedBody({ ...model, nodes: [line] }, pkg);
    expect(xml).toContain('<w:br/><w:br w:type="column"/><w:br/><w:br w:type="page"/><w:br w:type="textWrapping"/>');
    expect(xml).not.toContain("<w:cr");
  });

  it("retains hyperlink targets when a run is split", async () => {
    const { model, pkg } = await loadDocx(
      '<w:p><w:hyperlink w:anchor="Target"><w:r><w:t>jump</w:t></w:r></w:hyperlink></w:p>'
    );
    const edited = editInlineBreak(first(model), "insert", "line", 2);
    const saved = await reopen({ ...model, nodes: [edited] }, pkg);
    const next = first(saved.model);
    expect(next.sourceXml).toContain('<w:hyperlink w:anchor="Target">');
    expect(paragraphText(next)).toBe("ju\nmp");
    expect(next.children).toEqual(edited.children);
  });

  it("round-trips an empty paragraph and a paragraph created without source XML", async () => {
    const { model, pkg } = await loadDocx("<w:p/>");
    const empty = editInlineBreak(first(model), "insert", "column");
    const fresh: ParagraphNode = { type: "paragraph", blockId: "fresh", children: [{ type: "text", text: "One two" }] };
    const add = parse({ op: "insertBreak", block: "fresh", pageSetup: { breakType: "page", offset: 3 } });
    const page = apply({ ...model, nodes: [empty, fresh] }, add, {});
    expect(page.result.changed).toEqual(["fresh"]);
    const saved = await reopen(page.model, pkg);
    expect(first(saved.model).sourceXml).toContain('<w:br w:type="column"/>');
    expect(paragraphText(first(saved.model))).toBe("\n");
    expect(saved.model.nodes[1].sourceXml).toContain('<w:br w:type="page"/>');
    const remove = parse({ op: "removeBreak", block: first(saved.model).blockId, pageSetup: { breakType: "column" } });
    const cleared = apply(saved.model, remove, {});
    const final = await reopen(cleared.model, saved.pkg);
    expect(paragraphText(first(final.model))).toBe("");
  });

  it("keeps existing tracked changes intact and refuses edits within a pending insertion", async () => {
    const revision = '<w:ins w:id="2" w:author="Editor"><w:r><w:t>keep</w:t></w:r></w:ins>';
    const { model, pkg } = await loadDocx(
      '<w:p><w:del w:id="1" w:author="Editor"><w:r><w:br w:type="page"/></w:r></w:del>' +
      '<w:r><w:t>first</w:t></w:r>' + revision + '</w:p>'
    );
    const original = first(model);
    expect(() => editInlineBreak(original, "insert", "line", 7)).toThrow(/markup/);
    expect(() => editInlineBreak(original, "remove", "page")).toThrow(/matching/);
    const edited = editInlineBreak(original, "insert", "column");
    expect(await savedBody({ ...model, nodes: [edited] }, pkg))
      .toContain(revision + '<w:r><w:br w:type="column"/></w:r>');
  });

  it("places a leading break after paragraph properties and before bookmarked revisions", async () => {
    const properties = '<w:pPr><w:keepNext/></w:pPr>';
    const bookmark = '<w:bookmarkStart w:id="1" w:name="Target"/>';
    const revision = '<w:ins w:id="2" w:author="Editor"><w:r><w:t>keep</w:t></w:r></w:ins>';
    const { model, pkg } = await loadDocx(
      '<w:p>' + properties + bookmark + revision + '<w:bookmarkEnd w:id="1"/></w:p>'
    );
    const edited = editInlineBreak(first(model), "insert", "page", 0);
    expect(edited).toMatchObject({ bookmarks: [{ childIndex: 1 }] });
    const saved = await reopen({ ...model, nodes: [edited] }, pkg);
    expect(first(saved.model).sourceXml)
      .toContain(properties + '<w:r><w:br w:type="page"/></w:r>' + bookmark + revision);
    expect(first(saved.model)).toMatchObject({ bookmarks: [{ childIndex: 1 }] });
    const removed = editInlineBreak(first(saved.model), "remove", "page", 0);
    expect(removed).toMatchObject({ bookmarks: [{ childIndex: 0 }] });
  });

  it("refuses invalid offsets, malformed XML and mismatched text", async () => {
    const { model } = await loadDocx(p("a🌎b"));
    const original = first(model);
    for (const offset of [-1, 0.5, 2, 5, Infinity]) {
      expect(() => editInlineBreak(original, "insert", "page", offset)).toThrow(/offset/);
    }
    for (const sourceXml of [p("wrong"), "<w:p>"]) {
      expect(() => editInlineBreak({ ...original, sourceXml }, "insert", "line", 3)).toThrow(/markup/);
    }
  });
});
