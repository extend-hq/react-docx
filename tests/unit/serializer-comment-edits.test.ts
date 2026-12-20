import { describe, expect, it } from "vitest";
import { W_NS, loadDocx, reopen } from "./document-fixtures";
import { modelToDocumentXml } from "@extend-ai/react-docx-serializer";

const body =
  '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Hello</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>';
const reply =
  '<w:comment w:id="4" w:author="Pat"><w:p w14:paraId="44444444"><w:r><w:rPr><w:i/></w:rPr><w:t>Keep me</w:t></w:r></w:p></w:comment>';

async function fixture(legacy = false) {
  return loadDocx(body, {
    parts: {
      "word/comments.xml":
        `<w:comments xmlns:w="${W_NS}" ${
          legacy ? "" : 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
        }>` +
        '<w:comment w:id="1" w:author="Lee" w:initials="LL">' +
        `<w:p${
          legacy ? "" : ' w14:paraId="22222222"'
        }><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:annotationRef/></w:r>` +
        "<w:r><w:rPr><w:b/></w:rPr><w:t>Original</w:t></w:r></w:p>" +
        `<w:p ${legacy ? "" : 'w14:paraId="11111111"'}><w:r><w:t>Earlier text</w:t></w:r></w:p>` +
        `</w:comment>${legacy ? "" : reply}</w:comments>`,
      ...(legacy
        ? {}
        : {
            "word/commentsExtended.xml":
              '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
              '<w15:commentEx w15:paraId="11111111" w15:done="0"/>' +
              '<w15:commentEx w15:paraId="44444444" w15:paraIdParent="22222222"/></w15:commentsEx>',
            "word/commentsIds.xml":
              '<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">' +
              '<w16cid:commentId w16cid:paraId="11111111" w16cid:durableId="AAAAAAAA"/>' +
              '<w16cid:commentId w16cid:paraId="44444444" w16cid:durableId="BBBBBBBB"/></w16cid:commentsIds>',
            "word/commentsExtensible.xml":
              '<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">' +
              '<w16cex:commentExtensible w16cex:durableId="AAAAAAAA"/>' +
              '<w16cex:commentExtensible w16cex:durableId="BBBBBBBB"/></w16cex:commentsExtensible>',
          }),
    },
    relationships: [["rId1", "comments", "comments.xml"]],
    contentTypes: [["word/comments.xml", "comments"]],
  });
}

describe("native comment persistence", () => {
  it("edits text while retaining the thread, formatting, author, and untouched reply", async () => {
    const { model, pkg } = await fixture();
    const original = pkg.parts.get("word/comments.xml")!.content;
    const text = "Text & <proposal>\n\t another line 🟢";
    Object.assign(model.metadata.comments![0]!, { text, nodes: undefined });
    model.metadata.commentEdits = { editedIds: [1], deletedIds: [] };
    const next = await reopen(model, pkg);
    expect(next.model.metadata.comments).toMatchObject([
      { id: 1, text, author: "Lee", initials: "LL", extendedParagraphId: "11111111" },
      { id: 4, text: "Keep me", parentId: 1 },
    ]);
    const xml = next.pkg.parts.get("word/comments.xml")!.content;
    expect(xml).toContain(reply);
    expect(xml).toContain("<w:annotationRef/>");
    expect(xml).toContain('<w:pStyle w:val="CommentText"/>');
    expect(xml).toContain("<w:b/>");
    expect(xml).toContain("<w:br/>");
    expect(xml).toContain("<w:tab/>");
    expect(xml).not.toContain("Earlier text");
    expect(next.pkg.parts.get("word/commentsExtended.xml")!.content).toContain(
      'w15:paraIdParent="11111111"'
    );
    expect(pkg.parts.get("word/comments.xml")!.content).toBe(original);
  });

  it("preserves new threaded replies to legacy comments", async () => {
    const { model, pkg } = await fixture(true);
    model.metadata.comments![0]!.extendedParagraphId = "11111111";
    model.metadata.comments!.push({
      id: 2,
      text: "A\nreply",
      extendedParagraphId: "22222222",
      parentId: 1,
      isNew: true,
      author: 'A & "B"',
    });
    const next = await reopen(model, pkg);
    expect(next.model.metadata.comments).toMatchObject([
      { id: 1, text: "Original\nEarlier text", extendedParagraphId: "11111111" },
      { id: 2, text: "A\nreply", parentId: 1, author: 'A & "B"' },
    ]);
    expect(next.pkg.parts.get("word/_rels/document.xml.rels")!.content).toContain(
      "relationships/commentsExtended"
    );
  });

  it("deletes only the selected reply and its extension metadata", async () => {
    const { model, pkg } = await fixture();
    model.metadata.comments!.pop();
    model.metadata.commentEdits = { editedIds: [], deletedIds: [4] };
    const next = await reopen(model, pkg);
    expect(next.model.metadata.comments?.map((c) => c.id)).toEqual([1]);
    for (const part of ["commentsExtended", "commentsIds", "commentsExtensible"]) {
      const xml = next.pkg.parts.get(`word/${part}.xml`)!.content;
      expect(xml).not.toMatch(/44444444|BBBBBBBB/);
      expect(xml).toMatch(/11111111|AAAAAAAA/);
    }
  });

  it("deletes the last remaining thread without resurrecting any entries", async () => {
    const { model, pkg } = await fixture();
    model.metadata.comments = [];
    model.metadata.commentEdits = { editedIds: [], deletedIds: [1, 4] };
    const next = await reopen(model, pkg);
    expect(next.model.metadata.comments ?? []).toEqual([]);
    for (const part of ["comments", "commentsExtended", "commentsIds", "commentsExtensible"]) {
      expect(next.pkg.parts.get(`word/${part}.xml`)?.content ?? "").not.toMatch(
        /11111111|44444444|AAAAAAAA|BBBBBBBB/
      );
    }
  });

  it("does not restore deleted ranges between blocks and preserves unrelated markers", async () => {
    const { model, pkg } = await loadDocx(
      '<w:bookmarkStart w:id="1" w:name="Keep"/><w:commentRangeStart w:id="1"/>' +
        "<w:p><w:r><w:t>Text</w:t></w:r></w:p>" +
        '<w:commentRangeEnd w:id="1"/><w:bookmarkEnd w:id="1"/>'
    );
    model.metadata.commentEdits = { deletedIds: [1], editedIds: [] };
    const xml = await modelToDocumentXml(model, pkg);
    expect(xml).not.toContain("w:commentRange");
    expect(xml).toContain("w:bookmarkStart");
    expect(xml).toContain("w:bookmarkEnd");
    const next = await reopen(model, pkg);
    expect(next.pkg.parts.get("word/document.xml")!.content).not.toContain("w:commentRange");
  });

  it("retains new comments that reuse numeric ids while removing stale threading", async () => {
    const { model, pkg } = await fixture();
    model.metadata.comments![1] = {
      id: 4,
      text: "A new comment",
      extendedParagraphId: "55555555",
      isNew: true,
      author: "Lee",
    };
    model.metadata.commentEdits = { editedIds: [], deletedIds: [4] };
    const next = await reopen(model, pkg);
    expect(next.model.metadata.comments![1]).toMatchObject({ id: 4, text: "A new comment" });
    expect(next.model.metadata.comments![1]!.parentId).toBeUndefined();
    expect(next.pkg.parts.get("word/commentsExtended.xml")!.content).not.toContain("44444444");
  });
});
