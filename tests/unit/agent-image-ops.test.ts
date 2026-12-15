import { describe, expect, it } from "vitest";
import { applyDocxOps, indexDocxBlocks, type DocxOp } from "@extend-ai/react-docx-agent";
import type { DocModel, ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { modelToDocumentXml } from "@extend-ai/react-docx-serializer";
import { bodyTexts, loadDocx, p, reopen, savedBody, table, W_NS } from "./agent-fixtures";

const png =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
const gif = "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==";
const block = "body/0";
const photos = (p: ParagraphNode) => p.children.filter((child) => child.type === "image");
const first = (model: DocModel) => photos(model.nodes[0] as ParagraphNode);
function edit(model: DocModel, ...ops: DocxOp[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result.model;
}

describe("picture editing", () => {
  it("inserts a real image at a text quote, preserving adjacent run styles", async () => {
    const { model, pkg } = await loadDocx(
      "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Word A Word B</w:t></w:r></w:p>"
    );
    const updated = edit(model, {
      op: "insertImage",
      block,
      find: "Word",
      occurrence: 2,
      image: { dataBase64: gif, widthPx: 120, alt: 'A & "B"', placement: "before" },
    });
    expect(first(model)).toEqual([]);
    const saved = await reopen(updated, pkg);
    expect((saved.model.nodes[0] as ParagraphNode).children).toMatchObject([
      { type: "text", text: "Word A ", style: { bold: true } },
      { type: "image", alt: 'A & "B"', widthPx: 120, heightPx: 80, contentType: "image/gif" },
      { type: "text", text: "Word B", style: { bold: true } },
    ]);
    const [photo] = first(saved.model);
    expect(saved.pkg.binaryAssets.get(photo.partName!)).toEqual(new Uint8Array(Buffer.from(gif, "base64")));
    expect(saved.pkg.parts.get("word/_rels/document.xml.rels")?.content).toContain("/image");
    expect(saved.pkg.parts.get("[Content_Types].xml")?.content).toContain("image/gif");
  });

  it("resizes, replaces and removes only the selected picture over successive saves", async () => {
    const { model, pkg } = await loadDocx(p("Title"));
    const image = { dataBase64: png, widthPx: 100, alt: "Same" };
    const a = await reopen(
      edit(model, { op: "insertImage", block, image }, { op: "insertImage", block, image }),
      pkg
    );
    const b = await reopen(
      edit(
        a.model,
        { op: "replaceImage", block, image: { index: 2, dataBase64: gif } },
        { op: "resizeImage", block, image: { index: 2, heightPx: 64 } }
      ),
      a.pkg
    );
    expect(first(b.model)).toMatchObject([
      { contentType: "image/png", widthPx: 100, heightPx: 100 },
      { contentType: "image/gif", widthPx: 64, heightPx: 64, alt: "Same" },
    ]);
    const c = await reopen(edit(b.model, { op: "deleteImage", block, image: { index: 1 } }), b.pkg);
    expect(first(c.model)).toMatchObject([{ contentType: "image/gif" }]);
    const d = await reopen(edit(c.model, { op: "deleteImage", block, image: { index: 1 } }), c.pkg);
    expect(first(d.model)).toHaveLength(0);
    expect(bodyTexts(d.model)).toEqual(["Title"]);
  });

  it.each(["tight", "through", "square", "topAndBottom", "behindText", "inFrontOfText"] as const)(
    "exports %s position, crop and accessible description, then resets them",
    async (wrap) => {
      const { model, pkg } = await loadDocx(p("Body"));
      const image = { dataBase64: png, widthPx: 100, alt: "Same" };
      const a = await reopen(
        edit(model, { op: "insertImage", block, image }, { op: "insertImage", block, image }),
        pkg
      );
      const crop = { leftFraction: 0.1, bottomFraction: 0.25 };
      const updated = edit(a.model, {
        op: "formatImage",
        block,
        image: {
          index: 2,
          wrap,
          xPx: -6,
          yPx: 24,
          horizontalRelativeTo: "page",
          crop,
          alt: 'Test <&"1"',
        },
      });
      const xml = await modelToDocumentXml(updated, a.pkg);
      expect(xml).not.toContain("docx-picture-");
      expect(xml.match(/<a:srcRect\b/g)).toHaveLength(1);
      if (wrap === "tight" || wrap === "through") expect(xml).toContain("<wp:wrapPolygon");
      const b = await reopen(updated, a.pkg);
      const pictures = first(b.model);
      expect(pictures[0].crop).toBeUndefined();
      expect(pictures[1]).toMatchObject({
        alt: 'Test <&"1"',
        presentation: { sourceRectangle: crop },
        floating: {
          xPx: -6,
          yPx: 24,
          horizontalRelativeTo: "page",
          wrapType: ["behindText", "inFrontOfText"].includes(wrap) ? "none" : wrap,
        },
      });
      expect(!!pictures[1].floating?.behindDocument).toBe(wrap === "behindText");
      const c = await reopen(
        edit(b.model, {
          op: "formatImage",
          block,
          image: {
            index: 2,
            crop: {},
            wrap: "inline",
            alt: "New",
          },
        }),
        b.pkg
      );
      expect(first(c.model)[1]).toMatchObject({ alt: "New" });
      expect(first(c.model)[1].floating).toBeUndefined();
      expect(first(c.model)[1].crop).toBeUndefined();
      expect(first(c.model)[1].presentation?.sourceRectangle).toBeUndefined();
      expect(first(c.model)[1].src).toBe("data:image/png;base64," + png);
    }
  );

  it("re-crops and resizes a reopened picture from its original pixels", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const a = await reopen(
      edit(model, {
        op: "insertImage",
        block,
        image: {
          dataBase64: png,
          widthPx: 50,
          crop: { leftFraction: 0.25 },
        },
      }),
      pkg
    );
    const resized = edit(a.model, { op: "resizeImage", block, image: { index: 1, widthPx: 75 } });
    const b = await reopen(resized, a.pkg);
    expect(first(b.model)[0].presentation?.sourceRectangle).toEqual({ leftFraction: 0.25 });
    const recropped = edit(b.model, {
      op: "formatImage",
      block,
      image: {
        index: 1,
        crop: { rightFraction: 0.4 },
      },
    });
    expect(first(recropped)[0]).toMatchObject({
      src: "data:image/png;base64," + png,
      widthPx: 75,
      crop: { rightFraction: 0.4 },
    });
    const c = await reopen(recropped, b.pkg);
    expect(first(c.model)[0].presentation?.sourceRectangle).toEqual({ rightFraction: 0.4 });
    expect(first(c.model)[0].partName).toBe(first(a.model)[0].partName);
  });

  it("retains range markers while editing a picture in a marked paragraph", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const a = await reopen(
      edit(model, {
        op: "insertImage",
        block,
        image: {
          dataBase64: png,
          widthPx: 90,
        },
      }),
      pkg
    );
    const paragraph = a.model.nodes[0];
    const bookmark = '<w:bookmarkStart w:id="2" w:name="mark"/>';
    paragraph.sourceXml = paragraph
      .sourceXml!.replace("<w:r>", bookmark + "<w:r>")
      .replace("</w:p>", '<w:bookmarkEnd w:id="2"/></w:p>');
    const next = edit(
      a.model,
      { op: "resizeImage", block, image: { index: 1, widthPx: 120 } },
      { op: "formatImage", block, image: { index: 1, alt: "A & B" } }
    );
    const b = await reopen(next, a.pkg);
    expect(first(b.model)[0]).toMatchObject({ alt: "A & B", widthPx: 120, heightPx: 120 });
    expect(b.model.nodes[0].sourceXml).toContain(bookmark);
    const after = edit(b.model, { op: "deleteImage", block, image: { index: 1 } });
    const xml = await savedBody(after, b.pkg);
    expect(xml).toContain(bookmark);
    expect(xml).not.toContain("<w:drawing");
  });

  it("re-anchors within one paragraph and across a table, preserving picture data", async () => {
    const { model, pkg } = await loadDocx(p("One Two") + table([["Left", "Right half"]]));
    const a = await reopen(
      edit(model, {
        op: "insertImage",
        block,
        image: { dataBase64: png, widthPx: 32, alt: "Logo" },
      }),
      pkg
    );
    const moved = edit(a.model, {
      op: "moveImage",
      block,
      next: block,
      find: "One",
      image: { index: 1 },
    });
    expect((moved.nodes[0] as ParagraphNode).children).toMatchObject([
      { text: "One" },
      { type: "image" },
      { text: " Two" },
    ]);
    const entries = indexDocxBlocks(moved).entries;
    const next = edit(
      moved,
      { op: "moveImage", block, next: entries[2].id, image: { index: 1 } },
      {
        op: "moveImage",
        block: entries[2].id,
        next: entries[3].id,
        find: "half",
        image: { index: 1, placement: "before", wrap: "square", xPx: 8 },
      }
    );
    const b = await reopen(next, a.pkg);
    const cells = indexDocxBlocks(b.model).entries;
    expect(first(b.model)).toHaveLength(0);
    expect(photos(cells[2].node as ParagraphNode)).toHaveLength(0);
    expect((cells[3].node as ParagraphNode).children).toMatchObject([
      { text: "Right " },
      { type: "image", alt: "Logo", widthPx: 32, floating: { wrapType: "square", xPx: 8 } },
      { text: "half" },
    ]);
    expect(b.pkg.binaryAssets.size).toBe(1);
    expect(first(a.model)).toHaveLength(1);
  });

  it("leaves the original picture in place when a move would discard protected markup", async () => {
    const { model, pkg } = await loadDocx(
      p("One") +
        '<w:p><w:bookmarkStart w:id="2" w:name="mark"/><w:r><w:t>Two</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>'
    );
    const a = await reopen(edit(model, { op: "insertImage", block, image: { dataBase64: png } }), pkg);
    expect(
      applyDocxOps(a.model, [{ op: "moveImage", block, next: "body/1", image: { index: 1 } }])
    ).toMatchObject({ ok: false, error: { code: "protected_content" } });
    expect(first(a.model)).toHaveLength(1);
    expect(photos(a.model.nodes[1] as ParagraphNode)).toHaveLength(0);
  });

  it("inserts inside a table cell and keeps neighboring cells intact", async () => {
    const { model, pkg } = await loadDocx(table([["Old", "Next"]]));
    const cell = indexDocxBlocks(model).entries[1];
    const next = edit(model, { op: "insertImage", block: cell.id, image: { dataBase64: png, widthPx: 45 } });
    const b = await reopen(next, pkg);
    const entries = indexDocxBlocks(b.model).entries;
    expect(photos(entries[1].node as ParagraphNode)).toMatchObject([{ widthPx: 45 }]);
    expect((entries[2].node as ParagraphNode).children).toMatchObject([{ text: "Next" }]);
  });

  it.each(["header", "footer"] as const)("writes %s media and its own relationships", async (story) => {
    const root = story === "header" ? "hdr" : "ftr";
    const filename = story + "1.xml";
    const { model, pkg } = await loadDocx(p("Body"), {
      parts: {
        ["word/" +
        filename]: `<w:${root} xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${p(
          "Logo"
        )}${p("Destination")}</w:${root}>`,
      },
      contentTypes: [["word/" + filename, story]],
      relationships: [["rId1", story, filename]],
      sectionProperties: `<w:sectPr><w:${story}Reference w:type="default" r:id="rId1"/></w:sectPr>`,
    });
    const entry = indexDocxBlocks(model, story).entries[0];
    const next = edit(model, {
      op: "insertImage",
      block: entry.id,
      image: {
        dataBase64: png,
        widthPx: 50,
        crop: { leftFraction: 0.2 },
      },
    });
    const b = await reopen(next, pkg);
    expect(b.pkg.parts.get("word/_rels/" + filename + ".rels")?.content).toContain("/image");
    expect(photos(indexDocxBlocks(b.model, story).entries[0].node as ParagraphNode)).toMatchObject([
      {
        widthPx: 50,
        presentation: { sourceRectangle: { leftFraction: 0.2 } },
        data: new Uint8Array(Buffer.from(png, "base64")),
      },
    ]);
    expect(first(b.model)).toHaveLength(0);
    const [from, to] = indexDocxBlocks(b.model, story).entries;
    const moved = edit(b.model, { op: "moveImage", block: from.id, next: to.id, image: { index: 1 } });
    const c = await reopen(moved, b.pkg);
    const entries = indexDocxBlocks(c.model, story).entries;
    expect(photos(entries[0].node as ParagraphNode)).toHaveLength(0);
    expect(photos(entries[1].node as ParagraphNode)).toMatchObject([
      { widthPx: 50, presentation: { sourceRectangle: { leftFraction: 0.2 } } },
    ]);
  });

  it("rejects invalid or unsupported targets atomically", async () => {
    const { model, pkg } = await loadDocx(p("Two Two"));
    const initial = await savedBody(model, pkg);
    for (const image of [
      { dataBase64: "garbage" },
      { dataBase64: png, widthPx: 0 },
      { dataBase64: png, yPx: Infinity },
      { dataBase64: png, crop: { leftFraction: 0.5, rightFraction: 0.5 } },
      { dataBase64: png, crop: { topFraction: -1 } },
      { dataBase64: png, wrap: "inline", xPx: 12 },
      { dataBase64: png, contentType: "image/jpeg" },
      { dataBase64: png, src: "invalid" },
    ]) {
      expect(applyDocxOps(model, [{ op: "insertImage", block, image }])).toMatchObject({
        ok: false,
        error: { code: "invalid_op" },
      });
    }
    expect(applyDocxOps(model, [{ op: "deleteImage", block, image: { index: 1 } }])).toMatchObject({
      ok: false,
      error: { code: "unsupported_target" },
    });
    expect(
      applyDocxOps(model, [{ op: "insertImage", block, find: "Two", image: { dataBase64: png } }])
    ).toMatchObject({ ok: false, error: { code: "text_ambiguous" } });
    expect(await savedBody(model, pkg)).toEqual(initial);
  });

  it("guards protected source runs when regenerating surrounding content", async () => {
    const { model } = await loadDocx(
      '<w:p><w:bookmarkStart w:id="2" w:name="mark"/><w:r><w:t>Body</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>'
    );
    expect(applyDocxOps(model, [{ op: "insertImage", block, image: { dataBase64: png } }])).toMatchObject({
      ok: false,
      error: { code: "protected_content", protected: ["bookmark"] },
    });
  });
});
