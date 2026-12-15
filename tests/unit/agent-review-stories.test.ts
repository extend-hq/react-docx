import { describe, expect, it } from "vitest";
import { extractDocumentReviewSync, type DocModel } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, indexDocxBlocks } from "@extend-ai/react-docx-agent";
import { documentRevisions } from "../../packages/agent/src/review-stories";
import { loadDocx, reopen, W_NS } from "./agent-fixtures";

function tracked(id: number, text: string) {
  return `<w:ins w:id="${id}" w:author="Editor"><w:r><w:t>${text}</w:t></w:r></w:ins>`;
}

function open(label = "<w:r><w:t>Label</w:t></w:r>") {
  const box = `<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape type="#_x0000_t202" style="width:210pt;height:45pt"><v:textbox><w:txbxContent><w:p>${label}${tracked(15, "Box")}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  return loadDocx(`<w:p>${tracked(10, "Body")}<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:p>${box}</w:p>`, {
    parts: {
      "word/header1.xml": `<w:hdr xmlns:w="${W_NS}"><w:p>${tracked(11, "Heading")}</w:p></w:hdr>`,
      "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}"><w:p>${tracked(12, "Footer")}</w:p></w:ftr>`,
      "word/footnotes.xml": `<w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>${tracked(13, "Note")}</w:p></w:footnote></w:footnotes>`,
      "word/endnotes.xml": `<w:endnotes xmlns:w="${W_NS}"><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r>${tracked(14, "End")}</w:p></w:endnote></w:endnotes>`,
    },
    relationships: [["h", "header", "header1.xml"], ["f", "footer", "footer1.xml"], ["n", "footnotes", "footnotes.xml"], ["e", "endnotes", "endnotes.xml"]],
    contentTypes: [["word/header1.xml", "header"], ["word/footer1.xml", "footer"], ["word/footnotes.xml", "footnotes"], ["word/endnotes.xml", "endnotes"]],
    sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/></w:sectPr>',
  });
}

const cases = [
  ["body", "Body"], ["header", "Heading"], ["footer", "Footer"], ["footnote", "Note"],
  ["endnote", "End"], ["textBox", "Box"],
] as const;

function texts(model: DocModel) {
  return extractDocumentReviewSync(model).revisions.map(r => r.text).sort();
}

describe("review across document stories", () => {
  it.each(cases)("routes a single %s decision without affecting other revisions", async (story, text) => {
    const { model, pkg } = await open();
    const block = indexDocxBlocks(model, story).entries[0]!.id;
    const revision = documentRevisions(model).find(r => r.text === text)!;
    expect(revision.sourceRefs[0]?.nodeId).toBe(block);
    const applied = applyDocxOps(model, [{
      op: "review", review: { action: "reject", revisionId: revision.id },
    }], { basePackage: pkg });
    if (!applied.ok) throw new Error(applied.error.message);
    expect(applied.touched).toContain(block);
    expect(texts(model)).toHaveLength(cases.length);
    const expected = texts(model).filter(t => t !== text);
    expect(texts(applied.model)).toEqual(expected);
    const saved = await reopen(applied.model, pkg);
    expect(texts(saved.model)).toEqual(expected);
    expect(indexDocxBlocks(saved.model, story).entries[0]!.node.sourceXml).not.toContain(">" + text + "<");
  });

  it("keeps an empty drawing when rejecting the only text box insertion", async () => {
    const { model, pkg } = await open("");
    const revision = documentRevisions(model).find(r => r.text === "Box")!;
    const applied = applyDocxOps(model, [{
      op: "review", review: { action: "reject", revisionId: revision.id },
    }], { basePackage: pkg });
    if (!applied.ok) throw new Error(applied.error.message);
    const saved = await reopen(applied.model, pkg);
    const xml = saved.pkg.parts.get("word/document.xml")!.content;
    expect(xml).toContain("<w:txbxContent>");
    expect(xml).not.toContain(">Box<");
    expect(texts(saved.model)).toHaveLength(cases.length - 1);
  });

  it("preserves a header link when resolving revisions in its paragraph", async () => {
    const relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const target = "https://example.org/docs";
    const { model, pkg } = await loadDocx("<w:p/>", {
      parts: {
        "word/header1.xml": `<w:hdr xmlns:w="${W_NS}" xmlns:r="${relationship}"><w:p><w:hyperlink r:id="link"><w:r><w:t>Visit</w:t></w:r></w:hyperlink>${tracked(1, "Now")}</w:p></w:hdr>`,
        "word/_rels/header1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="${relationship}/hyperlink" Target="${target}" TargetMode="External"/></Relationships>`,
      },
      relationships: [["header", "header", "header1.xml"]],
      contentTypes: [["word/header1.xml", "header"]],
      sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr>',
    });
    const applied = applyDocxOps(model, [{ op: "review", review: { action: "acceptAll" } }], { basePackage: pkg });
    if (!applied.ok) throw new Error(applied.error.message);
    const children = [{ text: "Visit", link: target }, { text: "Now" }];
    expect(indexDocxBlocks(applied.model, "header").entries[0]!.node).toMatchObject({ children });
    const saved = await reopen(applied.model, pkg);
    expect(indexDocxBlocks(saved.model, "header").entries[0]!.node).toMatchObject({ children });
  });

  it("preserves images owned by a footer in a different folder", async () => {
    const relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const owner = "word/parts/footer.xml";
    const partName = "word/media/icon.gif";
    const data = new Uint8Array(Buffer.from("R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==", "base64"));
    const image = '<w:r><w:pict><v:shape style="width:120pt;height:80pt"><v:imagedata r:id="icon"/></v:shape></w:pict></w:r>';
    const { model, pkg } = await loadDocx("<w:p/>", {
      parts: {
        [owner]: `<w:ftr xmlns:w="${W_NS}" xmlns:r="${relationship}" xmlns:v="urn:schemas-microsoft-com:vml"><w:p>${image}${tracked(1, "New")}</w:p></w:ftr>`,
        "word/parts/_rels/footer.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="icon" Type="${relationship}/image" Target="../media/icon.gif"/></Relationships>`,
      },
      binary: { [partName]: data }, defaults: [["gif", "image/gif"]],
      relationships: [["footer", "footer", "parts/footer.xml"]],
      contentTypes: [[owner, "footer"]],
      sectionProperties: '<w:sectPr><w:footerReference w:type="default" r:id="footer"/></w:sectPr>',
    });
    const expected = { children: [{ type: "image", partName, data }, { text: "New" }] };
    expect(indexDocxBlocks(model, "footer").entries[0]!.node).toMatchObject(expected);
    const applied = applyDocxOps(model, [{ op: "review", review: { action: "acceptAll" } }], { basePackage: pkg });
    if (!applied.ok) throw new Error(applied.error.message);
    expect(indexDocxBlocks(applied.model, "footer").entries[0]!.node).toMatchObject(expected);
    const saved = await reopen(applied.model, pkg);
    expect(indexDocxBlocks(saved.model, "footer").entries[0]!.node).toMatchObject(expected);
  });

  it.each(["acceptAll", "rejectAll"] as const)("handles %s across stories in a single batch", async action => {
    const { model, pkg } = await open();
    const applied = applyDocxOps(model, [{ op: "review", review: { action } }], { basePackage: pkg });
    if (!applied.ok) throw new Error(applied.error.message);
    expect(applied.bodyEdits).toEqual([]);
    const saved = await reopen(applied.model, pkg);
    expect(texts(saved.model)).toEqual([]);
    for (const [story, text] of cases) {
      const source = indexDocxBlocks(saved.model, story).entries[0]!.node.sourceXml!;
      expect(source.includes(">" + text + "<")).toBe(action === "acceptAll");
    }
    expect(saved.pkg.parts.get("word/footnotes.xml")!.content).toContain("<w:footnoteRef/>");
    expect(saved.pkg.parts.get("word/endnotes.xml")!.content).toContain("<w:endnoteRef/>");
  });
});
