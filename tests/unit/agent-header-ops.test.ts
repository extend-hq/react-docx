import { describe, expect, it } from "vitest";
import { cloneDocModel, type DocModel, type HeaderSection } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, pinDocxOps } from "../../packages/agent/src/apply";
import { indexDocxBlocks } from "../../packages/agent/src/blocks";
import type { Op } from "../../packages/agent/src/header-ops";
import { idAt, loadDocx, p, reopen, W_NS } from "./agent-fixtures";

function edit(model: DocModel, ...ops: Op[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result;
}

function contents(story: HeaderSection) {
  return story.nodes.map(node => node.type === "paragraph"
    ? node.children.map(child => child.type === "text" ? child.fieldInstruction ?? child.text : "").join("")
    : "").join("\n");
}

const header = { op: "setHeaderFooter", headerFooter: { type: "header" } } as const;
const footer = { op: "setHeaderFooter", headerFooter: { type: "footer" } } as const;

describe("section headers and footers", () => {
  it("saves page fields, alignment, content types and variants through a second export", async () => {
    const { model, pkg } = await loadDocx(p("Body"), { sectionProperties: "<w:sectPr/>" });
    const ops: Op[] = [
      { ...footer, headerFooter: { type: "footer", align: "right" }, text: "Page {PAGE} of {NUMPAGES}" },
      { ...header, text: "A & B" },
      { ...header, headerFooter: { type: "header", variant: "first" }, text: "Cover" },
      { ...header, headerFooter: { type: "header", variant: "even" }, text: "Verso" },
    ];
    const updated = edit(model, ...ops);
    expect(model.metadata.headerSections).toHaveLength(0);
    const replay = applyDocxOps(model, pinDocxOps(ops, updated.results));
    expect(replay).toMatchObject({ ok: true, model: updated.model });
    const first = await reopen(cloneDocModel(updated.model), pkg);
    const saved = await reopen(first.model, first.pkg);
    const meta = saved.model.metadata;
    expect(meta.warnings).toEqual([]);
    expect(meta.compatibility?.evenAndOddHeaders).toBe(true);
    expect(meta.sectionPropertiesXml).toContain("<w:titlePg");
    expect(meta.sectionPropertiesXml!.lastIndexOf("w:headerReference"))
      .toBeLessThan(meta.sectionPropertiesXml!.indexOf("w:footerReference"));
    const stories = Object.fromEntries(meta.headerSections.map(story => [story.referenceType, contents(story)]));
    expect(stories).toEqual({ default: "A & B", first: "Cover", even: "Verso" });
    expect(meta.footerSections[0].nodes[0]).toMatchObject({
      style: { align: "right" },
      children: [
        { text: "Page " }, { fieldInstruction: "PAGE" }, { text: " of " }, { fieldInstruction: "NUMPAGES" },
      ],
    });
    const manifest = saved.pkg.parts.get("[Content_Types].xml")!.content;
    const links = saved.pkg.parts.get("word/_rels/document.xml.rels")!.content;
    for (const story of [...meta.headerSections, ...meta.footerSections]) {
      expect(manifest).toContain('/' + story.partName + '"');
      expect(links).toContain(story.partName.split("/").pop());
    }
    expect(pkg.parts.size).toBe(4);
  });

  it("keeps intermediate section markup and separates inherited, blank, and linked variants", async () => {
    const section = '<w:sectPr><w:pgMar w:left="900"/><w:docGrid w:linePitch="350"/></w:sectPr>';
    const { model, pkg } = await loadDocx(p("A", section) + p("B", section) + p("C"));
    const updated = edit(model,
      { ...header, block: idAt(model, 0), text: "Shared" },
      { ...header, block: idAt(model, 1), headerFooter: { type: "header", action: "unlink" } },
      { ...header, block: idAt(model, 1), headerFooter: { type: "header", action: "append" }, text: "Another" },
      { ...header, block: idAt(model, 2), headerFooter: { type: "header", action: "remove" } },
      { ...header, block: idAt(model, 0), headerFooter: { type: "header", action: "configure", differentFirstPage: true } },
    );
    const first = await reopen(updated.model, pkg);
    const sections = first.model.metadata.sections!;
    expect(sections.map(s => contents(s.headerSections[0]))).toEqual(["Shared", "Shared\nAnother", ""]);
    expect(sections[0].sectionPropertiesXml).toContain('<w:pgMar w:left="900"/><w:titlePg/><w:docGrid');
    const linked = edit(first.model,
      { ...header, block: idAt(first.model, 1), headerFooter: { type: "header", action: "link" } },
      { ...header, block: idAt(first.model, 2), headerFooter: { type: "header", action: "link" } },
    );
    const next = await reopen(linked.model, first.pkg);
    expect(next.model.metadata.sections!.map(s => s.headerSections.length)).toEqual([1, 0, 0]);
    expect(next.model.metadata.headerSections.map(contents)).toEqual(["Shared"]);
    expect(next.pkg.parts.has(sections[1].headerSections[0].partName)).toBe(false);
  });

  it("retains inherited hyperlinks when detaching, even after removing the source", async () => {
    const owner = "word/header3.xml";
    const rels = "word/_rels/header3.xml.rels";
    const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const boundary = '<w:sectPr><w:headerReference w:type="default" r:id="orig"/></w:sectPr>';
    const { model, pkg } = await loadDocx(p("Left", boundary) + p("Right"), {
      parts: {
        [owner]: `<w:hdr xmlns:w="${W_NS}" xmlns:r="${rel}"><w:p><w:hyperlink r:id="url"><w:r><w:t>Visit</w:t></w:r></w:hyperlink></w:p></w:hdr>`,
        [rels]: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="url" Type="${rel}/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>`,
      },
      contentTypes: [[owner, "header"]], relationships: [["orig", "header", "header3.xml"]],
    });
    const updated = edit(model,
      { ...header, block: idAt(model, 1), headerFooter: { type: "header", action: "unlink" } },
      { ...header, headerFooter: { type: "header", action: "remove" } },
    );
    const next = await reopen(updated.model, pkg);
    expect(next.pkg.parts.has(owner)).toBe(false);
    expect(next.pkg.parts.has(rels)).toBe(false);
    expect(next.pkg.parts.get("[Content_Types].xml")!.content).not.toContain(owner);
    expect(next.model.metadata.sections![0].headerSections).toEqual([]);
    expect(next.model.metadata.sections![1].headerSections[0].nodes[0]).toMatchObject({
      children: [{ text: "Visit", link: "https://example.org/" }],
    });
  });

  it("disables first and even page options while keeping their contents", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const first = await reopen(edit(model,
      { ...footer, headerFooter: { type: "footer", variant: "first" }, text: "First" },
      { ...footer, headerFooter: { type: "footer", variant: "even" }, text: "Even" },
    ).model, pkg);
    const hidden = edit(first.model, {
      ...footer, headerFooter: { type: "footer", action: "configure", differentFirstPage: false, evenAndOddHeaders: false },
    });
    const next = await reopen(hidden.model, first.pkg);
    expect(next.model.metadata.sectionPropertiesXml).not.toContain("w:titlePg");
    expect(next.model.metadata.compatibility?.evenAndOddHeaders).toBe(false);
    expect(next.model.metadata.footerSections.map(contents).sort()).toEqual(["Even", "First"]);
  });

  it("inserts and resizes artwork on a new header and retains its media when detaching", async () => {
    const { model, pkg } = await loadDocx(p("A", '<w:sectPr><w:pgMar w:left="720"/></w:sectPr>') + p("B"));
    const created = edit(model, { ...header, text: "Logo" });
    const image = {
      dataBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==",
      widthPx: 48, alt: "Logo",
    };
    const inserted = applyDocxOps(created.model, [
      { op: "insertImage", block: created.results[0].created[0], image },
    ]);
    if (!inserted.ok) throw new Error(inserted.error.message);
    const first = await reopen(inserted.model, pkg);
    const detached = edit(first.model, {
      ...header, block: idAt(first.model, 1), headerFooter: { type: "header", action: "unlink" },
    });
    const block = indexDocxBlocks(detached.model, "header").entries[1].id;
    const changed = applyDocxOps(detached.model, [
      { op: "resizeImage", block, image: { index: 1, widthPx: 24 } },
      { op: "replaceText", block, find: "Logo", replace: "Mark" },
    ]);
    if (!changed.ok) throw new Error(changed.error.message);
    const next = await reopen(changed.model, first.pkg);
    expect(next.model.metadata.headerSections.map(contents)).toEqual(["Logo", "Mark"]);
    for (const [i, story] of next.model.metadata.headerSections.entries()) {
      expect(story.nodes[0]).toMatchObject({
        children: [{ type: "text" }, { type: "image", widthPx: i ? 24 : 48, alt: "Logo", contentType: "image/png" }],
      });
      const rel = "word/_rels/" + story.partName.split("/").pop() + ".rels";
      expect(next.pkg.parts.get(rel)?.content).toContain("/image");
    }
  });

  it("permits explicit replacement and removal of live page fields", async () => {
    const { model, pkg } = await loadDocx(p("Body"));
    const first = await reopen(edit(model, { ...footer, text: "{PAGE}" }).model, pkg);
    const second = await reopen(edit(first.model, { ...footer, text: "{PAGE}/{NUMPAGES}" }).model, first.pkg);
    expect(contents(second.model.metadata.footerSections[0])).toBe("PAGE/NUMPAGES");
    const removed = edit(second.model, { ...footer, headerFooter: { type: "footer", action: "remove" } });
    expect((await reopen(removed.model, second.pkg)).model.metadata.footerSections).toEqual([]);
  });

  it("keeps shared parts independent when targeting only one explicit reference", async () => {
    const section = '<w:sectPr><w:headerReference w:type="default" r:id="common"/></w:sectPr>';
    const { model, pkg } = await loadDocx(p("A", section) + p("B"), {
      parts: { "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${p("Shared")}</w:hdr>` },
      sectionProperties: section, relationships: [["common", "header", "header1.xml"]],
      contentTypes: [["word/header1.xml", "header"]],
    });
    const changed = edit(model, { ...header, block: idAt(model, 1), text: "Local" });
    const next = await reopen(changed.model, pkg);
    expect(next.model.metadata.sections!.map(section => contents(section.headerSections[0])))
      .toEqual(["Shared", "Local"]);
    expect(next.pkg.parts.get("word/_rels/document.xml.rels")?.content).toContain('Id="common"');
  });

  it("avoids overwriting occupied part names and relationship ids", async () => {
    const { model, pkg } = await loadDocx(p("Body"), {
      parts: { "word/headerDocx1.xml": `<w:hdr xmlns:w="${W_NS}">${p("Unused")}</w:hdr>` },
      contentTypes: [["word/headerDocx1.xml", "header"]],
      relationships: [["rIdDocxheader2", "header", "headerDocx1.xml"]],
    });
    const result = applyDocxOps(model, [{ ...header, text: "New" }], { basePackage: pkg });
    if (!result.ok) throw new Error(result.error.message);
    const next = await reopen(result.model, pkg);
    expect(next.pkg.parts.get("word/headerDocx1.xml")?.content).toContain("Unused");
    expect(next.model.metadata.headerSections.map(contents)).toEqual(["New"]);
  });

  it("guards destructive changes and invalid targets", async () => {
    const { model: current } = await loadDocx(p("Body"), {
      parts: { "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}"><w:p><w:fldSimple w:instr="DATE"><w:r><w:t/></w:r></w:fldSimple></w:p></w:ftr>` },
      contentTypes: [["word/footer1.xml", "footer"]], relationships: [["x", "footer", "footer1.xml"]],
      sectionProperties: '<w:sectPr><w:footerReference w:type="default" r:id="x"/></w:sectPr>',
    });
    const remove: Op = { ...footer, headerFooter: { type: "footer", action: "remove" } };
    expect(applyDocxOps(current, [remove])).toMatchObject({ ok: false, error: { code: "protected_content" } });
    expect(applyDocxOps(current, [remove], { allowLoss: ["field"] })).toMatchObject({
      ok: true, model: { metadata: { footerSections: [] } },
    });
    for (const op of [
      header,
      { ...header, text: "bad\x01" },
      { ...header, text: "a", block: "missing" },
      { ...header, headerFooter: { type: "header", action: "link" } },
      { ...header, headerFooter: { type: "header", action: "remove" }, text: "oops" },
      { ...header, headerFooter: { type: "header", variant: "invalid" }, text: "a" },
    ]) expect(applyDocxOps(current, [op])).toMatchObject({ ok: false });
  });
});

it.each([["header", "hdr"], ["footer", "ftr"]])("preserves local extension namespaces during %s export", async (kind, tag) => {
  const name = "word/" + kind + "1.xml";
  const xml = `<w:${tag} xmlns:w="${W_NS}"><w:p><w:r><w:t xmlns:ext="urn:shared" xmlns:k="urn:first">A</w:t></w:r><w:r><w:t xmlns:k="urn:second">B</w:t></w:r></w:p></w:${tag}>`;
  const { model, pkg } = await loadDocx(p("Body"), {
    sectionProperties: `<w:sectPr><w:${kind}Reference w:type="default" r:id="rId1"/></w:sectPr>`,
    relationships: [["rId1", kind, kind + "1.xml"]],
    parts: { [name]: xml },
    contentTypes: [[name, kind]],
  });
  const saved = await reopen(model, pkg);
  const root = saved.pkg.parts.get(name)!.content.match(/<w:(?:hdr|ftr)\b[^>]*>/)![0];
  expect(root).toContain('xmlns:ext="urn:shared"');
  expect(root).not.toContain("xmlns:k=");
  expect(pkg.parts.get(name)!.content).toBe(xml);
});
