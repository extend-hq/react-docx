import { it, expect } from "vitest";
import { loadDocx, p, reopen, savedBody, table } from "./agent-fixtures";
import { updateParagraphText } from "@extend-ai/react-docx-editor-ops";
import {
  cloneDocModel,
  retainSourceDrawingXml,
  type DocModel,
  type ImageRunNode,
  type ParagraphNode,
} from "@extend-ai/react-docx-doc-model";
import { applyDocxOps, findInDocx, readDocx } from "@extend-ai/react-docx-agent";
import { editTextBox } from "../../packages/agent/src/story-textbox";

const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const drawing = (content: string) => `<w:drawing xmlns:wps="${WPS}"><wp:inline><wp:extent cx="1905000" cy="1000000"/><wp:docPr id="270" name="Shape" descr="Caption"/><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const vml = (content: string) => `<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape type="#_x0000_t202" style="width:210pt;height:45pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict>`;
const fallback = (content: string) => `<mc:AlternateContent xmlns:wps="${WPS}"><mc:Choice Requires="wps">${drawing(content)}</mc:Choice><mc:Fallback>${vml(content)}</mc:Fallback></mc:AlternateContent>`;
const wrap = (xml: string) => `<w:p><w:r><w:t>Outside</w:t></w:r><w:r>${xml}</w:r></w:p>`;

function box(model: DocModel, childIndex = 1) {
  const paragraph = model.nodes[0] as ParagraphNode;
  const image = paragraph.children[childIndex] as ImageRunNode;
  return { paragraph, image, inner: { ...model, nodes: image.contentNodes! } };
}

it.each([drawing, vml, fallback])("writes edited native text and refreshes the preview in %s", async source => {
  const { model, pkg } = await loadDocx(wrap(source(p("Old"))));
  const { paragraph, image, inner } = box(model);
  const next = updateParagraphText(inner, 0, "New & <safe>");
  const result = { ...model, nodes: [editTextBox(model, paragraph, 1, next.nodes)] };
  const changed = box(result);
  expect(changed.image.blockId).toBe(image.blockId);
  expect(changed.image.contentNodes![0]!.blockId).toBe(inner.nodes[0]!.blockId);
  expect(decodeURIComponent(changed.image.src!)).toContain("New");
  expect(changed.image.sourceXml).toContain("New &amp; &lt;safe&gt;");
  expect(image.sourceXml).toContain("Old");
  expect(paragraph.sourceXml).toContain("Old");

  const xml = await savedBody(result, pkg);
  expect(xml).toContain("Outside");
  expect(xml).not.toContain("Old");
  expect(xml.match(/New &amp; &lt;safe&gt;/g)).toHaveLength(source === fallback ? 2 : 1);
  const reopened = box((await reopen(result, pkg)).model);
  expect(reopened.inner.nodes[0]).toMatchObject({ children: [{ text: "New & <safe>" }] });
  expect(reopened.image.widthPx).toEqual(image.widthPx);
});

it("keeps formatting, adds paragraphs and retains native shape settings", async () => {
  const { model, pkg } = await loadDocx(wrap(drawing(p("Old"))));
  const { paragraph, inner } = box(model);
  const changed = editTextBox(model, paragraph, 1, [
    ...inner.nodes,
    { type: "paragraph", blockId: "new", children: [{ type: "text", text: "Added", style: { bold: true } }] },
  ]);
  const next = { ...model, nodes: [changed] };
  const { image, inner: result } = box((await reopen(next, pkg)).model);
  expect(image.sourceXml).toContain('val="ABCDEF"');
  expect(result.nodes).toMatchObject([
    { children: [{ text: "Old" }] },
    { children: [{ text: "Added", style: { bold: true } }] },
  ]);
});

it.each([drawing, vml])("keeps a cleared %s empty and editable before saving", async source => {
  const { model, pkg } = await loadDocx(wrap(source(p("Before"))));
  const block = readDocx(model, { story: "textBox" }).blocks[0]!.id;
  const cleared = applyDocxOps(model, [{ op: "setText", block, text: "" }]);
  if (!cleared.ok) throw new Error(cleared.error.message);
  expect(readDocx(cleared.model, { story: "textBox" }).blocks).toMatchObject([{ id: block, text: "" }]);
  expect(decodeURIComponent(box(cleared.model).image.src!)).not.toContain("Before");
  const restored = await reopen(cleared.model, pkg);
  const xml = restored.model.nodes[0]!.sourceXml;
  expect(xml).toContain("<w:txbxContent>");
  expect(xml).not.toContain("Before");
  expect(xml).not.toMatch(/<w:t\b[^>]*> <\/w:t>/);
  expect(await savedBody(restored.model, restored.pkg)).toContain("<w:txbxContent>");
  const refilled = applyDocxOps(cleared.model, [{ op: "setText", block, text: "After" }]);
  if (!refilled.ok) throw new Error(refilled.error.message);
  expect(box((await reopen(refilled.model, pkg)).model).inner.nodes[0]).toMatchObject({ children: [{ text: "After" }] });
});

it("targets one of two identical drawings in the same paragraph", async () => {
  const shape = drawing(p("Old"));
  const { model, pkg } = await loadDocx(wrap(shape + "</w:r><w:r>" + shape));
  const { paragraph, inner } = box(model, 2);
  const next = updateParagraphText(inner, 0, "New");
  const changed = editTextBox(model, paragraph, 2, next.nodes);
  const result = (await reopen({ ...model, nodes: [changed] }, pkg)).model;
  expect(box(result, 1).inner.nodes[0]).toMatchObject({ children: [{ text: "Old" }] });
  expect(box(result, 2).inner.nodes[0]).toMatchObject({ children: [{ text: "New" }] });
});

it("refuses to overwrite divergent alternate content", async () => {
  const source = fallback(p("Old")).replace(vml(p("Old")), vml(p("Different")));
  const { model } = await loadDocx(wrap(source));
  const { paragraph, inner } = box(model);
  const next = updateParagraphText(inner, 0, "New");
  expect(() => editTextBox(model, paragraph, 1, next.nodes)).toThrow(/text box/);
  expect(paragraph.sourceXml).toContain("Different");
});

it("keeps text in its original shape within grouped boxes", async () => {
  const shape = (text: string, top: number) =>
    `<v:shape type="#_x0000_t202" style="position:absolute;left:10;top:${top};width:100;height:40"><v:textbox><w:txbxContent>${p(text)}</w:txbxContent></v:textbox></v:shape>`;
  const group = `<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:group coordorigin="0,0" coordsize="200,100" style="width:200px;height:100px">${shape("First", 0)}${shape("Second", 50)}</v:group></w:pict>`;
  const { model, pkg } = await loadDocx(wrap(group));
  const { paragraph, inner } = box(model);
  const next = updateParagraphText(inner, 1, "Edited");
  const changed = editTextBox(model, paragraph, 1, next.nodes);
  const result = (await reopen({ ...model, nodes: [changed] }, pkg)).model;
  expect(box(result).inner.nodes).toMatchObject([
    { children: [{ text: "First" }] },
    { children: [{ text: "Edited" }] },
  ]);
  expect(() => editTextBox(model, paragraph, 1, next.nodes.slice(1))).toThrow(/text box/);
});

it("applies text and formatting edits inside a table's drawing by its story id", async () => {
  const { model, pkg } = await loadDocx(table([[wrap(drawing(p("Old"))), "Other cell"]]));
  const { block } = findInDocx(model, "Old", { story: "textBox" }).matches[0]!;
  const changed = applyDocxOps(model, [
    { op: "replaceText", block, find: "Old", replace: "New" },
    { op: "formatText", block, style: { italic: true } },
    { op: "insertParagraphs", after: block, paragraphs: [{ text: "Another line" }] },
  ]);
  expect(changed).toMatchObject({ ok: true, bodyEdits: [] });
  if (!changed.ok) return;
  const result = (await reopen(changed.model, pkg)).model;
  expect(readDocx(result, { story: "textBox", formatting: true }).blocks).toMatchObject([
    { text: "New", formatting: expect.stringContaining("italic") },
    { text: "Another line" },
  ]);
  expect(readDocx(result).text).toContain("Other cell");
});

it("edits a newly inserted floating box before the first save", async () => {
  const { model, pkg } = await loadDocx(p("Outside"));
  const inserted = applyDocxOps(model, [{
    op: "insertDrawing", block: model.nodes[0]!.blockId,
    drawing: { kind: "textBox", text: "Before", wrap: "square", xPx: 20, yPx: 35 },
  }]);
  if (!inserted.ok) throw new Error(inserted.error.message);
  const block = readDocx(inserted.model, { story: "textBox" }).blocks[0]!.id;
  const edited = applyDocxOps(inserted.model, [{ op: "setText", block, text: "After" }]);
  if (!edited.ok) throw new Error(edited.error.message);
  const { image, inner } = box((await reopen(edited.model, pkg)).model);
  expect(image.floating).toMatchObject({ wrapType: "square", xPx: 20, yPx: 35 });
  expect(inner.nodes[0]).toMatchObject({ children: [{ text: "After" }] });
});

it("only retains a native drawing when its markup and projection match", async () => {
  const { model, pkg } = await loadDocx(wrap(drawing(p("Old"))));
  const { paragraph, image } = box(model);
  paragraph.sourceXml = paragraph.sourceXml!.replace("Outside", "Edited");
  expect(box(retainSourceDrawingXml(model, pkg)).image.paintBounds).toBeUndefined();
  expect(image.paintBounds).toBeDefined();

  const changed = structuredClone(model);
  box(changed).image.src += "changed";
  expect(box(retainSourceDrawingXml(changed, pkg)).image.paintBounds).toBeDefined();

  const duplicate = structuredClone(model);
  const repeated = box(duplicate).paragraph;
  repeated.sourceXml = repeated.sourceXml!.replace(/<\/w:p>$/, `<w:r>${image.sourceXml}</w:r></w:p>`);
  expect(box(retainSourceDrawingXml(duplicate, pkg)).image.paintBounds).toBeDefined();

  const hidden = structuredClone(model);
  const hiddenP = box(hidden).paragraph;
  hiddenP.sourceXml = hiddenP.sourceXml!.replace(image.sourceXml!, `<!--${image.sourceXml}-->`);
  expect(box(retainSourceDrawingXml(hidden, pkg)).image.paintBounds).toBeDefined();
});

it("keeps native drawing markup when cloning bookmarks and styled tables inside a text box", async () => {
  const content = table([["Cell"]]).replace("</w:tblPr>", '<w:tblLook w:val="04A0"/></w:tblPr>') +
    p("Inside").replace("<w:p>", '<w:p><w:bookmarkStart w:id="8" w:name="Anchor"/>')
      .replace("</w:p>", '<w:bookmarkEnd w:id="8"/></w:p>');
  const { model, pkg } = await loadDocx(wrap(drawing(content)));
  const copy = cloneDocModel(model);
  const [grid, paragraph] = box(copy).inner.nodes;
  expect(grid?.type === "table" && grid.style?.sourceLook).toMatchObject({ firstRow: true });
  expect(paragraph?.type === "paragraph" && paragraph.bookmarks).toMatchObject([{ name: "Anchor" }]);
  expect(box(retainSourceDrawingXml(copy, pkg)).image.paintBounds).toBeUndefined();
  expect(box(model).image.paintBounds).toBeDefined();
});
