import { expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxAgent,
  indexDocxBlocks,
  openDocxAgentDocument,
  pinDocxOps,
} from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { bodyTexts, idAt, LANDSCAPE, loadDocx, p, reopen, savedBody, table, W_NS } from "./agent-fixtures";

const html = (html: string) => ({ op: "insertHtml" as const, rich: { html } });
const word = (ooxml: string) => ({ op: "insertOoxml" as const, rich: { ooxml } });
const grid = "<table><tbody><tr><th>Title</th><td><u>Cell</u></td></tr></tbody></table>";

it("imports styled HTML, independent ordered lists and an editable table with stable ids", async () => {
  const { model, pkg } = await loadDocx(p("End"));
  const ops = [{
    ...html(
      '<h2 align="center">Introduction</h2><p> Hello <strong>world <i>now</i></strong> &amp; ' +
      '<span style="color:#dd0044;background-color:#00CC00;font-size:12.5pt">red</span><br> next&#x1f600;</p>' +
      "<ol><li>One</li><li>Two</li></ol><ol><li>Again</li></ol>" + grid
    ),
    before: idAt(model, 0),
  }];
  const result = applyDocxOps(model, ops);
  expect(result.ok).toBe(true);
  if (!result.ok) return;
  const ids = result.results[0].created;
  expect(ids).toEqual(indexDocxBlocks(result.model).entries.slice(0, -1).map((e) => e.id));
  expect(result.bodyEdits).toEqual([{ index: 0, inserted: 6, removed: 0 }]);
  const replay = applyDocxOps(model, [
    ...pinDocxOps(ops, result.results),
    { op: "replaceText", block: ids.at(-1), find: "Cell", replace: "Edited" },
  ]);
  expect(replay.ok).toBe(true);
  if (!replay.ok) return;
  const saved = await reopen(replay.model, pkg);
  expect(bodyTexts(saved.model)).toEqual([
    "Introduction", "Hello world now & red\nnext😀", "One", "Two", "Again", "<table>", "End",
  ]);
  expect(saved.model.nodes[0].style).toMatchObject({ headingLevel: 2, align: "center" });
  expect(saved.model.nodes[1]).toMatchObject({
    children: [
      { text: "Hello " },
      { text: "world ", style: { bold: true } },
      { text: "now", style: { bold: true, italic: true } },
      { text: " & " },
      { text: "red", style: { color: "#dd0044", backgroundColor: "#00CC00", fontSizePt: 12.5 } },
      { text: "\n" }, { text: "next😀" },
    ],
  });
  expect(saved.model.nodes.slice(2, 5).map((n) => n.type === "paragraph" && n.style?.numbering?.numId))
    .toEqual([1, 1, 2]);
  expect(saved.model.metadata.numberingDefinitions?.instances).toHaveLength(2);
  expect(saved.model.nodes[5]).toMatchObject({
    rows: [{ cells: [
      { nodes: [{ children: [{ text: "Title", style: { bold: true } }] }] },
      { nodes: [{ children: [{ text: "Edited", style: { underline: true } }] }] },
    ] }],
  });
});

it("round trips native paragraph and run properties, section offsets and literal escaped markup", async () => {
  const { model, pkg } = await loadDocx(p("A") + p("B", LANDSCAPE) + p("C"));
  const op = word(
    '<w:p xmlns:w="' + W_NS + '"><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="both"/><w:keepNext/></w:pPr>' +
    '<w:r><w:rPr><w:b/><w:sz w:val="28"/><w:color w:val="FF1122"/></w:rPr>' +
    '<w:t xml:space="preserve"> Heading  </w:t></w:r><w:r><w:tab/><w:t>&lt;w:object/&gt;</w:t><w:br/>' +
    "<w:t>next</w:t></w:r></w:p><w:tbl><w:tr><w:tc>" + p("Cell") + "</w:tc></w:tr></w:tbl>"
  );
  const result = applyDocxOps(model, [{ ...op, after: idAt(model, 0) }]);
  expect(result.ok).toBe(true);
  if (!result.ok) return;
  expect(model.metadata.sections?.[1].startNodeIndex).toBe(2);
  expect(result.model.metadata.sections?.[1].startNodeIndex).toBe(4);
  expect(await savedBody(result.model, pkg)).not.toContain("<w:object");
  const { model: saved } = await reopen(result.model, pkg);
  expect(saved.metadata.sections?.[1].startNodeIndex).toBe(4);
  expect(bodyTexts(saved)).toEqual(["A", " Heading  \t<w:object/>\nnext", "<table>", "B", "C"]);
  expect(saved.nodes[1].style).toMatchObject({ headingLevel: 1, align: "justify", keepNext: true });
  const heading = saved.nodes[1];
  expect(heading.type === "paragraph" && heading.children[0]).toMatchObject({
    text: " Heading  ", style: { bold: true, fontSizePt: 14, color: "#FF1122" },
  });
});

it("preserves font slots, alignment, indentation and spacing across both insert formats", async () => {
  const { model, pkg } = await loadDocx(p("A"));
  const result = applyDocxOps(model, [
    html('<p style="text-align:right;font-family:Arial;background-color:#ABCDEF">HTML</p>'),
    word('<w:p><w:pPr><w:spacing w:before="120" w:line="360" w:lineRule="auto"/>' +
      '<w:ind w:left="360" w:hanging="120"/></w:pPr><w:r><w:rPr>' +
      '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Tahoma"/>' +
      '</w:rPr><w:t>Word</w:t></w:r></w:p>'),
  ]);
  expect(result.ok).toBe(true);
  if (!result.ok) return;
  const { model: saved } = await reopen(result.model, pkg);
  expect(saved.nodes[1]).toMatchObject({
    style: { align: "right", backgroundColor: "#ABCDEF" },
    children: [{ style: { fontFamily: "Arial" } }],
  });
  expect(saved.nodes[2]).toMatchObject({
    style: {
      spacing: { beforeTwips: 120, lineTwips: 360, lineRule: "auto" },
      indent: { leftTwips: 360, hangingTwips: 120 },
    },
    children: [{ style: { fontFamilyAscii: "Arial", fontFamilyHAnsi: "Arial", fontFamilyCs: "Tahoma" } }],
  });
});

it("retains matching Word grid widths and multiple styled HTML cell paragraphs", async () => {
  const { model, pkg } = await loadDocx(p("A"));
  const grid = table([["A", "B"], ["C", "D"]]);
  const result = applyDocxOps(model, [
    word(grid),
    html("<table><tr><th><p>Title</p><p><em>Note</em></p></th></tr></table>"),
  ]);
  expect(result.ok).toBe(true);
  if (!result.ok) return;
  const saved = await reopen(result.model, pkg);
  expect(saved.model.nodes[1].style).toMatchObject({
    columnWidthsTwips: [3000, 3000], preferredWidth: { type: "auto" },
  });
  expect(saved.model.nodes[2]).toMatchObject({
    rows: [{ cells: [{ nodes: [
      { children: [{ text: "Title", style: { bold: true } }] },
      { children: [{ text: "Note", style: { bold: true, italic: true } }] },
    ] }] }],
  });
  expect(applyDocxOps(model, [word(grid.replace('w:w="3000"', 'w:w="900"'))])).toMatchObject({
    ok: false, error: { code: "invalid_op" },
  });
});

it("inserts rich content in newly created headers and footers while keeping page fields", async () => {
  const { model, pkg } = await loadDocx(p("Body"));
  const opened = applyDocxOps(model, [
    { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Header" },
    { op: "setHeaderFooter", headerFooter: { type: "footer" }, text: "Page {PAGE}" },
  ]);
  expect(opened.ok).toBe(true);
  if (!opened.ok) return;
  const header = indexDocxBlocks(opened.model, "header").entries[0].id;
  const footer = indexDocxBlocks(opened.model, "footer").entries[0].id;
  const ops = [
    { ...html("<p><strong>Title</strong></p>"), before: header },
    { ...word('<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Draft</w:t></w:r></w:p>'), after: footer },
  ];
  const updated = applyDocxOps(opened.model, ops);
  expect(updated.ok).toBe(true);
  if (!updated.ok) return;
  expect(updated.bodyEdits).toEqual([]);
  const replay = applyDocxOps(opened.model, pinDocxOps(ops, updated.results));
  expect(replay).toMatchObject({ ok: true, model: updated.model });
  const saved = await reopen(updated.model, pkg);
  expect(bodyTexts(saved.model)).toEqual(["Body"]);
  expect(saved.model.metadata.headerSections[0].nodes).toMatchObject([
    { children: [{ text: "Title", style: { bold: true } }] },
    { children: [{ text: "Header" }] },
  ]);
  expect(saved.model.metadata.footerSections[0].nodes).toMatchObject([
    { children: [{ text: "Page " }, { fieldInstruction: "PAGE" }] },
    { children: [{ text: "Draft", style: { italic: true } }] },
  ]);
});

it.each(["apply", "propose"] as const)("exports native tracked rich inserts in %s mode and supports undo", async (edits) => {
  const { pkg } = await loadDocx(p("Original"));
  const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const agent = createDocxAgent(doc, { edits, trackChanges: true });
  const ops = [
    html("<p><b>Bold</b></p><ul><li>Item</li></ul>" + grid),
    word("<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Italic</w:t></w:r></w:p>"),
  ];
  const result = await agent.callTool("docx_edit", { ops });
  expect(result.isError, result.content[0]?.text).not.toBe(true);
  expect(result.structuredContent?.refused).toEqual([]);
  const bytes = await doc.getDocxBytes();
  const parts = (await parseDocx(bytes)).parts;
  expect(parts.get("word/document.xml")?.content).toContain("<w:ins ");
  expect(parts.get("word/numbering.xml")?.content).toContain('w:numFmt w:val="bullet"');
  const saved = (await openDocxAgentDocument(bytes)).getModel();
  expect(bodyTexts(saved)).toEqual(["Original", "Bold", "Item", "<table>", "Italic"]);
  expect(saved.nodes[1]).toMatchObject({ children: [{ style: { bold: true } }] });
  expect(saved.nodes[4]).toMatchObject({ children: [{ style: { italic: true } }] });
  if (edits === "propose") {
    expect(bodyTexts(doc.getModel())).toEqual(["Original"]);
    expect(agent.getProposal()?.accept().ok).toBe(true);
    expect((await parseDocx(await doc.getDocxBytes())).parts.get("word/document.xml")?.content)
      .not.toContain("<w:ins ");
  }
  expect(doc.undo()).toBe(true);
  expect(bodyTexts(doc.getModel())).toEqual(["Original"]);
});

it("rejects malformed, oversized, active or unsupported content and preserves atomicity", async () => {
  const { model } = await loadDocx(p("Original") + table([["Cell"]]));
  const anchor = idAt(model, 0);
  const unsafe = [
    html("<p>Allowed</p><script>bad()</script>"),
    html('<p onclick="bad()">Text</p>'),
    html('<img src="https://invalid.test/"/>'),
    html('<a href="javascript:bad()">Text</a>'),
    html('<span style="color:#123456;background-image:url(bad)">Text</span>'),
    html("<b>Text</i>"), html("&unknown;"), html("&#x0;"), html("&#x110000;"),
    html("<b>".repeat(35) + "Text" + "</b>".repeat(35)),
    html("a".repeat(500001)),
    word("<!DOCTYPE w:p><w:p/>"),
    word("<w:p><w:r><w:t>Text</w:t><w:instrText>PAGE</w:instrText></w:r></w:p>"),
    word('<w:p xmlns:w="wrong"/>'),
    word('<w:p><w:hyperlink r:id="rId1"/></w:p>'),
    word('<w:p><w:r><w:t r:id="rId1">Text</w:t></w:r></w:p>'),
    word("<w:p><w:r><w:t>Text</w:t><w:object/></w:r></w:p>"),
    word('<w:p><w:r><w:rPr><w:b w:val="0"/></w:rPr></w:r></w:p>'),
    word("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>"),
    { op: "insertHtml", rich: { html: "text", ooxml: p("Other") } },
    { ...html("text"), ids: [anchor] },
    { ...html("text"), before: anchor, after: anchor },
    { ...html("text"), before: "body/999" },
  ];
  for (const op of unsafe) {
    expect(applyDocxOps(model, [html("<p>First</p>"), op])).toMatchObject({
      ok: false, error: { index: 1 },
    });
  }
  expect(bodyTexts(model)).toEqual(["Original", "<table>"]);
});

it("round-trips point margins on HTML blocks without allowing inline margins", async () => {
  const { model, pkg } = await loadDocx(p("Start"));
  const result = applyDocxOps(model, [
    html('<p style="margin-top:16pt;margin-bottom:7.5pt">Summary</p>'),
  ]);
  if (!result.ok) throw new Error(result.error.message);
  const saved = await reopen(result.model, pkg);
  expect(saved.model.nodes[1]).toMatchObject({
    style: { spacing: { beforeTwips: 320, afterTwips: 150 } },
  });
  for (const input of [
    '<span style="margin-top:4pt">Text</span>',
    '<p style="margin-bottom:-1pt">Text</p>',
    '<p style="margin-top:2000pt">Text</p>',
  ]) {
    expect(applyDocxOps(model, [html(input)])).toMatchObject({ ok: false, error: { code: "invalid_op" } });
  }
});
