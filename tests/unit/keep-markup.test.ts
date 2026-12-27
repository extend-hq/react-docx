import { describe, expect, it } from "vitest";
import {
  buildDocModel,
  cloneDocModel,
  extractDocumentReview,
  normalizeDocModel,
  orderProperties,
  setXmlAttribute,
  withProperties,
  xmlAttribute,
  type DocModel,
  type ParagraphNode,
  type TableNode,
  type TextStyle,
} from "@extend-ai/react-docx-doc-model";
import {
  applyRunStyle,
  commitParagraphFormatting,
  replaceText,
  setParagraphAlignment,
  setParagraphHeading,
  toggleRunStyleFlag,
  updateParagraphText,
  withTextInParagraphStyle,
} from "@extend-ai/react-docx-editor-ops";
import { packageToArrayBuffer, parseDocx, type OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { modelToDocumentXml, serializeDocModel } from "@extend-ai/react-docx-serializer";
import { W_NS, bodyTexts, loadDocx, p, reopen, savedBody, table, type DocxParts } from "./document-fixtures";
import { captureEditor } from "./editor-fixtures";

const run = (text: string, properties = ""): string =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const tracked = (id: number, text: string): string => {
  const prior = '<w:rPr><w:u w:val="single"/></w:rPr>';
  const change = `<w:rPrChange w:id="${id}" w:author="A" w:date="2026-01-01T00:00:00Z">${prior}</w:rPrChange>`;
  return `<w:p>${run(text, "<w:i/>" + change)}</w:p>`;
};
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string): string =>
  `${mark("begin")}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${mark("separate")}${result}${mark("end")}`;
const control = (content: string, properties = ""): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="Field"/>${properties}<w:id w:val="7"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

const paragraphAt = (model: DocModel, index = 0): ParagraphNode => {
  const node = model.nodes[index];
  if (node?.type !== "paragraph") throw new Error("expected a paragraph");
  return node;
};
const tableAt = (model: DocModel, index = 0): TableNode => {
  const node = model.nodes[index];
  if (node?.type !== "table") throw new Error("expected a table");
  return node;
};
const textOf = (paragraph: ParagraphNode): string =>
  paragraph.children.map((child) => (child.type === "text" ? child.text : "")).join("");
const withoutSection = (body: string): string => body.replace(/<w:sectPr(?!.*<w:p[ >]).*$/s, "");
const saved = async (model: DocModel, pkg: OoxmlPackage): Promise<string> =>
  withoutSection(await savedBody(model, pkg));

/** Formats text the way the editor does: the range gets runs of its own. */
function formatRange(paragraph: ParagraphNode, start: number, end: number, style: Partial<TextStyle>, holder?: TableNode): void {
  const before = { ...paragraph };
  let offset = 0;
  paragraph.children = paragraph.children.flatMap((child): ParagraphNode["children"] => {
    if (child.type !== "text" || !child.text) return [child];
    const from = offset;
    offset += child.text.length;
    const cuts = [0, start - from, end - from, child.text.length].map((at) => Math.max(0, Math.min(child.text.length, at)));
    return [0, 1, 2].filter((index) => cuts[index + 1]! > cuts[index]!).map((index) => ({
      ...child,
      text: child.text.slice(cuts[index], cuts[index + 1]),
      style: index === 1 ? { ...child.style, ...style } : child.style,
    }));
  });
  commitParagraphFormatting(before, paragraph, holder);
}

/** Every character with whether it is bold, which the saved file has to agree with. */
const boldOf = (paragraph: ParagraphNode): string =>
  paragraph.children.map((child) =>
    child.type === "text" ? (child.style?.bold ? child.text.toUpperCase() : child.text) : `(${child.type})`).join("");

const KINDS: Array<[string, string]> = [
  ["a bookmark", `<w:bookmarkStart w:id="1" w:name="_Toc1"/>${run("some plain text")}<w:bookmarkEnd w:id="1"/>`],
  ["a field", `${run("some ")}${field("REF a \\h", run("plain"))}${run(" text")}`],
  ["a simple field", `${run("some ")}<w:fldSimple w:instr=" PAGE ">${run("plain")}</w:fldSimple>${run(" text")}`],
  ["a comment", `<w:commentRangeStart w:id="3"/>${run("some plain")}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>${run(" text")}`],
  ["a permission range", `<w:permStart w:id="4" w:edGrp="everyone"/>${run("some plain text")}<w:permEnd w:id="4"/>`],
  ["a control in the text", `${run("some ")}${control(run("plain"))}${run(" text")}`],
  ["a tracked insertion", `${run("some ")}<w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z">${run("plain")}</w:ins>${run(" text")}`],
  ["a tracked deletion", `${run("some plain")}<w:del w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del>${run(" text")}`],
  ["a link", `${run("some ")}<w:hyperlink w:anchor="target" w:history="1">${run("plain")}</w:hyperlink>${run(" text")}`],
  ["a symbol", `${run("some ")}<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>${run(" text")}`],
  ["properties the model does not hold", run("some plain text", '<w:rStyle w:val="Strong"/><w:emboss/><w:noProof/><w:w w:val="90"/>')],
  ["a line break in the markup", "<w:r><w:t>some\nplain text</w:t></w:r>"],
];

/** The markup without runs, their properties and their text. */
const around = (xml: string): string =>
  xml.replace(/<w:rPr>.*?<\/w:rPr>/gs, "").replace(/<\/?w:(?:r|t)(?:\s[^>]*)?>/g, "").replace(/\s/g, " ");

describe("formatting a paragraph", () => {
  const properties = '<w:pPr><w:keepNext/><w:bidi/><w:rPr><w:lang w:bidi="ar-SA"/></w:rPr></w:pPr>';

  it.each(KINDS)("keeps %s when part of the text is made bold", async (_name, content) => {
    const source = `<w:p>${properties}${content}</w:p>`;
    const { model, pkg } = await loadDocx(source + p("Last"));
    const next = cloneDocModel(model);
    const paragraph = paragraphAt(next);
    const length = textOf(paragraph).length;
    formatRange(paragraph, 2, length - 2, { bold: true });
    const xml = await saved(next, pkg);
    expect(xml).toContain(paragraph.sourceXml!);
    expect(xml).toContain("<w:b/><w:bCs/>");
    expect(around(paragraph.sourceXml!)).toBe(around(source));
    expect(orderProperties(xml)).toBe(xml);
    const read = paragraphAt((await reopen(next, pkg)).model);
    expect(boldOf(read)).toBe(boldOf(paragraph));
    expect(boldOf(read).slice(0, 3)).toMatch(/^..[A-Z]/);
    expect(read.children.length).toBe(paragraph.children.length);
    // And it can still be edited where it stands.
    if (!content.includes("fldSimple") && !content.includes("w:ins") && !content.includes("w:del")) {
      const typed = updateParagraphText(next, 0, `X${textOf(paragraph)}`);
      expect(paragraphAt(typed).sourceXml).toBeDefined();
    }
  });

  it.each(KINDS)("keeps %s when the paragraph itself changes", async (_name, content) => {
    const { model, pkg } = await loadDocx(`<w:p>${properties}${content}</w:p>` + p("Last"));
    expect(await saved(setParagraphAlignment(model, 0, "center"), pkg)).toBe(
      `<w:p>${properties.replace("<w:rPr>", '<w:jc w:val="center"/><w:rPr>')}${content}</w:p>${p("Last")}`
    );
  });

  it("writes each kind of formatting where the schema has it, and off as off", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p>${run("text", '<w:rStyle w:val="Strong"/><w:b/><w:noProof/><w:color w:val="00FF00" w:themeColor="accent1"/><w:sz w:val="20"/><w:lang w:val="en-GB"/>')}</w:p>`
    );
    const next = applyRunStyle(model, 0, 0, {
      bold: false, italic: true, underline: true, strike: true, color: "rgb(255, 0, 16)", highlight: "#fdff02",
      fontSizePt: 10.5, verticalAlign: "superscript", fontFamily: "A & B",
    });
    expect(await saved(next, pkg)).toBe(
      `<w:p>${run("text", '<w:rStyle w:val="Strong"/><w:rFonts w:ascii="A &amp; B" w:hAnsi="A &amp; B" w:cs="A &amp; B"/><w:b w:val="0"/><w:bCs w:val="0"/><w:i/><w:iCs/><w:strike/><w:noProof/><w:color w:val="ff0010"/><w:sz w:val="21"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/><w:lang w:val="en-GB"/>')}</w:p>`
    );
    const cleared = applyRunStyle(next, 0, 0, { underline: false, highlight: undefined, color: undefined, verticalAlign: undefined });
    expect(await saved(cleared, pkg)).toContain(
      '<w:color w:val="auto"/><w:sz w:val="21"/><w:highlight w:val="none"/><w:u w:val="none"/><w:vertAlign w:val="baseline"/>'
    );
  });

  it("writes a paragraph afresh for a formatting that is not written in place", async () => {
    const { model, pkg } = await loadDocx(`<w:p>${run("text")}</w:p>`);
    const next = applyRunStyle(model, 0, 0, { characterSpacingTwips: 20 });
    expect(paragraphAt(next).sourceXml).toBeUndefined();
    expect(await saved(next, pkg)).toContain('<w:spacing w:val="20"/>');
  });

  it("escapes quoted font names and style IDs in a saved selection", async () => {
    const { model } = await loadDocx(`<w:p><w:bookmarkStart w:id="1" w:name="a"/>${run("text")}<w:bookmarkEnd w:id="1"/></w:p>`);
    const editor = captureEditor(model);
    const location = { kind: "paragraph", nodeIndex: 0 } as const;
    editor.setActiveTextRange({ start: { location, offset: 0 }, end: { location, offset: 4 } });
    editor.setFontFamily('"A & B"');
    editor.setParagraphStyle('Title "A"');
    const pkg = await parseDocx(await editor.getDocxBytes());
    const xml = pkg.parts.get("word/document.xml")!.content;
    expect(xml).toContain('<w:pStyle w:val="Title &quot;A&quot;"/>');
    for (const slot of ["ascii", "hAnsi", "cs"]) {
      expect(xml).toContain(`w:${slot}="&quot;A &amp; B&quot;"`);
    }
    expect(xml).toContain('<w:bookmarkStart w:id="1" w:name="a"/>');
    const read = paragraphAt(await buildDocModel(pkg));
    expect(read.style?.styleId).toBe('Title "A"');
    expect(read.children[0]).toMatchObject({ text: "text", style: { fontFamily: '"A & B"' } });
  });

  it("keeps the format of a tracked change of formatting last, and its record", async () => {
    const change = '<w:rPrChange w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>';
    const { model, pkg } = await loadDocx(`<w:p>${run("text", `<w:i/>${change}`)}</w:p>`);
    expect(await saved(toggleRunStyleFlag(model, 0, 0, "bold"), pkg)).toBe(
      `<w:p>${run("text", `<w:b/><w:bCs/><w:i/>${change}`)}</w:p>`
    );
  });

  it("keeps distinct revision IDs and prior formatting when a tracked run is split", async () => {
    const { model } = await loadDocx(tracked(7, "before word after") + tracked(0, "other") + table([[tracked(1, "cell")]]));
    const editor = captureEditor(model);
    const location = { kind: "paragraph", nodeIndex: 0 } as const;
    editor.setActiveTextRange({ start: { location, offset: 7 }, end: { location, offset: 11 } });
    editor.toggleBold();
    const pkg = await parseDocx(await editor.getDocxBytes());
    const reopened = await buildDocModel(pkg);
    expect(boldOf(paragraphAt(reopened))).toBe("before WORD after");
    const { revisions } = await extractDocumentReview(reopened);
    const ids = revisions.map((revision) => revision.sourceId);
    expect(ids).toHaveLength(5);
    expect(ids.every((id) => id !== undefined && /^\d+$/.test(id))).toBe(true);
    expect(new Set(ids).size).toBe(5);
    expect(ids[0]).toBe("7");
    expect(ids.slice(-2)).toEqual(["0", "1"]);
    for (const revision of revisions) {
      expect(revision).toMatchObject({
        kind: "formatting", author: "A", date: "2026-01-01T00:00:00Z",
        properties: { before: [{ name: "w:u", attributes: { "w:val": "single" } }] },
      });
    }
  });

  it("reserves IDs across the document when typing in a different format", async () => {
    const { model, pkg } = await loadDocx(tracked(7, "abc") + tracked(0, "other") + table([[tracked(1, "cell")]]));
    const next = updateParagraphText(model, 0, "aXbc", {
      insertedStyle: { bold: true, italic: true },
      preserveTextRevisions: true,
    });
    const read = (await reopen(next, pkg)).model;
    expect(boldOf(paragraphAt(read))).toBe("aXbc");
    const { revisions } = await extractDocumentReview(read);
    expect(new Set(revisions.map((revision) => revision.sourceId)).size).toBe(5);
  });

  it("writes typed text with the formatting that was picked for it", async () => {
    const content = `<w:bookmarkStart w:id="1" w:name="a"/>${run("ab", "<w:noProof/>")}${field("PAGE", run("1"))}<w:bookmarkEnd w:id="1"/>`;
    const { model, pkg } = await loadDocx(`<w:p>${content}</w:p>`);
    const next = updateParagraphText(model, 0, "aXb1", { insertedStyle: { bold: true } });
    expect(await saved(next, pkg)).toBe(
      `<w:p>${content.replace(run("ab", "<w:noProof/>"), `${run("a", "<w:noProof/>").replace(' xml:space="preserve"', ' xml:space="preserve"')}<w:r><w:rPr><w:b/><w:bCs/><w:noProof/></w:rPr><w:t>X</w:t></w:r><w:r><w:rPr><w:noProof/></w:rPr><w:t>b</w:t></w:r>`)}</w:p>`
    );
  });

  it("keeps the formatting picked in a paragraph without text for what is typed there", async () => {
    const { model, pkg } = await loadDocx('<w:p><w:pPr><w:keepNext/></w:pPr><w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/></w:p>' + p("Last"));
    const next = updateParagraphText(toggleRunStyleFlag(model, 0, 0, "bold"), 0, "typed");
    expect(await saved(next, pkg)).toContain(
      '<w:bookmarkEnd w:id="1"/><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t>typed</w:t></w:r></w:p>'
    );
  });

  it("changes text that waits to be written into the markup along with its formatting", async () => {
    const { model, pkg } = await loadDocx(p("one two") + p("Last"));
    const typed = updateParagraphText(model, 0, "one three");
    expect(await saved(toggleRunStyleFlag(typed, 0, 0, "italic"), pkg)).toBe(
      `<w:p><w:r><w:rPr><w:i/><w:iCs/></w:rPr><w:t>one three</w:t></w:r></w:p>${p("Last")}`
    );
  });
});

describe("formatting in a table", () => {
  const cell = `<w:p><w:bookmarkStart w:id="1" w:name="a"/>${run("same")}<w:bookmarkEnd w:id="1"/></w:p>`;

  it("keeps the table's markup, also where cells are written alike", async () => {
    const source = table([["head", cell.replace('w:id="1" w:name="a"', 'w:id="1" w:name="a"')], ["same", "same"]])
      .replace("<w:tblPr>", '<w:tblPr><w:tblCaption w:val="kept"/>');
    const { model, pkg } = await loadDocx(source + p("Last"));
    const next = cloneDocModel(model);
    const holder = tableAt(next);
    for (const [row, column] of [[1, 0], [0, 1], [1, 1]] as const) {
      const paragraph = holder.rows[row]!.cells[column]!.nodes[0] as ParagraphNode;
      formatRange(paragraph, 0, 2, { bold: true }, holder);
    }
    expect(holder.sourceXml).toBeDefined();
    const xml = await saved(next, pkg);
    expect(xml.match(/<w:b\/>/g)).toHaveLength(3);
    expect(xml).toContain('<w:tblCaption w:val="kept"/>');
    expect(xml).toContain('w:name="a"');
    const read = tableAt((await reopen(next, pkg)).model);
    expect(read.rows.map((entry) => entry.cells.map((held) => boldOf(held.nodes[0] as ParagraphNode))))
      .toEqual([["head", "SAme"], ["SAme", "SAme"]]);
  });
});

describe("the direction of a paragraph", () => {
  it("is read, and its alignment is the side it is seen on", async () => {
    const { model } = await loadDocx(
      p("a", "<w:bidi/>") + p("b", '<w:bidi/><w:jc w:val="right"/>') + p("c", '<w:bidi/><w:jc w:val="both"/>') +
      p("d", '<w:bidi w:val="0"/>') + p("e", '<w:jc w:val="right"/>')
    );
    expect(model.nodes.map((node) => node.type === "paragraph" && [node.style?.rightToLeft, node.style?.align]))
      .toEqual([[true, "right"], [true, "left"], [true, "justify"], [undefined, undefined], [undefined, "right"]]);
  });

  it("is kept when the paragraph is aligned and when it is written afresh", async () => {
    const { model, pkg } = await loadDocx(p("a", "<w:bidi/>") + table([[p("b", '<w:bidi/><w:jc w:val="center"/>')]]));
    const next = setParagraphAlignment(model, 0, "left");
    expect(await saved(next, pkg)).toContain('<w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>');
    expect(paragraphAt((await reopen(next, pkg)).model).style?.align).toBe("left");

    const bare = cloneDocModel(model);
    const holder = tableAt(bare, 1);
    for (const node of [paragraphAt(bare), holder, holder.rows[0]!.cells[0]!.nodes[0]!]) node.sourceXml = undefined;
    const xml = await saved(bare, pkg);
    expect(xml).toMatch(/<w:pPr>(?:(?!<\/w:pPr>).)*<w:bidi\/>(?:(?!<\/w:pPr>).)*<w:jc w:val="left"\/>/);
    expect(xml).toMatch(/<w:tc>.*<w:bidi\/>.*<w:jc w:val="center"\/>/);
  });
});

const STYLES: DocxParts = {
  parts: {
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Base" w:hAnsi="Base"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Display" w:hAnsi="Display"/><w:b/><w:sz w:val="32"/></w:rPr></w:style></w:styles>`,
  },
  relationships: [["rId7", "styles", "styles.xml"]],
  contentTypes: [["word/styles.xml", "styles"]],
};

describe("another style for a paragraph", () => {
  it("decodes imported style references exactly once, including the default and following style", async () => {
    const encoded = "Title &quot;A&quot; &amp;quot;";
    const id = 'Title "A" &quot;';
    const styles = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="${encoded}">` +
      `<w:name w:val="${encoded}"/><w:next w:val="${encoded}"/></w:style></w:styles>`;
    const { model, pkg } = await loadDocx(p("text", `<w:pStyle w:val="${encoded}"/>`), {
      ...STYLES, parts: { "word/styles.xml": styles },
    });
    const normalized = normalizeDocModel(model);
    expect(normalized.metadata.defaultParagraphStyleId).toBe(id);
    expect(normalized.metadata.paragraphStyles[0]).toMatchObject({ id, name: id, nextStyleId: id });
    expect(paragraphAt(normalized).style).toMatchObject({ styleId: id, styleName: id });
    const next = setParagraphAlignment(normalized, 0, "center");
    expect(paragraphAt((await reopen(next, pkg)).model).style?.styleId).toBe(id);
  });

  it("shows text the way the saved file will", async () => {
    const content = `${run("plain ")}${run("small", '<w:sz w:val="16"/>')}`;
    const { model, pkg } = await loadDocx(`<w:p>${content}</w:p>` + p("Last"), STYLES);
    const next = cloneDocModel(model);
    const paragraph = paragraphAt(next);
    const styleOf = (id: string) => model.metadata.paragraphStyles.find((style) => style.id === id)?.runStyle;
    const before = withTextInParagraphStyle(paragraph, styleOf("Normal"), styleOf("Heading1"));
    Object.assign(paragraph, before);
    paragraph.style = { ...paragraph.style, styleId: "Heading1", styleName: "heading 1", headingLevel: 1 };
    commitParagraphFormatting(before, paragraph);
    expect(await saved(next, pkg)).toBe(`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${content}</w:p>${p("Last")}`);
    const look = (held: ParagraphNode) => held.children.map((child) =>
      child.type === "text" && [child.style?.bold, child.style?.fontSizePt, child.style?.fontFamily]);
    expect(look(paragraph)).toEqual([[true, 16, "Display"], [true, 8, "Display"]]);
    expect(look(paragraphAt((await reopen(next, pkg)).model))).toEqual(look(paragraph));
    // The text can still be edited where it stands.
    expect(await saved(updateParagraphText(next, 0, "plain smaller"), pkg)).toContain(
      `${content.replace("small<", "smaller<")}</w:p>`
    );
  });

  it("sets only the outline level for a heading without a style", async () => {
    const { model, pkg } = await loadDocx(p("a", '<w:pStyle w:val="Body"/><w:bidi/>'));
    expect(await saved(setParagraphHeading(model, 0, 2), pkg)).toContain(
      '<w:pStyle w:val="Body"/><w:bidi/><w:outlineLvl w:val="1"/>'
    );
  });
});

describe("replacing text throughout a document", () => {
  it("leaves every other paragraph and table alone", async () => {
    const other = `<w:p><w:bookmarkStart w:id="1" w:name="a"/>${run("other", "<w:noProof/>")}<w:bookmarkEnd w:id="1"/></w:p>`;
    const grid = table([["old", "x"]]).replace("<w:tblPr>", '<w:tblPr><w:tblCaption w:val="kept"/>');
    const found = `<w:p><w:bookmarkStart w:id="2" w:name="b"/>${run("an old and old", "<w:noProof/>")}<w:bookmarkEnd w:id="2"/></w:p>`;
    const { model, pkg } = await loadDocx(other + found + grid);
    expect(await saved(replaceText(model, /old/g, "new"), pkg)).toBe((other + found + grid).replace(/old/g, "new"));
  });
});

describe("content controls around paragraphs", () => {
  const BODY = p("before") +
    control(p("one") + control(p("two"), "<w:showingPlcHdr/>") + table([["cell"]]), '<w:tag w:val="outer"/>') +
    `<w:customXml w:uri="urn:x" w:element="part"><w:customXmlPr><w:attr w:name="k" w:val="v"/></w:customXmlPr>${p("three")}</w:customXml>` +
    `<w:bookmarkStart w:id="9" w:name="late"/>${p("four")}<w:bookmarkEnd w:id="9"/>` + p("last");

  it("stay in a file that is only opened and saved", async () => {
    const { model, pkg } = await loadDocx(BODY);
    expect(await saved(model, pkg)).toBe(BODY);
    expect(await modelToDocumentXml(model, pkg)).toContain(BODY);
  });

  it("stay when their text is formatted or edited, but no longer as a placeholder", async () => {
    const { model, pkg } = await loadDocx(BODY);
    expect(await saved(setParagraphAlignment(model, 2, "right"), pkg)).toBe(
      BODY.replace(p("two"), p("two", '<w:jc w:val="right"/>'))
    );
    expect(await saved(updateParagraphText(model, 2, "typed"), pkg)).toBe(
      BODY.replace("<w:showingPlcHdr/>", "").replace("two", "typed")
    );
  });

  it("go around what is left of their blocks", async () => {
    const { model, pkg } = await loadDocx(BODY);
    const without = (...gone: number[]): DocModel => ({ ...model, nodes: model.nodes.filter((_node, index) => !gone.includes(index)) });
    expect(await saved(without(1), pkg)).toBe(BODY.replace(p("one"), ""));
    expect(await saved(without(2), pkg)).toBe(BODY.replace(control(p("two"), "<w:showingPlcHdr/>"), ""));
    expect(await saved(without(1, 2, 3), pkg)).toBe(BODY.replace(/<w:sdt>.*<\/w:sdt>/, ""));
    const added = { type: "paragraph" as const, children: [{ type: "text" as const, text: "added" }] };
    const nodes = [...model.nodes];
    nodes.splice(2, 0, added);
    expect(await saved({ ...model, nodes }, pkg)).toMatch(/one.*added.*two.*<\/w:sdtContent>.*cell.*<\/w:sdtContent>.*three/);
  });

  it("are left out where other blocks were moved between theirs", async () => {
    const { model, pkg } = await loadDocx(control(p("one") + p("two")) + p("three") + control(p("four")));
    const order = (...indexes: number[]): DocModel => ({ ...model, nodes: indexes.map((index) => model.nodes[index]!) });
    expect(await saved(order(0, 2, 1, 3), pkg)).toBe(p("one") + p("three") + p("two") + control(p("four")));
    expect(await saved(order(3, 0, 1, 2), pkg)).toBe(control(p("four")) + control(p("one") + p("two")) + p("three"));
  });

  it("stay in headers and footers", async () => {
    const story = (tag: string, content: string): string =>
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="${W_NS}">${content}</w:${tag}>`;
    const header = control(p("Title")) + p("plain");
    const { model, pkg } = await loadDocx(p("body"), {
      parts: { "word/header1.xml": story("hdr", header), "word/footer1.xml": story("ftr", control(p("Page"))) },
      relationships: [["rId8", "header", "header1.xml"], ["rId9", "footer", "footer1.xml"]],
      contentTypes: [["word/header1.xml", "header"], ["word/footer1.xml", "footer"]],
      sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="rId8"/><w:footerReference w:type="default" r:id="rId9"/></w:sectPr>',
    });
    const result = await serializeDocModel(model, pkg);
    expect(result.parts.get("word/header1.xml")!.content).toContain(header);
    expect(result.parts.get("word/footer1.xml")!.content).toContain(control(p("Page")));
  });

  it("stand around the right paragraphs after a blank one that is left out", async () => {
    // Reading a file leaves out a blank paragraph the file was last edited in.
    const blank = '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/></w:p>';
    const body = p("a") + blank + control(p("b")) + p("c");
    const { model, pkg } = await loadDocx(body);
    expect(bodyTexts(model)).toEqual(["a", "b", "c"]);
    expect(await saved(model, pkg)).toBe(body);
  });

  it("are opened again from the saved file", async () => {
    const { model, pkg } = await loadDocx(BODY);
    const bytes = await packageToArrayBuffer(await serializeDocModel(toggleRunStyleFlag(model, 1, 0, "bold"), pkg));
    expect(bodyTexts(await buildDocModel(await parseDocx(bytes)))).toEqual(bodyTexts(model));
  });
});

describe("markup written afresh", () => {
  it("escapes both quote delimiters when replacing an attribute", () => {
    const value = `A & "B" <'C'>`;
    for (const quote of ["'", '"']) {
      const tag = setXmlAttribute(`<w:pStyle w:val=${quote}old${quote}/>`, "w:val", value);
      expect(xmlAttribute(tag, "w:val")).toBe(value);
    }
  });

  it("has its properties in the order of the schema, by the right names", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p>${run("text", '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="20"/><w:u w:val="single"/><w:lang w:val="en-GB"/>')}</w:p>${p("kept", '<w:jc w:val="center"/><w:keepNext/>')}`
    );
    const next = cloneDocModel(model);
    paragraphAt(next).sourceXml = undefined;
    const xml = await saved(next, pkg);
    expect(xml).toContain('w:cstheme="minorBidi"');
    expect(xml).not.toContain("w:csTheme");
    expect(xml.indexOf("<w:rFonts")).toBeLessThan(xml.indexOf("<w:b/>"));
    expect(xml.indexOf("<w:color")).toBeLessThan(xml.indexOf("<w:u "));
    // What the file had is not touched, whatever order it is in.
    expect(xml).toContain('<w:pPr><w:jc w:val="center"/><w:keepNext/></w:pPr>');
  });

  it("orders properties and nothing else", () => {
    const nested = "<w:p><w:pPr><w:jc/><w:rPr><w:sz/><w:b/></w:rPr><w:pStyle/></w:pPr><w:r><w:rPr><w14:glow/><w:sz/><w:rFonts/></w:rPr><w:t>&lt;w:rPr&gt;</w:t></w:r></w:p>";
    expect(orderProperties(nested)).toBe(
      "<w:p><w:pPr><w:pStyle/><w:jc/><w:rPr><w:b/><w:sz/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts/><w:sz/><w14:glow/></w:rPr><w:t>&lt;w:rPr&gt;</w:t></w:r></w:p>"
    );
    expect(orderProperties("<w:rPr><w:sz/><w:b/>")).toBe("<w:rPr><w:sz/><w:b/>");
  });

  it("sets, replaces and removes properties by name", () => {
    const change = (xml: string, entries: Array<[string, string | undefined]>) => withProperties(xml, "w:rPr", new Map(entries));
    expect(change("", [["w:sz", "<w:sz/>"], ["w:b", "<w:b/>"]])).toBe("<w:rPr><w:b/><w:sz/></w:rPr>");
    expect(change("<w:rPr/>", [["w:b", "<w:b/>"]])).toBe("<w:rPr><w:b/></w:rPr>");
    expect(change("<w:rPr><w:b/><w:sz/></w:rPr>", [["w:b", undefined], ["w:sz", '<w:sz w:val="1"/>']])).toBe('<w:rPr><w:sz w:val="1"/></w:rPr>');
    expect(change("<w:rPr><w:b/></w:rPr>", [["w:b", undefined]])).toBe("");
    expect(change("<w:rPr><w:b>", [["w:b", undefined]])).toBeUndefined();
  });
});
