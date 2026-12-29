import { describe, expect, it } from "vitest";
import {
  buildDocModel,
  cloneDocModel,
  decodeXmlText,
  extractDocumentReview,
  scanBalancedXml,
  xmlAttribute,
  type DocModel,
  type ParagraphNode,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import { parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { serializeDocModel } from "@extend-ai/react-docx-serializer";
import { getDocxEditorStore, type DocxEditorController } from "../../packages/react-viewer/src/editor";
import { LANDSCAPE, W_NS, loadDocx, p, table, type DocxParts } from "./document-fixtures";
import { captureEditor } from "./editor-fixtures";

const WHO = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
const OTHER = 'w:author="Bo" w:date="2026-01-02T00:00:00Z"';
const MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

const run = (text: string, properties = ""): string =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const gone = (text: string): string => `<w:r><w:delText>${text}</w:delText></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string): string =>
  `${mark("begin")}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${mark("separate")}${result}${mark("end")}`;
const control = (content: string, properties = ""): string =>
  `<w:sdt><w:sdtPr><w:alias w:val="Field"/>${properties}<w:id w:val="7"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const bookmark = (content: string): string =>
  `<w:bookmarkStart w:id="1" w:name="B1"/>${content}<w:bookmarkEnd w:id="1"/>`;
const comment = (content: string): string =>
  `<w:commentRangeStart w:id="3"/>${content}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>`;
const paragraph = (content: string, properties = ""): string =>
  `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ""}${content}</w:p>`;

const PROPERTIES = '<w:keepNext/><w:snapToGrid w:val="0"/>';

const KINDS: Array<[string, string]> = [
  ["a bookmark around the text", bookmark(run("abcdef"))],
  ["a bookmark in the text", `${run("ab")}${bookmark(run("cd"))}${run("ef")}`],
  ["an equation", `${run("abc")}<m:oMath ${MATH}><m:r><m:t>x</m:t></m:r></m:oMath>${run("def")}`],
  ["a page break", `${run("abc")}<w:r><w:br w:type="page"/></w:r>${run("de")}`],
  ["a control in the text", `${run("ab")}${control(run("cd"))}${run("ef")}`],
  ["a field", `${run("ab")}${field("REF a \\h", run("cd"))}${run("ef")}`],
  ["a simple field", `${run("ab")}<w:fldSimple w:instr=" PAGE ">${run("cd")}</w:fldSimple>${run("ef")}`],
  ["a comment", `${run("ab")}${comment(run("cd"))}${run("ef")}`],
  ["a permission range", `<w:permStart w:id="4" w:edGrp="everyone"/>${run("abcdef")}<w:permEnd w:id="4"/>`],
  ["a link", `${run("ab")}<w:hyperlink w:anchor="target" w:history="1">${run("cd")}</w:hyperlink>${run("ef")}`],
  ["a symbol", `${run("abc")}<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>${run("de")}`],
  ["properties the model does not hold", run("abcdef", '<w:rStyle w:val="Strong"/><w:emboss/><w:noProof/>')],
  ["an embedded object", `${run("abc")}<w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="E" ShapeID="s" DrawAspect="Content" ObjectID="_1"/></w:object></w:r>${run("def")}`],
  ["a tracked insertion", `${run("ab")}<w:ins w:id="5" ${WHO}>${run("cd")}</w:ins>${run("ef")}`],
  ["a tracked deletion", `${run("abc")}<w:del w:id="6" ${WHO}>${gone("GONE")}</w:del>${run("def")}`],
  ["an insertion beside a deletion", `${run("ab")}<w:ins w:id="5" ${WHO}>${run("cd")}</w:ins><w:del w:id="6" ${WHO}>${gone("GONE")}</w:del>${run("ef")}`],
  ["a deletion in another's insertion", `${run("ab")}<w:ins w:id="5" ${WHO}>${run("cd")}<w:del w:id="6" ${OTHER}>${gone("GONE")}</w:del></w:ins>${run("ef")}`],
  ["a tracked change of formatting", run("abcdef", `<w:b/><w:rPrChange w:id="8" ${WHO}><w:rPr/></w:rPrChange>`)],
];

const EXTRA: DocxParts = {
  parts: {
    "word/comments.xml": `<w:comments xmlns:w="${W_NS}"><w:comment w:id="3" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>`,
  },
  relationships: [["rId9", "comments", "comments.xml"]],
  contentTypes: [["word/comments.xml", "comments"]],
};
const load = (body: string, extra: DocxParts = EXTRA) => loadDocx(body, extra);

const at = (nodeIndex: number) => ({ kind: "paragraph" as const, nodeIndex });

const textOf = (model: DocModel, index: number): string => {
  const node = model.nodes[index] as ParagraphNode;
  return node.children
    .map((child) => (child.type === "text" ? child.text : child.type === "form-field" ? child.value ?? "" : ""))
    .join("");
};

async function exported(editor: DocxEditorController) {
  const pkg = await parseDocx(await editor.getDocxBytes());
  const xml = pkg.parts.get("word/document.xml")!.content;
  const body = xml.slice(xml.indexOf("<w:body>") + 8, xml.lastIndexOf("</w:body>"));
  return { pkg, body, blocks: blocksOf(body), model: await buildDocModel(pkg) };
}

/** The paragraphs and tables of a body, as written. */
function blocksOf(body: string): string[] {
  const source = `<x>${body}</x>`;
  const { elements } = scanBalancedXml(source);
  return elements
    .filter((element) => element.parentStart === 0 && element.tagName !== "w:sectPr")
    .map((element) => source.slice(element.start, element.end));
}

const OBJECT = new Set(["w:drawing", "w:pict", "w:object", "m:oMath", "m:oMathPara", "mc:AlternateContent"]);
const PROPERTY = new Set(["w:pPr", "w:rPr", "w:sdtPr", "w:sdtEndPr", "w:smartTagPr", "w:customXmlPr"]);
const MARKS = new Set([
  "w:br", "w:tab", "w:sym", "w:fldChar", "w:commentReference", "w:footnoteReference", "w:bookmarkStart", "w:bookmarkEnd",
  "w:commentRangeStart", "w:commentRangeEnd", "w:permStart", "w:permEnd",
]);
const withoutIds = (xml: string): string => xml.replace(/ w:id="\d+"/g, "");

/**
 * Everything some paragraphs hold, in order, each with the revisions and links
 * it stands in. A simple field reads like the field written out in full, and a
 * content control is left out: it cannot go on into a second paragraph.
 */
function atoms(xml: string): string[] {
  const source = `<x>${xml}</x>`;
  const { elements } = scanBalancedXml(source);
  const byStart = new Map(elements.map((element) => [element.start, element]));
  const parentOf = (element: XmlElementRange) =>
    element.parentStart === undefined ? undefined : byStart.get(element.parentStart);
  const context = (element: XmlElementRange): string => {
    const names: string[] = [];
    for (let above = parentOf(element); above; above = parentOf(above)) {
      if (["w:ins", "w:del", "w:moveTo", "w:moveFrom"].includes(above.tagName)) {
        names.push(`${above.tagName} ${xmlAttribute(above.openTag, "w:author")} ${xmlAttribute(above.openTag, "w:date")}`);
      } else if (above.tagName === "w:hyperlink") {
        names.push(`link ${xmlAttribute(above.openTag, "w:anchor") ?? xmlAttribute(above.openTag, "r:id")}`);
      }
    }
    return names.join("/");
  };
  const result: string[] = [];
  const closing: Array<{ end: number; value: string }> = [];
  let skipped = 0;
  for (const element of elements) {
    while (closing.length && element.start >= closing[closing.length - 1]!.end) result.push(closing.pop()!.value);
    if (element.start < skipped) continue;
    if (PROPERTY.has(element.tagName)) {
      skipped = element.end;
      continue;
    }
    const inside = element.selfClosing ? "" : source.slice(element.openEnd, element.closeStart);
    if (OBJECT.has(element.tagName)) {
      result.push(`${element.tagName} ${inside} @${context(element)}`);
      skipped = element.end;
    } else if (element.tagName === "w:t" || element.tagName === "w:delText") {
      const holder = parentOf(element)!;
      const properties = elements.find((child) => child.parentStart === holder.start && child.tagName === "w:rPr");
      const look = properties ? withoutIds(source.slice(properties.start, properties.end)) : "";
      for (const character of decodeXmlText(inside)) result.push(`${character} ${look} @${context(element)}`);
    } else if (element.tagName === "w:instrText") {
      result.push(`instruction ${decodeXmlText(inside).trim()} @${context(element)}`);
    } else if (element.tagName === "w:fldSimple") {
      const where = context(element);
      result.push(
        `w:fldChar w:fldCharType="begin" @${where}`,
        `instruction ${xmlAttribute(element.openTag, "w:instr")!.trim()} @${where}`,
        `w:fldChar w:fldCharType="separate" @${where}`
      );
      closing.push({ end: element.end, value: `w:fldChar w:fldCharType="end" @${where}` });
    } else if (MARKS.has(element.tagName)) {
      result.push(`${element.openTag.slice(1).replace(/\s*\/?>$/, "")} @${context(element)}`);
    }
  }
  while (closing.length) result.push(closing.pop()!.value);
  return result.map(bare);
}

/** Without the namespace declarations that loading a file already drops. */
function bare(xml: string): string {
  return xml.replace(/ xmlns:\w+="[^"]*"/g, "");
}

const REVISION = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange"]);
function revisionIds(body: string): string[] {
  return scanBalancedXml(`<x>${body}</x>`).elements
    .filter((element) => REVISION.has(element.tagName))
    .map((element) => xmlAttribute(element.openTag, "w:id")!);
}
const unique = (values: string[]): boolean => new Set(values).size === values.length;
const count = (xml: string, tag: string): number => xml.match(new RegExp(`<${tag}[\\s/>]`, "g"))?.length ?? 0;

async function reviewed(model: DocModel): Promise<string[]> {
  const { revisions } = await extractDocumentReview(model);
  return [...new Set(revisions.map((revision) => `${revision.kind} ${revision.scope} ${revision.author} ${revision.date}`))].sort();
}

/** Presses Enter in the first paragraph. */
const enter = (editor: DocxEditorController, text: string, start: number, end = start) =>
  editor.splitParagraphAtSelection(text, start, end, at(0));
/** Backspace at the start of the paragraph after the one at `index`. */
const join = (editor: DocxEditorController, length: number, index = 0) =>
  editor.deleteExpandedSelection({
    start: { location: at(index), offset: length },
    end: { location: at(index + 1), offset: 0 },
  });

describe("Enter in a paragraph of a file", () => {
  const offsets = [0, 1, 2, 3, 4, 5, 6];

  it.each(KINDS)("keeps %s wherever the paragraph is cut", async (_name, content) => {
    const source = paragraph(content, PROPERTIES);
    const { model } = await load(source + p("Last"));
    const whole = textOf(model, 0);
    expect(whole).toHaveLength(6);
    for (const offset of offsets) {
      const editor = captureEditor(cloneDocModel(model));
      expect(enter(editor, whole, offset), `at ${offset}`).toBeDefined();
      const result = await exported(editor);
      const [first, second, last] = result.blocks;
      expect(atoms(first! + second!), `at ${offset}`).toEqual(atoms(source));
      expect(last).toBe(p("Last"));
      expect([textOf(result.model, 0), textOf(result.model, 1)], `at ${offset}`).toEqual([whole.slice(0, offset), whole.slice(offset)]);
      for (const half of [first!, second!]) expect(half, `at ${offset}`).toContain(`<w:pPr>${PROPERTIES}`);
      expect(count(first! + second!, "w:sdt"), `at ${offset}`).toBe(count(source, "w:sdt"));
      expect(unique(revisionIds(result.body)), `ids at ${offset}: ${revisionIds(result.body)}`).toBe(true);
    }
  });

  it.each(KINDS)("and joined again keeps %s once", async (_name, content) => {
    const source = paragraph(content, PROPERTIES);
    const { model } = await load(source + p("Last"));
    const whole = textOf(model, 0);
    for (const offset of offsets) {
      const editor = captureEditor(cloneDocModel(model));
      enter(editor, whole, offset);
      expect(join(editor, offset), `at ${offset}`).toBeDefined();
      const result = await exported(editor);
      expect(result.blocks, `at ${offset}`).toHaveLength(2);
      expect(atoms(result.blocks[0]!), `at ${offset}`).toEqual(atoms(source));
      expect(textOf(result.model, 0), `at ${offset}`).toBe(whole);
      expect(result.blocks[0]).toContain(`<w:pPr>${PROPERTIES}`);
      expect(count(result.blocks[0]!, "w:sdt"), `at ${offset}`).toBe(count(source, "w:sdt"));
      expect(unique(revisionIds(result.body)), `ids at ${offset}: ${revisionIds(result.body)}`).toBe(true);
    }
  });

  it("writes a simple field that is cut as a field over both paragraphs", async () => {
    const { model } = await load(paragraph(KINDS[6]![1]) + p("Last"));
    const editor = captureEditor(model);
    enter(editor, "abcdef", 3);
    const [first, second] = (await exported(editor)).blocks;
    expect(first).toContain('w:fldCharType="begin"');
    expect(first).not.toContain('w:fldCharType="end"');
    expect(second).toContain('w:fldCharType="end"');
    expect(first! + second!).not.toContain("w:fldSimple");
  });

  it("keeps a control once, and its placeholder no longer as one, when cut inside", async () => {
    const { model } = await load(paragraph(`${run("ab")}${control(run("cd"), "<w:showingPlcHdr/>")}${run("ef")}`) + p("Last"));
    const editor = captureEditor(model);
    enter(editor, "abcdef", 3);
    const [first, second] = (await exported(editor)).blocks;
    expect(count(first!, "w:sdt")).toBe(1);
    expect(count(second!, "w:sdt")).toBe(0);
    expect(first! + second!).not.toContain("showingPlcHdr");
    expect(first).toContain('<w:alias w:val="Field"/>');
  });

  it("keeps a picture on the side the editor shows it on", async () => {
    const drawing = '<w:r><w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId4"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const source = paragraph(bookmark(`${drawing}${run("abc")}${drawing.replace('id="1"', 'id="2"')}${run("def")}`));
    const { model } = await load(source + p("Last"), {
      relationships: [["rId4", "image", "media/image1.png"]],
      defaults: [["png", "image/png"]],
      binary: { "word/media/image1.png": new Uint8Array([137, 80, 78, 71]) },
    });
    for (const offset of [0, 3, 6]) {
      const editor = captureEditor(cloneDocModel(model));
      enter(editor, "abcdef", offset);
      const result = await exported(editor);
      const [first, second] = result.blocks;
      expect(atoms(first! + second!), `at ${offset}`).toEqual(atoms(source));
      expect([count(first!, "w:drawing"), count(second!, "w:drawing")], `at ${offset}`).toEqual(offset === 0 ? [1, 1] : [2, 0]);
    }
  });

  it("keeps a picture that is all a paragraph holds", async () => {
    const drawing = '<w:r><w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId4"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const source = paragraph(drawing, "<w:keepNext/>");
    const { model } = await load(source + p("Last"), {
      relationships: [["rId4", "image", "media/image1.png"]],
      defaults: [["png", "image/png"]],
      binary: { "word/media/image1.png": new Uint8Array([137, 80, 78, 71]) },
    });
    const editor = captureEditor(model);
    enter(editor, "", 0);
    const [first, second] = (await exported(editor)).blocks;
    expect(first).toBe(source);
    expect(second).toContain("<w:pPr><w:keepNext/></w:pPr>");
    expect(second).not.toContain("w:drawing");
  });

  it("replaces a selection and keeps the halves of what reaches out of it", async () => {
    const source = paragraph(`${run("ab")}<w:bookmarkStart w:id="1" w:name="B1"/>${run("cd")}${field("REF a", run("ef"))}${run("gh")}<w:bookmarkEnd w:id="1"/>`);
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    enter(editor, "abcdefgh", 1, 5);
    const result = await exported(editor);
    const [first, second] = result.blocks;
    expect([textOf(result.model, 0), textOf(result.model, 1)]).toEqual(["a", "fgh"]);
    const written = first! + second!;
    expect([count(written, "w:bookmarkStart"), count(written, "w:bookmarkEnd")]).toEqual([1, 1]);
    expect(written.match(/w:fldCharType="\w+"/g)).toEqual(['w:fldCharType="begin"', 'w:fldCharType="separate"', 'w:fldCharType="end"']);
  });
});

describe("revisions through Enter and joining", () => {
  const CASES: Array<[string, string]> = [
    ["an insertion and a deletion", paragraph(`${run("ab")}<w:ins w:id="0" ${WHO}>${run("cd")}</w:ins><w:del w:id="1" ${OTHER}>${gone("GONE")}</w:del>${run("ef")}`)],
    ["a deletion in an insertion", paragraph(`${run("ab")}<w:ins w:id="0" ${WHO}><w:del w:id="1" ${OTHER}>${gone("GONE")}</w:del>${run("cd")}</w:ins>${run("ef")}`)],
    ["a move", paragraph(`${run("ab")}<w:moveFromRangeStart w:id="0" w:name="m" ${WHO}/><w:moveFrom w:id="1" ${WHO}>${run("GONE")}</w:moveFrom><w:moveFromRangeEnd w:id="0"/><w:moveToRangeStart w:id="2" w:name="m" ${WHO}/><w:moveTo w:id="3" ${WHO}>${run("cd")}</w:moveTo><w:moveToRangeEnd w:id="2"/>${run("ef")}`)],
    ["a change of formatting", paragraph(run("abcdef", `<w:b/><w:rPrChange w:id="0" ${WHO}><w:rPr/></w:rPrChange>`))],
    ["a change of the paragraph", paragraph(run("abcdef"), `<w:jc w:val="center"/><w:pPrChange w:id="0" ${WHO}><w:pPr/></w:pPrChange>`)],
    ["an inserted paragraph mark", paragraph(run("abcdef"), `<w:rPr><w:ins w:id="0" ${WHO}/><w:b/></w:rPr>`)],
    ["a deleted paragraph mark", paragraph(run("abcdef"), `<w:rPr><w:del w:id="0" ${WHO}/></w:rPr>`)],
  ];
  const other = table([[paragraph(`<w:ins w:id="2" ${WHO}>${run("cell")}</w:ins>`), "x"]]);

  it.each(CASES)("keeps %s, with its author and date", async (_name, source) => {
    const { model } = await load(source + p("Last") + other);
    const before = await reviewed(model);
    const whole = textOf(model, 0);
    for (const offset of [0, 1, 3, whole.length]) {
      const editor = captureEditor(cloneDocModel(model));
      enter(editor, whole, offset);
      const split = await exported(editor);
      expect(await reviewed(split.model), `split at ${offset}`).toEqual(before);
      expect(unique(revisionIds(split.body)), `ids at ${offset}: ${revisionIds(split.body)}`).toBe(true);
      expect(split.blocks.slice(0, 2).join("").match(/<w:pPrChange /g)?.length ?? 0).toBe(source.includes("pPrChange") ? 1 : 0);
      join(editor, offset);
      const joined = await exported(editor);
      expect(await reviewed(joined.model), `joined at ${offset}`).toEqual(before);
      expect(unique(revisionIds(joined.body)), `ids joined at ${offset}: ${revisionIds(joined.body)}`).toBe(true);
    }
  });

  it("leaves the mark that was revised at the end of the second paragraph", async () => {
    const { model } = await load(paragraph(run("abcdef"), `<w:rPr><w:ins w:id="0" ${WHO}/></w:rPr>`) + p("Last"));
    const editor = captureEditor(model);
    enter(editor, "abcdef", 3);
    const [first, second] = (await exported(editor)).blocks;
    expect(first).not.toContain("<w:ins ");
    expect(count(second!, "w:ins")).toBe(1);
  });
});

describe("Enter at the end of a section", () => {
  const source = paragraph(run("abcdef"), `<w:keepNext/>${LANDSCAPE}`);

  it.each([0, 3, 6])("keeps the section break once, after offset %i", async (offset) => {
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    enter(editor, "abcdef", offset);
    const result = await exported(editor);
    const [first, second] = result.blocks;
    expect(first).not.toContain("w:sectPr");
    expect(second).toContain(LANDSCAPE);
    expect(result.model.metadata.sections?.map((section) => section.startNodeIndex)).toEqual([0, 2]);
  });

  it("keeps the break of the second paragraph when two are joined", async () => {
    const { model } = await load(p("First") + source + p("Last"));
    const editor = captureEditor(model);
    join(editor, 5);
    const result = await exported(editor);
    expect(result.blocks[0]).toContain(LANDSCAPE);
    expect(textOf(result.model, 0)).toBe("Firstabcdef");
    expect(result.model.metadata.sections?.map((section) => section.startNodeIndex)).toEqual([0, 1]);
  });

  it("leaves out the break of the first paragraph when two are joined", async () => {
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    join(editor, 6);
    const result = await exported(editor);
    expect(result.blocks[0]).not.toContain("w:sectPr");
  });
});

describe("a selection over several paragraphs", () => {
  const first = paragraph(`${run("a")}${run("b")}<w:bookmarkStart w:id="1" w:name="B1"/>${run("cd")}`, "<w:keepNext/>");
  const middle = paragraph(`${run("middle")}<w:permStart w:id="4" w:edGrp="everyone"/>${run("!")}`);
  const last = paragraph(`${field("REF a", run("ghij"))}${run("kl")}<w:bookmarkEnd w:id="1"/><w:permEnd w:id="4"/>`, "<w:keepLines/>");
  const range = {
    start: { location: at(0), offset: 1 },
    end: { location: at(2), offset: 2 },
  };

  it.each([["", "aijkl"], ["X", "aXijkl"]])("replaced by '%s' keeps the halves of what reaches out of it", async (replacement, text) => {
    const { model } = await load(first + middle + last + p("End"));
    const editor = captureEditor(model);
    expect(editor.replaceExpandedSelection(replacement, range)).toBeDefined();
    const result = await exported(editor);
    expect(result.blocks).toHaveLength(2);
    expect(textOf(result.model, 0)).toBe(text);
    const joined = result.blocks[0]!;
    expect(joined).toContain("<w:pPr><w:keepNext/></w:pPr>");
    expect(joined).not.toContain("keepLines");
    expect(joined.match(/w:fldCharType="\w+"/g)).toEqual(['w:fldCharType="begin"', 'w:fldCharType="separate"', 'w:fldCharType="end"']);
    expect(joined).toContain("> REF a </w:instrText>");
    for (const tag of ["w:bookmarkStart", "w:bookmarkEnd", "w:permStart", "w:permEnd"]) expect(count(joined, tag), tag).toBe(1);
    expect(joined).not.toContain("middle");
  });

  it("drops what lies wholly inside it", async () => {
    const { model } = await load(
      paragraph(`${run("ab")}${bookmark(run("cd"))}`) + paragraph(`${field("REF a", run("ef"))}<w:del w:id="6" ${WHO}>${gone("GONE")}</w:del>${comment(run("gh"))}<w:del w:id="7" ${WHO}>${gone("EDGE")}</w:del>${run("ij")}`) + p("End")
    );
    const editor = captureEditor(model);
    editor.deleteExpandedSelection({ start: { location: at(0), offset: 1 }, end: { location: at(1), offset: 4 } });
    const result = await exported(editor);
    expect(textOf(result.model, 0)).toBe("aij");
    for (const tag of ["w:bookmarkStart", "w:fldChar", "w:commentRangeStart", "w:commentReference"]) {
      expect(count(result.blocks[0]!, tag), tag).toBe(0);
    }
    expect(result.blocks[0]).not.toContain("GONE");
    expect(result.blocks[0]).toContain("EDGE");
  });

  it("joins a dropdown in the second paragraph as a dropdown", async () => {
    const dropdown = control(run("cd"), '<w:dropDownList><w:listItem w:displayText="cd" w:value="cd"/></w:dropDownList>');
    const { model } = await load(p("First") + paragraph(`${run("ab")}${dropdown}`) + p("End"));
    const editor = captureEditor(model);
    join(editor, 5);
    const result = await exported(editor);
    expect(result.blocks[0]).toContain(dropdown);
  });

  it("joins an appended empty paragraph without losing the other's markup", async () => {
    const { model } = await load(paragraph(bookmark(run("abc")), PROPERTIES), { sectionProperties: "<w:sectPr/>" });
    const editor = captureEditor(model);
    editor.appendParagraph("");
    join(editor, 3);
    const result = await exported(editor);
    expect(result.blocks[0]).toBe(paragraph(bookmark(run("abc")), PROPERTIES));
  });
});

const NOTES: DocxParts = {
  parts: {
    "word/footnotes.xml": `<w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="2"><w:p><w:r><w:t>n</w:t></w:r></w:p></w:footnote></w:footnotes>`,
  },
  relationships: [["rId8", "footnotes", "footnotes.xml"]],
  contentTypes: [["word/footnotes.xml", "footnotes"]],
};

const WITHOUT_TEXT: Array<[string, string]> = [
  ["a footnote mark", '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'],
  ["a tracked deletion", `<w:del w:id="6" ${WHO}>${gone("GONE")}</w:del>`],
  ["an empty bookmark", bookmark("")],
  ["a field without a result", `${mark("begin")}<w:r><w:instrText xml:space="preserve"> TC "x" </w:instrText></w:r>${mark("end")}`],
  ["an equation", `<m:oMath ${MATH}><m:r><m:t>x</m:t></m:r></m:oMath>`],
  ["an embedded object", '<w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" ObjectID="_1"/></w:object></w:r>'],
];

describe("content without text where a selection starts", () => {
  const fromStart = { start: { location: at(0), offset: 0 }, end: { location: at(1), offset: 1 } };

  it.each(WITHOUT_TEXT)("keeps %s that is all the first of two joined paragraphs holds", async (_name, content) => {
    const { model } = await load(paragraph(content) + p("Last"), NOTES);
    const editor = captureEditor(model);
    join(editor, 0);
    const result = await exported(editor);
    expect(result.blocks).toHaveLength(1);
    expect(atoms(result.blocks[0]!)).toEqual(atoms(content + run("Last")));
  });

  it.each(WITHOUT_TEXT)("keeps %s that is all the second of two joined paragraphs holds", async (_name, content) => {
    const { model } = await load(p("First") + paragraph(content) + p("End"), NOTES);
    const editor = captureEditor(model);
    join(editor, 5);
    const result = await exported(editor);
    expect(result.blocks).toHaveLength(2);
    expect(atoms(result.blocks[0]!)).toEqual(atoms(run("First") + content));
  });

  // The editor shows a formula as a picture, and puts text typed into a
  // paragraph that holds nothing else in front of it.
  const typedInto = (content: string, typed: string): string =>
    content.startsWith("<m:oMath") ? typed + content : content + typed;
  const BOLD = "<w:b/><w:bCs/>";

  it.each(WITHOUT_TEXT)("keeps %s before a selection over two paragraphs, deleted or typed over", async (_name, content) => {
    const source = paragraph(content + run("abc", BOLD)) + p("Last");
    const { model } = await load(source, NOTES);
    const deleted = captureEditor(cloneDocModel(model));
    deleted.deleteExpandedSelection(fromStart);
    expect(atoms((await exported(deleted)).body)).toEqual(atoms(content + run("ast")));

    const typed = captureEditor(cloneDocModel(model));
    typed.replaceExpandedSelection("X", fromStart);
    expect(atoms((await exported(typed)).body)).toEqual(atoms(typedInto(content, run("X", BOLD)) + run("ast")));
  });

  it.each(WITHOUT_TEXT)("keeps %s before a selection in one paragraph that Enter or pasted lines replace", async (_name, content) => {
    const { model } = await load(paragraph(content + run("abc")) + p("Last"), NOTES);
    const split = captureEditor(cloneDocModel(model));
    split.splitParagraphAtSelection("abc", 0, 2, at(0));
    const [before, after] = (await exported(split)).blocks;
    expect(atoms(before!)).toEqual(atoms(content));
    expect(atoms(after!)).toEqual(atoms(run("c")));

    const pasted = captureEditor(cloneDocModel(model));
    pasted.splitParagraphAtSelection("abc", 0, 2, at(0), at(0), ["X", "Y"]);
    const [first, second] = (await exported(pasted)).blocks;
    // The editor picks the look of what is pasted: at the start of a paragraph
    // that is the look of its first run, a footnote mark's too.
    const unstyled = (xml: string) => atoms(xml).map((atom) => atom.replace(/<w:rPr>.*<\/w:rPr>/, ""));
    expect(unstyled(first!)).toEqual(unstyled(typedInto(content, run("X"))));
    expect(unstyled(second!)).toEqual(unstyled(run("Yc")));
  });
});

describe("Enter in a table cell", () => {
  const held = paragraph(`${run("abc")}<m:oMath ${MATH}><m:r><m:t>x</m:t></m:r></m:oMath>${run("def")}`, "<w:keepNext/>");
  const grid = table([[held, held]]).replace("<w:tblPr>", '<w:tblPr><w:tblCaption w:val="kept"/>');
  const cell = { kind: "table-cell" as const, tableIndex: 0, rowIndex: 0, cellIndex: 1, paragraphIndex: 0 };

  it("changes only that paragraph of the table, and joins it again", async () => {
    const { model } = await load(grid + p("Last"));
    const editor = captureEditor(model);
    expect(editor.splitParagraphAtSelection("abcdef", 2, 2, cell)).toBeDefined();
    const split = await exported(editor);
    const written = split.blocks[0]!;
    const cells = written.match(/<w:tc>.*?<\/w:tc>/gs)!;
    expect(cells[0]).toBe(bare(grid.match(/<w:tc>.*?<\/w:tc>/gs)![0]!));
    expect(written).toContain('<w:tblCaption w:val="kept"/>');
    expect(count(cells[1]!, "w:p")).toBe(2);
    expect(count(cells[1]!, "m:oMath")).toBe(1);
    editor.deleteExpandedSelection({
      start: { location: cell, offset: 2 },
      end: { location: { ...cell, paragraphIndex: 1 }, offset: 0 },
    });
    const joined = await exported(editor);
    expect(joined.blocks[0]).toContain('<w:tblCaption w:val="kept"/>');
    const merged = joined.blocks[0]!.match(/<w:tc>.*?<\/w:tc>/gs)![1]!;
    expect(count(merged, "w:p")).toBe(1);
    expect(atoms(merged.match(/<w:p>.*<\/w:p>/s)![0])).toEqual(atoms(held));
  });
});

describe("other ways a paragraph is cut", () => {
  const NUMBERING: DocxParts = {
    parts: {
      "word/numbering.xml": `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    },
    relationships: [["rId7", "numbering", "numbering.xml"]],
    contentTypes: [["word/numbering.xml", "numbering"]],
  };
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

  it("keeps the markup of a list item, and the look of its text", async () => {
    const source = paragraph(bookmark(run("abcdef", "<w:emboss/>")), numbered);
    const { model } = await load(source + p("Last"), NUMBERING);
    const editor = captureEditor(model);
    expect(editor.insertListItemAfterSelection("abcdef", 3, 3, at(0))).toBeDefined();
    const [first, second] = (await exported(editor)).blocks;
    expect(atoms(first! + second!)).toEqual(atoms(source));
    for (const half of [first!, second!]) expect(half).toContain(numbered);
  });

  it("types the next marker of a list written as text", async () => {
    const source = paragraph(bookmark(run("1. abcdef", "<w:emboss/>")));
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    expect(editor.insertListItemAfterSelection("1. abcdef", 6, 6, at(0))).toBeDefined();
    const result = await exported(editor);
    expect([0, 1].map((index) => textOf(result.model, index))).toEqual(["1. abc", "2. def"]);
    expect(count(result.body, "w:bookmarkStart")).toBe(1);
    expect(count(result.body, "w:bookmarkEnd")).toBe(1);
    for (const block of result.blocks.slice(0, 2)) expect(block).toContain("<w:emboss/>");
  });

  it("keeps the markup of the paragraph a floating table is anchored in", async () => {
    const source = paragraph(`${run("abc")}${bookmark(run("def"))}`, PROPERTIES);
    const { model } = await load(table([["cell"]]) + source + p("Last"));
    const editor = captureEditor(model);
    editor.setTableFloating(0, {}, { moveToNodeIndex: 1, anchorTextOffset: 3 });
    const result = await exported(editor);
    const [first, , second] = result.blocks;
    expect([textOf(result.model, 0), textOf(result.model, 2)]).toEqual(["abc", "def"]);
    expect(atoms(first! + second!)).toEqual(atoms(source));
    expect(first).toContain('w:after="0"');
    expect(second).toContain('w:before="0"');
    for (const half of [first!, second!]) expect(half).toContain("<w:keepNext/>");
  });

  it("keeps the markup when several lines are pasted", async () => {
    const source = paragraph(`${run("abc")}${bookmark(run("def"))}`, PROPERTIES);
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    expect(editor.splitParagraphAtSelection("abcdef", 3, 3, at(0), at(0), ["X", "mid", "Y"])).toBeDefined();
    const result = await exported(editor);
    expect([0, 1, 2].map((index) => textOf(result.model, index))).toEqual(["abcX", "mid", "Ydef"]);
    for (const block of result.blocks.slice(0, 3)) expect(block).toContain(`<w:pPr>${PROPERTIES}</w:pPr>`);
    expect(count(result.body, "w:bookmarkStart")).toBe(1);
    expect(result.blocks[2]).toContain('<w:bookmarkStart w:id="1" w:name="B1"/>');
  });

  it("keeps the markup around a selection that lines are pasted over", async () => {
    const first = paragraph(`<w:bookmarkStart w:id="1" w:name="B1"/>${run("abcd", "<w:emboss/>")}`, PROPERTIES);
    const second = paragraph(`${run("efgh", "<w:noProof/>")}<w:bookmarkEnd w:id="1"/>`, "<w:keepLines/>");
    const { model } = await load(first + second + p("Last"));
    const editor = captureEditor(model);
    expect(editor.splitParagraphAtSelection("abcd", 2, 2, at(0), at(1), ["X", "Y"])).toBeDefined();
    const result = await exported(editor);
    expect([0, 1].map((index) => textOf(result.model, index))).toEqual(["abX", "Ygh"]);
    expect(result.blocks).toHaveLength(3);
    expect(result.blocks[0]).toContain('<w:bookmarkStart w:id="1" w:name="B1"/>');
    expect(result.blocks[0]).toContain("<w:emboss/>");
    expect(result.blocks[0]).toContain(`<w:pPr>${PROPERTIES}</w:pPr>`);
    expect(result.blocks[1]).toContain('<w:bookmarkEnd w:id="1"/>');
    expect(result.blocks[1]).toContain("<w:noProof/>");
    expect(result.blocks[1]).toContain("<w:pPr><w:keepLines/></w:pPr>");
  });

  it("takes the number off a list item emptied by a selection, and keeps its markup", async () => {
    const { model } = await load(paragraph(bookmark(run("abc")), `${numbered}<w:keepNext/>`) + p("Last"), NUMBERING);
    const editor = captureEditor(model);
    editor.deleteExpandedSelection({ start: { location: at(0), offset: 0 }, end: { location: at(0), offset: 3 } });
    const [first] = (await exported(editor)).blocks;
    // Word's way of saying that a paragraph has no number.
    expect(first).toContain('<w:numId w:val="0"/>');
    expect(first).toContain("<w:keepNext/>");
    expect(count(first!, "w:bookmarkStart")).toBe(1);
  });

  it("types pasted lines into a paragraph with a simple field", async () => {
    const source = paragraph(`${run("ab")}<w:fldSimple w:instr=" PAGE ">${run("cd")}</w:fldSimple>${run("ef")}`);
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    editor.splitParagraphAtSelection("abcdef", 6, 6, at(0), at(0), ["X", "Y"]);
    const result = await exported(editor);
    expect([0, 1].map((index) => textOf(result.model, index))).toEqual(["abcdefX", "Y"]);
    expect(result.blocks[0]).toContain("PAGE");
  });

  it("gives the paragraph after a heading its following style and keeps the section break", async () => {
    const styles = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:next w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style></w:styles>`;
    const source = paragraph(bookmark(run("abc")), `<w:pStyle w:val="Heading1"/>${LANDSCAPE}`);
    const { model } = await load(source + p("Last"), {
      parts: { "word/styles.xml": styles },
      relationships: [["rId7", "styles", "styles.xml"]],
      contentTypes: [["word/styles.xml", "styles"]],
    });
    const editor = captureEditor(model);
    enter(editor, "abc", 3);
    const [first, second] = (await exported(editor)).blocks;
    expect(first).toBe(source.replace(LANDSCAPE, ""));
    expect(second).toContain(`<w:pStyle w:val="Normal"/>${LANDSCAPE}`);
  });

  it("writes the following style's look into what is typed after a heading, and joins it keeping marks", async () => {
    const styles = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Lead"><w:name w:val="Lead"/><w:next w:val="Body"/></w:style><w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:rPr><w:i/></w:rPr></w:style></w:styles>`;
    const heading = paragraph(run("abc", "<w:b/>"), '<w:pStyle w:val="Lead"/>');
    const { model } = await load(heading + paragraph(bookmark(run("next"))), {
      parts: { "word/styles.xml": styles },
      relationships: [["rId7", "styles", "styles.xml"]],
      contentTypes: [["word/styles.xml", "styles"]],
    });
    const editor = captureEditor(model);
    enter(editor, "abc", 3);
    editor.commitParagraphTextAtRange(at(1), "new", { start: 3, end: 3 }, { insertionOffset: 0 });
    const typed = (await exported(editor)).blocks[1]!;
    expect(typed).toContain('<w:pStyle w:val="Body"/>');
    expect(typed).toContain("<w:i/>");
    expect(typed).not.toContain("<w:b/>");
    join(editor, 3, 1);
    const joined = (await exported(editor)).blocks[1]!;
    expect(joined).toContain("<w:i/>");
    expect(count(joined, "w:bookmarkStart")).toBe(1);
    expect(count(joined, "w:bookmarkEnd")).toBe(1);
  });

  it("is undone and redone without a trace", async () => {
    const source = paragraph(bookmark(run("abcdef")), PROPERTIES);
    const { model } = await load(source + p("Last"));
    const editor = captureEditor(model);
    const before = (await exported(editor)).body;
    enter(editor, "abcdef", 3);
    const split = (await exported(editor)).body;
    editor.undo();
    expect((await exported(editor)).body).toBe(before);
    editor.redo();
    expect((await exported(editor)).body).toBe(split);
  });

  it("leaves the other paragraphs, parts and relationships alone", async () => {
    const other = paragraph(bookmark(run("other", "<w:noProof/>")).replace(/w:id="1"/g, 'w:id="2"').replace("B1", "B2"));
    const { model, pkg } = await load(other + paragraph(comment(run("abcdef"))) + table([["cell"]]) + p("Last"));
    const editor = captureEditor(model);
    editor.splitParagraphAtSelection("abcdef", 3, 3, at(1));
    // Saved over the package it came from, as the viewer saves a loaded file.
    const saved = await serializeDocModel(getDocxEditorStore(editor).getModel(), pkg);
    const document = saved.parts.get("word/document.xml")!.content;
    const blocks = blocksOf(document.slice(document.indexOf("<w:body>") + 8, document.lastIndexOf("</w:body>")));
    expect(blocks[0]).toBe(other);
    expect(blocks.slice(3)).toEqual([table([["cell"]]), p("Last")]);
    expect([...saved.parts.keys()].sort()).toEqual([...pkg.parts.keys()].sort());
    // The serializer declares more namespaces on the root of a part it writes.
    const held = (xml: string) => xml.replace(/<(w:\w+)\s[^>]*>/, "<$1>");
    for (const [name, part] of pkg.parts) {
      if (name !== "word/document.xml") expect(held(saved.parts.get(name)!.content), name).toBe(held(part.content));
    }
  });
});

describe("typing next to a deletion in another's revision", () => {
  it.each(["w:ins", "w:moveTo"])("keeps both revisions inside %s", async (outer) => {
    const source = paragraph(`${run("ab")}<${outer} w:id="5" ${WHO}>${run("cd")}<w:del w:id="6" ${OTHER}>${gone("GONE")}</w:del></${outer}>${run("ef")}`);
    const { model } = await load(source + p("Last"));
    for (const offset of [1, 3, 5]) {
      const editor = captureEditor(cloneDocModel(model));
      const text = "abcdef";
      editor.commitParagraphTextAtRange(at(0), `${text.slice(0, offset)}X${text.slice(offset)}`, { start: offset + 1, end: offset + 1 }, { insertionOffset: offset });
      const result = await exported(editor);
      expect(textOf(result.model, 0), `at ${offset}`).toHaveLength(7);
      expect(result.blocks[0]).toContain("<w:delText>GONE</w:delText>");
      expect(count(result.blocks[0]!, outer)).toBe(1);
      expect(count(result.blocks[0]!, "w:del")).toBe(1);
    }
  });
});
