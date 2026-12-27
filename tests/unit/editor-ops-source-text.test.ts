import { describe, expect, it } from "vitest";
import {
  formFieldDisplayValue,
  type DocModel,
  type ParagraphNode,
  type TableNode,
  type TextStyle,
} from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import {
  createParagraphComment,
  splitParagraphChildrenAtTextOffsets,
  updateParagraphText,
  updateTableCellParagraphText,
  updateTableCellParagraphTextRecursive,
  updateTableCellText,
  type UpdateTextOptions,
} from "@extend-ai/react-docx-editor-ops";
import {
  LANDSCAPE,
  PORTRAIT,
  W_NS,
  bodyTexts,
  loadDocx,
  p,
  reopen,
  savedBody,
  tabbed,
  type DocxParts,
} from "./document-fixtures";

// Typing in a paragraph used to write it out afresh whenever the paragraph
// held something the editor could not patch around, and whatever the document
// model does not hold was then missing from the saved file: a bookmark, a
// comment's anchors, a page or section break. These tests type into such
// paragraphs with the editor's own functions and look at the saved file.

const COMMENTS: DocxParts = {
  parts: {
    "word/comments.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}"><w:comment w:id="0" w:author="A" w:date="2026-01-01T00:00:00Z" w:initials="A"><w:p><w:r><w:t>Check this</w:t></w:r></w:p></w:comment></w:comments>`,
  },
  relationships: [["rId1", "comments", "comments.xml"]],
  contentTypes: [["word/comments.xml", "comments"]],
};

// Every file Word writes has a styles part, and with one each run carries the
// formatting it inherits as well as its own.
const STYLES: DocxParts = {
  parts: {
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style></w:styles>`,
  },
  relationships: [["rId7", "styles", "styles.xml"]],
  contentTypes: [["word/styles.xml", "styles"]],
};

function paragraphAt(model: DocModel, index = 0): ParagraphNode {
  const node = model.nodes[index];
  if (node?.type !== "paragraph") throw new Error("expected a paragraph");
  return node;
}

function tableAt(model: DocModel, index = 0): TableNode {
  const node = model.nodes[index];
  if (node?.type !== "table") throw new Error("expected a table");
  return node;
}

function cellParagraph(table: TableNode, cell: number, index = 0): ParagraphNode {
  const node = table.rows[0]!.cells[cell]!.nodes[index];
  if (node?.type !== "paragraph") throw new Error("expected a paragraph");
  return node;
}

function textOf(paragraph: ParagraphNode): string {
  return paragraph.children
    .map((child) => (child.type === "text" ? child.text : ""))
    .join("");
}

function runTexts(paragraph: ParagraphNode): string[] {
  return paragraph.children.map((child) =>
    child.type === "text" ? child.text : `<${child.type}>`
  );
}

/**
 * The formatting the editor passes along with a keystroke: that of the
 * character after the caret, or of the last one at the end of the paragraph.
 */
function styleAt(paragraph: ParagraphNode, offset: number): TextStyle | undefined {
  let cursor = 0;
  let last: TextStyle | undefined;
  for (const child of paragraph.children) {
    if (child.type !== "text") continue;
    last = child.style;
    cursor += child.text.length;
    if (offset < cursor) return child.style;
  }
  return last;
}

function replaceRange(
  model: DocModel,
  start: number,
  end: number,
  typed: string,
  options?: UpdateTextOptions
): DocModel {
  const paragraph = paragraphAt(model);
  const text = textOf(paragraph);
  return updateParagraphText(
    model,
    0,
    text.slice(0, start) + typed + text.slice(end),
    options ?? { insertedStyle: styleAt(paragraph, start) }
  );
}

/** One call a keystroke, the way the editor types. */
function typeAt(model: DocModel, offset: number, typed: string, options?: UpdateTextOptions): DocModel {
  let next = model;
  let at = offset;
  for (const character of typed) {
    next = replaceRange(next, at, at, character, options);
    at += character.length;
  }
  return next;
}

function backspace(model: DocModel, offset: number, count: number): DocModel {
  let next = model;
  for (let at = offset; at > offset - count; at -= 1) {
    next = replaceRange(next, at - 1, at, "");
  }
  return next;
}

/** What a paragraph says about its runs and what is counted in them. */
function view(paragraph: ParagraphNode) {
  // An empty paragraph has one run made up for the caret, which is not in
  // the file: only its text can be compared.
  const empty = textOf(paragraph) === "";
  return {
    runs: paragraph.children.map((child) =>
      child.type === "text"
        ? {
            text: child.text,
            style: empty ? {} : (child.style ?? {}),
            link: child.link,
          }
        : child.type
    ),
    provenance: empty
      ? 1
      : paragraph.sourceRunProvenance?.runs.map((run) => ({
          style: run.style ?? {},
          link: run.link,
        })),
    bookmarks: (paragraph as { bookmarks?: unknown }).bookmarks,
  };
}

/**
 * A paragraph whose text was changed inside its markup is saved with exactly
 * that markup, and is the paragraph that reading the saved file gives: the
 * same runs in the same order, with the same formatting and the same
 * positions for bookmarks. Comment highlights are placed by those runs.
 */
async function expectSavedAsHeld(
  model: DocModel,
  pkg: OoxmlPackage,
  pick: (model: DocModel) => ParagraphNode = paragraphAt
): Promise<void> {
  const held = pick(model);
  expect(held.sourceXml).toBeDefined();
  expect(held.sourceTextPatch).toBeUndefined();
  expect(await savedBody(model, pkg)).toContain(held.sourceXml!);
  const read = pick((await reopen(model, pkg)).model);
  expect(read.sourceXml).toBe(held.sourceXml);
  expect(view(held)).toEqual(view(read));
}

interface Kind {
  name: string;
  /** A paragraph whose text contains the word "alpha". */
  paragraph: string;
  /** Markup that is in the file before the edit and has to stay in it. */
  marker: string;
  extra?: DocxParts;
}

const KINDS: Kind[] = [
  {
    name: "a bookmark",
    paragraph: `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Bookmark alpha text</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`,
    marker: '<w:bookmarkStart w:id="1" w:name="_Toc1"/>',
  },
  {
    name: "a comment",
    paragraph: `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Comment alpha text</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
    marker: '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>',
    extra: COMMENTS,
  },
  {
    name: "an editing-permission range",
    paragraph: `<w:p><w:permStart w:id="9" w:edGrp="everyone"/><w:r><w:t>Perm alpha text</w:t></w:r><w:permEnd w:id="9"/></w:p>`,
    marker: '<w:permStart w:id="9" w:edGrp="everyone"/>',
  },
  {
    name: "a page break",
    paragraph: `<w:p><w:r><w:t>Page alpha</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>after</w:t></w:r></w:p>`,
    marker: '<w:r><w:br w:type="page"/></w:r>',
  },
  {
    name: "a section break",
    paragraph: tabbed("Break alpha", PORTRAIT),
    marker: `<w:pPr>${PORTRAIT}</w:pPr>`,
  },
];

describe("typing in a paragraph that holds what the editor cannot rebuild", () => {
  for (const kind of KINDS) {
    it(`keeps ${kind.name}`, async () => {
      const { model, pkg } = await loadDocx(kind.paragraph + p("Last"), {
        ...kind.extra,
        sectionProperties: LANDSCAPE,
      });
      const before = bodyTexts(model)[0]!;
      const at = before.indexOf("alpha");
      expect(await savedBody(model, pkg)).toContain(kind.marker);

      // The word is taken out and another put in, a keystroke at a time.
      let next = backspace(model, at + 5, 5);
      expect(bodyTexts(next)[0]).toBe(before.replace("alpha", ""));
      next = typeAt(next, at, "beta");
      expect(bodyTexts(next)[0]).toBe(before.replace("alpha", "beta"));

      const body = await savedBody(next, pkg);
      expect(body).toContain(kind.marker);
      expect(body).toContain(
        before.replace("alpha", "beta").split(/[\t\n]/)[0]
      );
      expect(body).not.toContain("alpha");
      await expectSavedAsHeld(next, pkg);

      // The same after the saved file is opened and saved once more.
      const later = await reopen(next, pkg);
      expect(bodyTexts(later.model)).toEqual(bodyTexts(next));
      expect(await savedBody(later.model, later.pkg)).toContain(kind.marker);
    });
  }

  it("leaves every part of the markup but the text under the caret as it was", async () => {
    const marked = `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Payment is due </w:t></w:r><w:bookmarkStart w:id="1" w:name="due"/><w:r><w:rPr><w:b/></w:rPr><w:t>within 30 days</w:t></w:r><w:bookmarkEnd w:id="1"/><w:proofErr w:type="spellStart"/><w:r><w:t>.</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>`;
    const { model, pkg } = await loadDocx(marked + p("Last"));
    const at = "Payment is due within 3".length;
    const next = replaceRange(model, at - 1, at, "6");

    expect(paragraphAt(next).sourceXml).toBe(
      marked.replace("within 30 days", "within 60 days")
    );
    expect(await savedBody(next, pkg)).toContain(
      marked.replace("within 30 days", "within 60 days")
    );
    // The runs that were not typed in are the very same objects.
    expect(paragraphAt(next).children[0]).toBe(paragraphAt(model).children[0]);
    expect(paragraphAt(next).children[2]).toBe(paragraphAt(model).children[2]);
    await expectSavedAsHeld(next, pkg);
  });
});

describe("where typed text goes", () => {
  const TWO_RUNS = `<w:p><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Thin </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;

  it("goes into the run whose formatting the editor gave it", async () => {
    const { model, pkg } = await loadDocx(TWO_RUNS + p("Last"));
    const [thin, bold] = paragraphAt(model).children;
    if (thin?.type !== "text" || bold?.type !== "text") throw new Error();
    expect(thin.style).not.toEqual(bold.style);
    const boundary = "Thin ".length;

    // Between the two runs, in the formatting of the one after the caret,
    // which is what the editor passes there.
    const asBold = replaceRange(model, boundary, boundary, "very ");
    expect(runTexts(paragraphAt(asBold))).toEqual(["Thin ", "very bold"]);
    expect(await savedBody(asBold, pkg)).toContain(
      TWO_RUNS.replace("<w:t>bold</w:t>", "<w:t>very bold</w:t>")
    );
    await expectSavedAsHeld(asBold, pkg);

    // The same place, in the formatting of the run before the caret.
    const asThin = replaceRange(model, boundary, boundary, "and ", {
      insertedStyle: thin.style,
    });
    expect(runTexts(paragraphAt(asThin))).toEqual(["Thin and ", "bold"]);
    expect(await savedBody(asThin, pkg)).toContain(
      TWO_RUNS.replace("Thin </w:t>", "Thin and </w:t>")
    );
    await expectSavedAsHeld(asThin, pkg);
  });

  it("replaces a selection across runs in the formatting it was given", async () => {
    const { model, pkg } = await loadDocx(TWO_RUNS + p("Last"));
    const [thin, bold] = paragraphAt(model).children;
    if (thin?.type !== "text" || bold?.type !== "text") throw new Error();

    // "in bo" is selected: the end of one run and the start of the next.
    const asThin = replaceRange(model, 2, 7, "at wi", {
      insertedStyle: thin.style,
    });
    expect(runTexts(paragraphAt(asThin))).toEqual(["That wi", "ld"]);
    expect(paragraphAt(asThin).sourceXml).toBe(
      TWO_RUNS.replace(
        '<w:t xml:space="preserve">Thin </w:t>',
        '<w:t xml:space="preserve">That wi</w:t>'
      ).replace("<w:t>bold</w:t>", "<w:t>ld</w:t>")
    );
    await expectSavedAsHeld(asThin, pkg);

    const asBold = replaceRange(model, 2, 7, "at wi", {
      insertedStyle: bold.style,
    });
    expect(runTexts(paragraphAt(asBold))).toEqual(["Th", "at wild"]);
    await expectSavedAsHeld(asBold, pkg);
  });

  it("takes the formatting of the text that stood first when all of it is replaced", async () => {
    const heading = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="2" w:name="_Toc7"/><w:r><w:rPr><w:b/></w:rPr><w:t>Old</w:t></w:r><w:r><w:t xml:space="preserve"> heading</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>`;
    const { model, pkg } = await loadDocx(heading + p("Last"));
    // Nothing says what the new text should look like.
    const next = updateParagraphText(model, 0, "Fish & chips <daily>");
    expect(await savedBody(next, pkg)).toContain(
      '<w:bookmarkStart w:id="2" w:name="_Toc7"/><w:r><w:rPr><w:b/></w:rPr><w:t>Fish &amp; chips &lt;daily&gt;</w:t></w:r><w:r></w:r><w:bookmarkEnd w:id="2"/>'
    );
    expect(runTexts(paragraphAt(next))).toEqual(["Fish & chips <daily>"]);
    await expectSavedAsHeld(next, pkg);
  });

  it("writes text in a formatting the paragraph does not have in a run of its own", async () => {
    const { model, pkg } = await loadDocx(TWO_RUNS + p("Last"));
    const next = replaceRange(model, 2, 2, "x", {
      insertedStyle: { italic: false, underline: true },
    });
    expect(textOf(paragraphAt(next))).toBe("Thxin bold");
    expect(paragraphAt(next).sourceXml).toContain(
      '<w:r><w:rPr><w:i w:val="0"/><w:iCs w:val="0"/><w:u w:val="single"/></w:rPr><w:t>x</w:t></w:r>'
    );
    expect(runTexts(paragraphAt(next))).toEqual(["Th", "x", "in ", "bold"]);
    await expectSavedAsHeld(next, pkg);
  });

  it("extends a link when typing at its end, and keeps the link element", async () => {
    const linked = `<w:p><w:bookmarkStart w:id="3" w:name="ref"/><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink w:anchor="target"><w:r><w:t>the terms</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="3"/></w:p>`;
    const { model, pkg } = await loadDocx(linked + p("Last"));
    const next = typeAt(model, "See the terms".length, " here");
    expect(await savedBody(next, pkg)).toContain(
      '<w:hyperlink w:anchor="target"><w:r><w:t xml:space="preserve">the terms here</w:t></w:r></w:hyperlink>'
    );
    await expectSavedAsHeld(next, pkg);

    const inside = typeAt(model, "See the".length, "se");
    expect(await savedBody(inside, pkg)).toContain(
      '<w:hyperlink w:anchor="target"><w:r><w:t>these terms</w:t></w:r></w:hyperlink>'
    );
    await expectSavedAsHeld(inside, pkg);
  });

  it("keeps a space at either end of a text element, and writes what XML reserves", async () => {
    const { model, pkg } = await loadDocx(KINDS[0]!.paragraph + p("Last"));
    const end = "Bookmark alpha text".length;
    const spaced = typeAt(model, end, " ");
    expect(paragraphAt(spaced).sourceXml).toContain(
      '<w:t xml:space="preserve">Bookmark alpha text </w:t>'
    );
    const more = typeAt(spaced, end + 1, "A&B <c>");
    expect(paragraphAt(more).sourceXml).toContain(
      '<w:t xml:space="preserve">Bookmark alpha text A&amp;B &lt;c&gt;</w:t>'
    );
    await expectSavedAsHeld(more, pkg);
  });

  it("does not cut a character in two", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p><w:bookmarkStart w:id="1" w:name="face"/><w:r><w:t>a\u{1F600}b</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>` +
        p("Last")
    );
    // The two faces share their first half in UTF-16.
    const next = updateParagraphText(model, 0, "a\u{1F601}b");
    expect(paragraphAt(next).sourceXml).toContain("<w:t>a\u{1F601}b</w:t>");
    await expectSavedAsHeld(next, pkg);
  });
});

describe("tabs and line breaks", () => {
  const MARKED = `<w:p><w:bookmarkStart w:id="1" w:name="row"/><w:r><w:rPr><w:b/></w:rPr><w:t>Name: alpha</w:t></w:r><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="end"/><w:bookmarkEnd w:id="2"/></w:p>`;

  it("are written as elements of the run they are typed in", async () => {
    const { model, pkg } = await loadDocx(MARKED + p("Last"));
    const tab = replaceRange(model, 5, 6, "\t");
    expect(paragraphAt(tab).sourceXml).toContain(
      "<w:r><w:rPr><w:b/></w:rPr><w:t>Name:</w:t><w:tab/><w:t>alpha</w:t></w:r>"
    );
    expect(runTexts(paragraphAt(tab))).toEqual(["Name:", "\t", "alpha"]);
    // The bookmark after the run now has three runs before it, not one.
    expect((paragraphAt(tab) as { bookmarks?: unknown }).bookmarks).toEqual([
      { childIndex: 0, name: "row" },
      { childIndex: 3, name: "end" },
    ]);
    await expectSavedAsHeld(tab, pkg);

    const broken = typeAt(tab, "Name:\talpha".length, "\nbeta");
    expect(paragraphAt(broken).sourceXml).toContain(
      "<w:t>Name:</w:t><w:tab/><w:t>alpha</w:t><w:br/><w:t>beta</w:t></w:r>"
    );
    await expectSavedAsHeld(broken, pkg);

    // Typing next to a tab, on either side, and then taking the tab out.
    let next = typeAt(broken, 6, "x");
    next = typeAt(next, 5, "y");
    expect(runTexts(paragraphAt(next))).toEqual([
      "Name:y",
      "\t",
      "xalpha",
      "\n",
      "beta",
    ]);
    next = backspace(next, 7, 1);
    expect(runTexts(paragraphAt(next))).toEqual([
      "Name:y",
      "xalpha",
      "\n",
      "beta",
    ]);
    expect(paragraphAt(next).sourceXml).toContain(
      "<w:t>Name:y</w:t><w:t>xalpha</w:t><w:br/><w:t>beta</w:t>"
    );
    await expectSavedAsHeld(next, pkg);
  });

  it("can be typed where the paragraph has only a tab or a break", async () => {
    const only = `<w:p><w:bookmarkStart w:id="1" w:name="gap"/><w:r><w:tab/></w:r><w:r><w:br w:type="page"/></w:r><w:bookmarkEnd w:id="1"/></w:p>`;
    const { model, pkg } = await loadDocx(only + p("Last"));
    expect(runTexts(paragraphAt(model))).toEqual(["\t", "\n"]);

    let next = typeAt(model, 0, "a");
    next = typeAt(next, 2, "b");
    next = typeAt(next, 4, "c");
    expect(paragraphAt(next).sourceXml).toContain(
      '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r><w:r><w:br w:type="page"/><w:t>c</w:t></w:r>'
    );
    await expectSavedAsHeld(next, pkg);

    // A page break that is typed over goes, like any other character.
    const over = replaceRange(next, 3, 4, "-");
    expect(paragraphAt(over).sourceXml).toContain(
      "<w:r><w:t>a</w:t><w:tab/><w:t>b-</w:t></w:r><w:r><w:t>c</w:t></w:r>"
    );
    await expectSavedAsHeld(over, pkg);
  });
});

describe("taking text out", () => {
  const THREE = `<w:p><w:r><w:t xml:space="preserve">One </w:t></w:r><w:bookmarkStart w:id="1" w:name="two"/><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">2nd </w:t></w:r><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="three"/><w:r><w:t>three</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>`;

  it("removes the text element of a run that is emptied, and counts the bookmarks again", async () => {
    const { model, pkg } = await loadDocx(THREE + p("Last"));
    expect((paragraphAt(model) as { bookmarks?: unknown }).bookmarks).toEqual([
      { childIndex: 1, name: "two" },
      { childIndex: 2, name: "three" },
    ]);
    const next = replaceRange(model, 4, 8, "");
    expect(runTexts(paragraphAt(next))).toEqual(["One ", "three"]);
    expect(paragraphAt(next).sourceXml).toBe(
      THREE.replace('<w:t xml:space="preserve">2nd </w:t>', "")
    );
    expect((paragraphAt(next) as { bookmarks?: unknown }).bookmarks).toEqual([
      { childIndex: 1, name: "two" },
      { childIndex: 1, name: "three" },
    ]);
    await expectSavedAsHeld(next, pkg);
  });

  it("keeps the markup when all of the text is deleted and typed again", async () => {
    const { model, pkg } = await loadDocx(THREE + p("Last"));
    const length = "One 2nd three".length;
    const empty = replaceRange(model, 0, length, "");
    expect(textOf(paragraphAt(empty))).toBe("");
    expect(paragraphAt(empty).sourceXml).toBe(
      '<w:p><w:r><w:t xml:space="preserve"/></w:r><w:bookmarkStart w:id="1" w:name="two"/><w:r><w:rPr><w:i/></w:rPr></w:r><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="three"/><w:r></w:r><w:bookmarkEnd w:id="2"/></w:p>'
    );
    await expectSavedAsHeld(empty, pkg);

    // The text typed next is in the run of the text that stood first.
    const again = typeAt(empty, 0, "New text");
    expect(paragraphAt(again).sourceXml).toContain(
      '<w:p><w:r><w:t xml:space="preserve">New text</w:t></w:r><w:bookmarkStart w:id="1" w:name="two"/>'
    );
    expect((paragraphAt(again) as { bookmarks?: unknown }).bookmarks).toEqual([
      { childIndex: 1, name: "two" },
      { childIndex: 1, name: "three" },
    ]);
    await expectSavedAsHeld(again, pkg);
  });

  it("types into a paragraph written as an empty element", async () => {
    const { model, pkg } = await loadDocx(
      '<w:p w:rsidR="00D95C74" w:rsidRDefault="00D95C74"/>' + p("Last")
    );
    expect(runTexts(paragraphAt(model))).toEqual([""]);
    const first = typeAt(model, 0, "H");
    expect(paragraphAt(first).sourceXml).toBe(
      '<w:p w:rsidR="00D95C74" w:rsidRDefault="00D95C74"><w:r><w:t>H</w:t></w:r></w:p>'
    );
    await expectSavedAsHeld(first, pkg);

    // From here the paragraph is one the editor can patch when it saves.
    const more = typeAt(first, 1, "i ");
    expect(paragraphAt(more).sourceTextPatch).toBeDefined();
    expect(await savedBody(more, pkg)).toContain(
      '<w:p w:rsidR="00D95C74" w:rsidRDefault="00D95C74"><w:r><w:t xml:space="preserve">Hi </w:t></w:r></w:p>'
    );
  });

  it("types into a paragraph that came empty, in the formatting of its paragraph mark", async () => {
    const empty = `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:rPr><w:b/><w:color w:val="1F3864"/></w:rPr></w:pPr><w:bookmarkStart w:id="4" w:name="_Toc9"/><w:bookmarkEnd w:id="4"/></w:p>`;
    const { model, pkg } = await loadDocx(empty + p("Last"));
    expect(runTexts(paragraphAt(model))).toEqual([""]);

    const next = typeAt(model, 0, "Scope");
    expect(paragraphAt(next).sourceXml).toBe(
      empty.replace(
        "</w:p>",
        '<w:r><w:rPr><w:b/><w:color w:val="1F3864"/></w:rPr><w:t>Scope</w:t></w:r></w:p>'
      )
    );
    await expectSavedAsHeld(next, pkg);
  });
});

describe("a paragraph Word has cut into runs of one formatting", () => {
  // Word does this all the time: at a spelling mark, or where a later
  // revision of the document added words. The editor shows such runs as one,
  // which used to stop it patching the paragraph, so the first keystroke had
  // it written out afresh.
  const SPLIT = `<w:p w:rsidR="00A1B2C3" w:rsidRDefault="00D4E5F6"><w:pPr><w:keepNext/>${PORTRAIT}</w:pPr><w:r><w:t xml:space="preserve">Typed in </w:t></w:r><w:proofErr w:type="spellStart"/><w:r w:rsidR="00778899"><w:t>peices</w:t></w:r><w:proofErr w:type="spellEnd"/><w:r><w:t>.</w:t></w:r></w:p>`;

  it("is typed in with its markup, and its section break, kept", async () => {
    const { model, pkg } = await loadDocx(SPLIT + p("Last"), {
      sectionProperties: LANDSCAPE,
    });
    expect(runTexts(paragraphAt(model))).toEqual(["Typed in ", "peices", "."]);

    let next = typeAt(model, "Typed in ".length, "two ");
    next = backspace(next, "Typed in two pei".length, 2);
    next = typeAt(next, "Typed in two p".length, "ie");
    expect(paragraphAt(next).sourceXml).toBe(
      SPLIT.replace("Typed in </w:t>", "Typed in two </w:t>").replace(
        "peices",
        "pieces"
      )
    );
    // One run for each text element, as the file has them.
    expect(runTexts(paragraphAt(next))).toEqual([
      "Typed in two ",
      "pieces",
      ".",
    ]);
    expect(await savedBody(next, pkg)).toContain(
      `<w:pPr><w:keepNext/>${PORTRAIT}</w:pPr>`
    );
    await expectSavedAsHeld(next, pkg);
  });
});

describe("a comment added after typing", () => {
  // Adding a comment writes its anchors into the paragraph's markup, and
  // finds its place there by the paragraph's runs: one run for each text
  // element, with the formatting the markup was read with. A paragraph that
  // was typed in has to be that paragraph still.
  const SPLIT = `<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t xml:space="preserve">Payment is </w:t></w:r><w:r><w:t>due</w:t></w:r><w:r><w:t xml:space="preserve"> on notice.</w:t></w:r></w:p>`;

  it("is anchored in the markup the typing left", async () => {
    const { model, pkg } = await loadDocx(SPLIT + p("Last"));
    const typed = typeAt(model, "Payment is ".length, "over");
    expect(runTexts(paragraphAt(typed))).toEqual([
      "Payment is over",
      "due",
      " on notice.",
    ]);
    expect(paragraphAt(typed).sourceXml).toBe(
      SPLIT.replace("Payment is </w:t>", "Payment is over</w:t>")
    );

    const commented = createParagraphComment(typed, {
      nodeIndex: 0,
      startOffset: "Payment is ".length,
      endOffset: "Payment is overdue".length,
      text: "Since when?",
      author: "Ada",
      initials: "AL",
      date: "2026-07-09T12:00:00Z",
    });
    expect(commented.ok).toBe(true);
    if (!commented.ok) return;
    const id = commented.commentId;
    expect(runTexts(paragraphAt(commented.model))).toEqual([
      "Payment is ",
      "over",
      "due",
      " on notice.",
    ]);
    const anchored = (words: string) =>
      `<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t xml:space="preserve">Payment is </w:t></w:r>` +
      `<w:commentRangeStart w:id="${id}"/><w:r><w:t xml:space="preserve">over</w:t></w:r><w:r><w:t>${words}</w:t></w:r><w:commentRangeEnd w:id="${id}"/>` +
      `<w:r><w:commentReference w:id="${id}"/></w:r><w:r><w:t xml:space="preserve"> on notice.</w:t></w:r></w:p>`;
    expect(await savedBody(commented.model, pkg)).toContain(anchored("due"));

    // And typing goes on inside the commented words, anchors where they were.
    const more = typeAt(commented.model, "Payment is overdue".length, "!");
    expect(paragraphAt(more).sourceXml).toBe(anchored("due!"));
    expect(await savedBody(more, pkg)).toContain(anchored("due!"));
  });
});

describe("a paragraph the editor patched before", () => {
  it("keeps its section break when a later keystroke cannot be patched", async () => {
    const section = `<w:p><w:pPr>${PORTRAIT}</w:pPr><w:r><w:t xml:space="preserve">Ends a </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>section</w:t></w:r></w:p>`;
    const { model, pkg } = await loadDocx(section + p("Last"), {
      sectionProperties: LANDSCAPE,
    });
    // Typing that leaves each run in place is patched into the markup when
    // the file is saved: the markup held here still has the old text.
    let typed = typeAt(model, "Ends a section".length, "!");
    typed = replaceRange(typed, 4, 5, "\t");
    expect(paragraphAt(typed).sourceTextPatch).toBeDefined();
    expect(paragraphAt(typed).sourceXml).toBe(section);
    expect(runTexts(paragraphAt(typed))).toEqual(["Ends\ta ", "section!"]);

    // Taking a whole run out cannot be patched that way.
    const next = replaceRange(typed, 7, 15, "");
    expect(paragraphAt(next).sourceXml).toBe(
      `<w:p><w:pPr>${PORTRAIT}</w:pPr><w:r><w:t xml:space="preserve">Ends</w:t><w:tab/><w:t xml:space="preserve">a </w:t></w:r><w:r><w:rPr><w:b/></w:rPr></w:r></w:p>`
    );
    expect(runTexts(paragraphAt(next))).toEqual(["Ends", "\t", "a "]);
    expect(await savedBody(next, pkg)).toContain(`<w:pPr>${PORTRAIT}</w:pPr>`);
    await expectSavedAsHeld(next, pkg);
  });
});

describe("manual typing beside tracked text", () => {
  const deletion = '<w:del w:id="6" w:author="A"><w:r><w:delText>older</w:delText></w:r></w:del>';
  const insertion = '<w:ins w:id="7" w:author="A"><w:r><w:t>newer</w:t></w:r></w:ins>';

  it("preserves moves, formatting changes and paragraph marks when editing nearby text", async () => {
    const changes = [
      '<w:pPr><w:rPr><w:ins w:id="1" w:author="A"/></w:rPr></w:pPr>',
      '<w:moveFrom w:id="2" w:author="A"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom>',
      '<w:moveTo w:id="3" w:author="A"><w:r><w:t>Moved</w:t></w:r></w:moveTo>',
      '<w:r><w:rPr><w:b/><w:rPrChange w:id="4" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>',
    ];
    const { model, pkg } = await loadDocx(`<w:p>${changes.join("")}<w:r><w:t>after</w:t></w:r></w:p>`);
    const next = typeAt(model, textOf(paragraphAt(model)).length, "wards", { preserveTextRevisions: true });
    const xml = await savedBody(next, pkg);
    for (const change of changes) expect(xml).toContain(change);
    expect(bodyTexts((await reopen(next, pkg)).model)[0]).toBe("Movedboldafterwards");
  });

  it("retains both revisions across edits to ordinary text and at insertion boundaries", async () => {
    const { model, pkg } = await loadDocx('<w:p><w:r><w:t>Before</w:t></w:r>' + deletion + insertion + '</w:p>');
    const options = { preserveTextRevisions: true };
    let next = replaceRange(model, 0, 6, "Prior", options);
    next = typeAt(next, 5, " ", options);
    next = typeAt(next, 11, " again", options);
    const xml = await savedBody(next, pkg);
    expect(xml).toContain(deletion);
    expect(xml).toContain(insertion);
    expect(bodyTexts((await reopen(next, pkg)).model)[0]).toBe("Prior newer again");
  });
});

describe("content this leaves to the editor as before", () => {
  const AS_BEFORE: Array<[string, string]> = [
    [
      "a tracked insertion",
      `<w:p><w:r><w:t xml:space="preserve">Revision alpha </w:t></w:r><w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>`,
    ],
    [
      "a tracked deletion",
      `<w:p><w:r><w:t xml:space="preserve">Deletion alpha </w:t></w:r><w:del w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del></w:p>`,
    ],
    [
      "a tracked change of formatting",
      `<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>Format alpha</w:t></w:r><w:r><w:tab/></w:r></w:p>`,
    ],
  ];
  for (const [name, paragraph] of AS_BEFORE) {
    it(`does not edit inside the markup of ${name}`, async () => {
      const { model } = await loadDocx(paragraph + p("Last"));
      const text = bodyTexts(model)[0]!;
      const next = updateParagraphText(model, 0, text.replace("alpha", "beta"));
      expect(next).not.toBe(model);
      expect(textOf(paragraphAt(next))).toBe(text.replace("alpha", "beta"));
      expect(paragraphAt(next).sourceXml).toBeUndefined();
    });
  }
});

const FOOTNOTES: DocxParts = {
  parts: {
    ...STYLES.parts,
    "word/footnotes.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="2"><w:p><w:r><w:t>A note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
  },
  relationships: [...STYLES.relationships!, ["rId2", "footnotes", "footnotes.xml"]],
  contentTypes: [...STYLES.contentTypes!, ["word/footnotes.xml", "footnotes"]],
};
const run = (text: string, properties = ""): string =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const fieldCharacter = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string): string =>
  `${fieldCharacter("begin")}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${fieldCharacter("separate")}${result}${fieldCharacter("end")}`;
const control = (properties: string, text: string): string =>
  `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${text ? `<w:r><w:t>${text}</w:t></w:r>` : "<w:r/>"}</w:sdtContent></w:sdt>`;
const NOTE = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>';
const EQUATION = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x=1</m:t></m:r></m:oMath>';
const EQUATION_OBJECT = '<w:r><w:object w:dxaOrig="800" w:dyaOrig="400"><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_i1025" style="width:40pt;height:20pt"/><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1"/></w:object></w:r>';

describe("typing around content that is not text", () => {
  // The parser moves namespaces declared inside a paragraph to its root.
  const local = (xml: string): string => xml.replace(/ xmlns:\w+="[^"]*"/g, "");
  const shown = (model: DocModel): string =>
    paragraphAt(model)
      .children.map((child) =>
        child.type === "text"
          ? child.text
          : child.type === "form-field"
            ? (child.value ?? "")
            : ""
      )
      .join("");
  const edit = (model: DocModel, change: (text: string) => string, options?: UpdateTextOptions): DocModel =>
    updateParagraphText(model, 0, change(shown(model)), options);
  /** The edited paragraph as it is saved, and as a later visit reads it. */
  async function saved(model: DocModel, pkg: OoxmlPackage): Promise<string> {
    const held = paragraphAt(model).sourceXml;
    expect(held).toBeDefined();
    const later = await reopen(model, pkg);
    expect(shown(later.model)).toBe(shown(model));
    expect(paragraphAt(later.model).sourceXml).toBe(held);
    return held!;
  }

  const AROUND: Array<[string, string]> = [
    ["a page number", field("PAGE", run("1"))],
    ["a cross-reference", field("REF _Ref1 \\h", run("Section ") + run("4", "<w:b/>"))],
    ["a field inside another", `${fieldCharacter("begin")}<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>${field("PAGE", run("1"))}<w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>${fieldCharacter("separate")}${run("a")}${fieldCharacter("end")}`],
    ["a footnote", NOTE],
    ["an equation", EQUATION],
    ["an equation object", EQUATION_OBJECT],
    ["a content control", control('<w:alias w:val="Name"/><w:tag w:val="name"/>', "value")],
    ["a placeholder", control('<w:alias w:val="Name"/><w:showingPlcHdr/>', "Click here")],
    ["a text control", control("<w:text/>", "value")],
    ["an empty text control", control("<w:text/>", "")],
  ];
  const START = '<w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr><w:bookmarkStart w:id="1" w:name="mark"/>';
  for (const [name, kept] of AROUND) {
    it(`keeps ${name}, and the paragraph's own markup`, async () => {
      const { model, pkg } = await loadDocx(
        `<w:p>${START}${run("Before ")}${kept}${run(" after")}<w:bookmarkEnd w:id="1"/></w:p>` + p("Last"),
        FOOTNOTES
      );
      const next = edit(
        edit(model, (text) => text.replace("Before", "Ahead")),
        (text) => `${text} it`
      );
      expect(await saved(next, pkg)).toBe(
        local(`<w:p>${START}${run("Ahead ")}${kept}${run(" after it")}<w:bookmarkEnd w:id="1"/></w:p>`)
      );
      // Everything that was in the paragraph is still in it on the page.
      expect(paragraphAt(next).children.map((child) => child.type)).toEqual(
        paragraphAt(model).children.map((child) => child.type)
      );
    });

    it(`types right beside ${name} without changing it`, async () => {
      const { model, pkg } = await loadDocx(
        `<w:p>${run("Before", "<w:i/>")}${kept}${run("after", "<w:b/>")}</w:p>` + p("Last"),
        FOOTNOTES
      );
      const at = "Before".length;
      const next = edit(model, (text) => `${text.slice(0, at)}!${text.slice(at)}`);
      const xml = await saved(next, pkg);
      expect(xml).toContain(local(kept));
      expect(shown(next)).toBe(shown(model).replace("Before", "Before!"));
    });
  }

  it("writes a run of its own at the end of a paragraph that ends in a field", async () => {
    const page = field("PAGE", run("1", "<w:i/>"));
    const { model, pkg } = await loadDocx(`<w:p>${run("Page ")}${page}</w:p>` + p("Last"), STYLES);
    const typed = typeAt(model, "Page 1".length, " of 2");
    expect(await saved(typed, pkg)).toBe(
      `<w:p>${run("Page ")}${page}${run(" of 2", "<w:i/>")}</w:p>`
    );
  });

  it("writes a run of its own at the start of a paragraph that starts with a field", async () => {
    const page = field("PAGE", run("1"));
    const { model, pkg } = await loadDocx(`<w:p>${page}${run(" of 2")}</w:p>` + p("Last"), STYLES);
    const typed = edit(model, (text) => `Page ${text}`);
    expect(await saved(typed, pkg)).toBe(`<w:p>${run("Page ")}${page}${run(" of 2")}</w:p>`);
  });

  it("does not make text typed after a cross-reference part of its link", async () => {
    const reference = field("REF _Ref1 \\h", run("Section 4"));
    const { model, pkg } = await loadDocx(`<w:p>${run("See ")}${reference}</w:p>` + p("Last"), STYLES);
    expect(paragraphAt(model).children[1]).toMatchObject({ link: "#_Ref1" });
    const typed = typeAt(model, "See Section 4".length, ".");
    expect(await saved(typed, pkg)).toBe(`<w:p>${run("See ")}${reference}<w:r><w:t>.</w:t></w:r></w:p>`);
    const last = paragraphAt(typed).children[2];
    expect(last?.type === "text" && last.text).toBe(".");
    expect(last?.link).toBeUndefined();
  });

  it("does not raise text added after a footnote", async () => {
    const { model, pkg } = await loadDocx(`<w:p>${run("Noted")}${NOTE}</w:p>` + p("Last"), FOOTNOTES);
    const typed = edit(model, (text) => `${text} here`);
    expect(await saved(typed, pkg)).toBe(`<w:p>${run("Noted")}${NOTE}${run(" here")}</w:p>`);
  });

  it("types into a paragraph that holds only an equation", async () => {
    const { model, pkg } = await loadDocx(`<w:p>${EQUATION}</w:p>` + p("Last"), STYLES);
    const typed = edit(model, () => "Where");
    expect(await saved(typed, pkg)).toBe(local(`<w:p><w:r><w:t>Where</w:t></w:r>${EQUATION}</w:p>`));
  });

  it("types in a content control that only wraps its text", async () => {
    const named = (text: string): string => control('<w:alias w:val="Name"/><w:lock w:val="sdtLocked"/>', text);
    const { model, pkg } = await loadDocx(`<w:p>${run("Name ")}${named("value")}</w:p>` + p("Last"));
    const typed = edit(model, (text) => text.replace("value", "values"));
    expect(await saved(typed, pkg)).toBe(`<w:p>${run("Name ")}${named("values")}</w:p>`);
  });

  it("types in the text of a link written as a field", async () => {
    const link = (text: string): string => field('HYPERLINK "https://example.com"', run(text));
    const { model, pkg } = await loadDocx(`<w:p>${run("Go ")}${link("here")}${run(" now")}</w:p>` + p("Last"));
    const typed = edit(model, (text) => text.replace("here", "there"));
    expect(await saved(typed, pkg)).toBe(`<w:p>${run("Go ")}${link("there")}${run(" now")}</w:p>`);
  });

  it("keeps the start of a field that ends in a later paragraph", async () => {
    const start = `${fieldCharacter("begin")}<w:r><w:instrText> TOC </w:instrText></w:r>${fieldCharacter("separate")}`;
    const { model, pkg } = await loadDocx(
      `<w:p>${start}${run("Scope")}<w:r><w:tab/></w:r>${field("PAGEREF _Toc1", run("3"))}</w:p><w:p>${run("Terms")}${fieldCharacter("end")}</w:p>`
    );
    const typed = edit(model, (text) => text.replace("Scope", "Scopes"));
    expect(await saved(typed, pkg)).toContain(`<w:p>${start}${run("Scopes")}<w:r><w:tab/></w:r>`);
  });

  it("keeps the formatting of text deleted beside a field for what is typed next", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p>${run("No", "<w:b/>")}${EQUATION}</w:p>` + p("Last"),
      STYLES
    );
    const typed = typeAt(backspace(model, 2, 2), 0, "Yes");
    expect(await saved(typed, pkg)).toBe(
      local(`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Yes</w:t></w:r>${EQUATION}</w:p>`)
    );
  });

  it("keeps a field in a table cell, and the table's own markup", async () => {
    const page = field("PAGE", run("1"));
    const cell = (inner: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const table = (text: string): string =>
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(`<w:p>${run(text)}${page}</w:p>`)}${cell(p("Plain"))}</w:tr></w:tbl>`;
    const { model, pkg } = await loadDocx(table("Page ") + p("Last"));
    const next = updateTableCellParagraphText(model, 0, 0, 0, 0, "Leaf 1");
    expect(tableAt(next).sourceXml).toBe(table("Leaf "));
    expect(await savedBody(next, pkg)).toContain(table("Leaf "));
  });

  it.each([
    // Word would work the field out again over what was typed.
    ["a field's result", field("PAGE", run("12")), "12", "132", run("132")],
    ["a field inside another's result", field("REF a", run("See ") + field("PAGE", run("12"))), "12", "132", run("See ") + run("132")],
    ["a placeholder", control('<w:alias w:val="N"/><w:showingPlcHdr/>', "Click"), "Click", "Clock", control('<w:alias w:val="N"/>', "Clock")],
    ["text that comes from data", control('<w:alias w:val="N"/><w15:dataBinding w:xpath="/a" w:storeItemID="{0}"/>', "Bound"), "Bound", "Round", control('<w:alias w:val="N"/>', "Round")],
    ["text that is locked", control('<w:alias w:val="N"/><w:lock w:val="sdtContentLocked"/>', "Fixed"), "Fixed", "Mixed", control('<w:alias w:val="N"/>', "Mixed")],
  ])("makes ordinary text of %s when it is edited, and keeps the rest", async (_name, kept, from, to, left) => {
    const around = (inside: string): string =>
      `<w:p><w:pPr><w:bidi/></w:pPr><w:bookmarkStart w:id="1" w:name="mark"/>${run("Before ")}${inside}${run(" after ")}${field("DATE", run("today"))}<w:bookmarkEnd w:id="1"/></w:p>`;
    const { model, pkg } = await loadDocx(around(kept) + p("Last"));
    const next = edit(model, (text) => text.replace(from, to));
    expect(await saved(next, pkg)).toBe(around(left));
  });

  it("keeps controls and equations that stand in one paragraph on the page", async () => {
    const { model } = await loadDocx(
      `<w:p>${run("A ")}${EQUATION}${run(" b ")}${control("<w:text/>", "")}${control("<w:text/>", "A")}${run(" z")}</w:p>` + p("Last")
    );
    const kinds = (value: DocModel): string[] =>
      paragraphAt(value).children.map((child) => (child.type === "text" ? child.text : child.type));
    expect(kinds(edit(model, (text) => `${text}!`))).toEqual(["A ", "image", " b ", "form-field", "form-field", " z!"]);
    // Without its markup too, as after a change of formatting.
    const bare = { ...model, nodes: [{ ...paragraphAt(model), sourceXml: undefined }, ...model.nodes.slice(1)] };
    expect(kinds(edit(bare, (text) => `${text}!`))).toEqual(["A ", "image", " b ", "form-field", "form-field", " z!"]);
    expect(kinds(edit(bare, (text) => `A ${text}`))).toEqual(["A A ", "image", " b ", "form-field", "form-field", " z"]);
  });

  const DROPDOWN = '<w:dropDownList><w:listItem w:displayText="Red one" w:value="r"/><w:listItem w:displayText="Blue one" w:value="b"/></w:dropDownList>';
  const CHECKBOX = '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="0"/></w14:checkbox>';
  const DATE = '<w:date w:fullDate="2026-01-02T00:00:00Z"><w:dateFormat w:val="M/d/yyyy"/></w:date>';
  /** The paragraph with each control's text in brackets, as the editor counts it. */
  const pieces = (children: ParagraphNode["children"]): string =>
    children.map((child) =>
      child.type === "text"
        ? child.text
        : child.type === "form-field"
          ? `[${formFieldDisplayValue(child)}]`
          : "(image)"
    ).join("");
  const typedInto = async (body: string, text: string, bare = false): Promise<string> => {
    const { model } = await loadDocx(`<w:p>${body}</w:p>` + p("Last"), FOOTNOTES);
    const first = { ...paragraphAt(model), ...(bare ? { sourceXml: undefined } : undefined) };
    return pieces(paragraphAt(updateParagraphText({ ...model, nodes: [first, ...model.nodes.slice(1)] }, 0, text)).children);
  };

  // With the paragraph's own markup and, as after a change of formatting, without.
  describe.each([[false], [true]])("a form control in the text (written afresh: %s)", (bare) => {
    it.each([
      ["a text control", "<w:text/>", "val"],
      ["a date", DATE, "1/2/2026"],
      ["a dropdown", DROPDOWN, "Blue one"],
      ["a checkbox", CHECKBOX, "☐"],
    ])("keeps its place while text is typed around %s", async (_name, properties, value) => {
      const body = `${run("Before ")}${control(properties, value)}${run(" after")}`;
      expect(await typedInto(body, `X Before ${value} after`, bare)).toBe(`X Before [${value}] after`);
      expect(await typedInto(body, `Before X${value} after`, bare)).toBe(`Before X[${value}] after`);
      expect(await typedInto(body, `Before ${value}X after`, bare)).toBe(`Before [${value}]X after`);
      expect(await typedInto(body, `Before ${value} after X`, bare)).toBe(`Before [${value}] after X`);
    });

    it("takes what is typed inside its text as its value", async () => {
      const body = `${run("Before ")}${control("<w:text/>", "value")}${run(" after")}`;
      expect(await typedInto(body, "Before valXue after", bare)).toBe("Before [valXue] after");
      expect(await typedInto(body, "Before vue after", bare)).toBe("Before [vue] after");
      const date = `${run("On ")}${control(DATE, "1/2/2026")}${run(" at")}`;
      expect(await typedInto(date, "On 1/2/2027 at", bare)).toBe("On [1/2/2027] at");
    });

    it("keeps a choice whole and puts text typed over it beside it, once", async () => {
      const dropdown = `${run("Pick ")}${control(DROPDOWN, "Blue one")}${run(" now")}`;
      expect(await typedInto(dropdown, "Pick BluXe one now", bare)).toBe("Pick [Blue one]X now");
      expect(await typedInto(dropdown, "Pick now", bare)).toBe("Pick [Blue one]now");
      const checkbox = `${run("Tick ")}${control(CHECKBOX, "☐")}${run(" now")}`;
      expect(await typedInto(checkbox, "Tick X now", bare)).toBe("Tick [☐]X now");
      expect(await typedInto(checkbox, "Tick  now", bare)).toBe("Tick [☐] now");
    });

    it("does not copy its text when a wider edit reaches into it", async () => {
      const body = `${run("Before ")}${control("<w:text/>", "value")}${run(" after")}`;
      expect(await typedInto(body, "BeforXue after", bare)).toBe("BeforX[value] after");
    });

    it("tells text typed beside it from the same text inside it", async () => {
      const date = `${run("On ")}${control(DATE, "1/2/2026")}${run(" at")}`;
      expect(await typedInto(date, "On 11/2/2026 at", bare)).toBe("On 1[1/2/2026] at");
      const text = `${run("On ")}${control("<w:text/>", "val")}${run(" at")}`;
      expect(await typedInto(text, "On vval at", bare)).toBe("On v[val] at");
    });

    it("keeps its place among images", async () => {
      const body = `${run("A ")}${EQUATION}${run(" b ")}${control("<w:text/>", "val")}${run(" z")}`;
      expect(await typedInto(body, "A  bX val z", bare)).toBe("A (image) bX [val] z");
      expect(await typedInto(body, "A  b vXal z", bare)).toBe("A (image) b [vXal] z");
    });
  });

  it("drops a control's prompt for what is typed, and does not eat into it", async () => {
    const body = `${run("Name ")}${control("<w:showingPlcHdr/><w:text/>", "Click here")}${run(" end")}`;
    expect(await typedInto(body, "Name Click hereX end")).toBe("Name [Click here]X end");
    expect(await typedInto(body, "Name CliXck here end")).toBe("Name [X] end");
    expect(await typedInto(body, "Name Click her end")).toBe("Name [Click here] end");
  });

  it("does not raise text typed after a note mark in a paragraph written afresh", async () => {
    const { model } = await loadDocx(`<w:p>${run("Noted", "<w:i/>")}${NOTE}</w:p>` + p("Last"), FOOTNOTES);
    const bare = { ...model, nodes: [{ ...paragraphAt(model), sourceXml: undefined }, ...model.nodes.slice(1)] };
    const children = paragraphAt(edit(bare, (text) => `${text} here`)).children;
    expect(children.some((child) => child.type === "text" && child.noteReference)).toBe(true);
    const typed = children.filter((child) => child.type === "text" && child.text.includes("here"));
    expect(typed).toHaveLength(1);
    expect(typed[0]!.style).toMatchObject({ italic: true });
    expect(typed[0]!.style?.verticalAlign).not.toBe("superscript");
  });

  it("splits a paragraph on the side of a control the caret is on", async () => {
    const { model } = await loadDocx(
      `<w:p>${run("Pick ")}${control(DROPDOWN, "Blue one")}${run(" now")}</w:p>` + p("Last")
    );
    const text = "Pick Blue one now";
    const split = (at: number): string[] => {
      const { beforeChildren, afterChildren } = splitParagraphChildrenAtTextOffsets(paragraphAt(model), text, at, at);
      return [pieces(beforeChildren), pieces(afterChildren)];
    };
    expect(split(2)).toEqual(["Pi", "ck [Blue one] now"]);
    expect(split("Pick ".length)).toEqual(["Pick ", "[Blue one] now"]);
    expect(split("Pick Blue one".length)).toEqual(["Pick [Blue one]", " now"]);
    expect(split(text.length)).toEqual(["Pick [Blue one] now", ""]);
  });
});

describe("a paragraph in a table cell", () => {
  const ROW_MARK =
    '<w:trPr><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>';
  const cell = (inner: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
  const tableOf = (cells: string[], rowProperties = ""): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${rowProperties}${cells.map(cell).join("")}</w:tr></w:tbl>`;
  const MARKED = `<w:p><w:bookmarkStart w:id="1" w:name="cellmark"/><w:r><w:t>Cell alpha</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;
  const EDITED = MARKED.replace("alpha", "beta");

  const EDITS: Array<[string, (model: DocModel) => DocModel]> = [
    [
      "by its place in the cell",
      (model) => updateTableCellParagraphText(model, 0, 0, 0, 0, "Cell beta"),
    ],
    [
      "by its place among the cell's paragraphs, nested ones counted",
      (model) =>
        updateTableCellParagraphTextRecursive(model, 0, 0, 0, 0, "Cell beta"),
    ],
    [
      "by the text of the whole cell",
      (model) => updateTableCellText(model, 0, 0, 0, "Cell beta"),
    ],
  ];
  for (const [name, edit] of EDITS) {
    it(`keeps a bookmark and the table's own markup when it is edited ${name}`, async () => {
      const { model, pkg } = await loadDocx(
        tableOf([MARKED, p("Plain cell")], ROW_MARK) + p("Last")
      );
      const next = edit(model);
      const table = tableAt(next);
      expect(cellParagraph(table, 0).sourceXml).toBe(EDITED);
      // The table is still saved from its own markup, with the paragraph's
      // new markup in it.
      expect(table.sourceXml).toBe(
        tableAt(model).sourceXml!.replace(MARKED, EDITED)
      );
      const body = await savedBody(next, pkg);
      expect(body).toContain(EDITED);
      expect(body).toContain(ROW_MARK);
      await expectSavedAsHeld(next, pkg, (m) => cellParagraph(tableAt(m), 0));
    });
  }

  it("is kept through a table inside the cell of another", async () => {
    const inner = tableOf([MARKED, p("Inner plain")]);
    const { model, pkg } = await loadDocx(
      tableOf([p("Outer") + inner + p("After"), p("Other")], ROW_MARK) +
        p("Last")
    );
    // The cell's paragraphs, in order: "Outer", then the inner table's.
    const next = updateTableCellParagraphTextRecursive(
      model,
      0,
      0,
      0,
      1,
      "Cell beta"
    );
    const outer = tableAt(next);
    const nested = outer.rows[0]!.cells[0]!.nodes[1];
    if (nested?.type !== "table") throw new Error("expected a table");
    expect(nested.sourceXml).toContain(EDITED);
    expect(outer.sourceXml).toContain(EDITED);
    expect(outer.sourceXml).toContain(ROW_MARK);
    const body = await savedBody(next, pkg);
    expect(body).toContain(EDITED);
    expect(body).toContain(ROW_MARK);
    expect(body).not.toContain("Cell alpha");
  });

  it("gives up the table's markup, not the paragraph's, when two paragraphs read the same", async () => {
    const { model, pkg } = await loadDocx(
      tableOf([tabbed("Same"), tabbed("Same")]) + p("Last")
    );
    const next = updateTableCellParagraphText(model, 0, 0, 1, 0, "Other\tx");
    const table = tableAt(next);
    // Which of the two the table's markup means cannot be told.
    expect(table.sourceXml).toBeUndefined();
    expect(cellParagraph(table, 1).sourceXml).toBe(
      "<w:p><w:r><w:t>Other</w:t><w:tab/><w:t>x</w:t></w:r></w:p>"
    );
    const later = await reopen(next, pkg);
    expect(textOf(cellParagraph(tableAt(later.model), 0))).toBe("Same\tx");
    expect(textOf(cellParagraph(tableAt(later.model), 1))).toBe("Other\tx");
  });

  it("works with a patch the table holds for another paragraph, and for this one", async () => {
    const twoRuns = `<w:p><w:r><w:t xml:space="preserve">Plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>cell</w:t></w:r></w:p>`;
    const { model, pkg } = await loadDocx(
      tableOf([MARKED, twoRuns], ROW_MARK) + p("Last")
    );
    // The second cell is patched when the file is saved.
    const patched = updateTableCellParagraphText(model, 0, 0, 1, 0, "Plain sell");
    expect(tableAt(patched).sourceTextPatches).toHaveLength(1);

    const both = updateTableCellParagraphText(patched, 0, 0, 0, 0, "Cell beta");
    expect(tableAt(both).sourceTextPatches).toHaveLength(1);
    expect(tableAt(both).sourceXml).toContain(EDITED);
    let body = await savedBody(both, pkg);
    expect(body).toContain(EDITED);
    expect(body).toContain("<w:t>sell</w:t>");
    expect(body).toContain(ROW_MARK);

    // Taking the patched paragraph's second run out cannot be patched: the
    // text it had is written into its markup, and the table's with it.
    const after = `<w:p><w:r><w:t xml:space="preserve">Plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr></w:r></w:p>`;
    const less = updateTableCellParagraphText(both, 0, 0, 1, 0, "Plain ");
    expect(cellParagraph(tableAt(less), 1).sourceXml).toBe(after);
    expect(tableAt(less).sourceTextPatches).toBeUndefined();
    expect(tableAt(less).sourceXml).toBe(
      tableAt(model).sourceXml!.replace(MARKED, EDITED).replace(twoRuns, after)
    );
    body = await savedBody(less, pkg);
    expect(body).toContain(after);
    expect(body).toContain(EDITED);
    expect(body).toContain(ROW_MARK);
    await expectSavedAsHeld(less, pkg, (m) => cellParagraph(tableAt(m), 1));
  });
});

describe("many edits, one after another", () => {
  // The same numbers every run.
  function random(seed: number): () => number {
    let state = seed;
    return () => {
      state = (state + 0x6d2b79f5) | 0;
      let t = Math.imul(state ^ (state >>> 15), 1 | state);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }
  const TYPED = ["a", "B", " ", "  ", "\t", "\n", "&", "<x>", "é", "\u{1F600}", "end. "];

  const DOCUMENTS: Array<[string, string, DocxParts?]> = [
    [
      "a heading with a bookmark and two formats",
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t xml:space="preserve">Payment </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>terms</w:t></w:r><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="tail"/><w:r><w:t xml:space="preserve"> and dates</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>`,
    ],
    [
      "a commented paragraph with a tab and a link",
      `<w:p><w:r><w:t>Item</w:t><w:tab/><w:t xml:space="preserve">due </w:t></w:r><w:commentRangeStart w:id="0"/><w:hyperlink w:anchor="t"><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>on notice</w:t></w:r></w:hyperlink><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>.</w:t></w:r></w:p>`,
      COMMENTS,
    ],
    [
      "a styled heading with a link, in a file with a styles part",
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t xml:space="preserve">Notices </w:t></w:r><w:r><w:t>and</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> terms: </w:t></w:r><w:hyperlink w:anchor="t"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>see here</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="1"/></w:p>`,
      STYLES,
    ],
    [
      "the last paragraph of a section, with a page break",
      `<w:p><w:pPr>${PORTRAIT}</w:pPr><w:permStart w:id="9" w:edGrp="everyone"/><w:r><w:t>Before</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>after it</w:t></w:r><w:permEnd w:id="9"/></w:p>`,
    ],
    [
      "a paragraph with a page number and a footnote",
      `<w:p><w:pPr><w:bidi/></w:pPr>${run("On this page, numbered ")}${field("PAGE", run("1"))}<w:bookmarkStart w:id="1" w:name="tail"/>${run(", we note")}${NOTE}${run(" the terms.", "<w:i/>")}<w:bookmarkEnd w:id="1"/></w:p>`,
      FOOTNOTES,
    ],
  ];

  for (const [name, paragraph, extra] of DOCUMENTS) {
    it(`leave ${name} saved as it is held`, async () => {
      const loaded = await loadDocx(paragraph + p("Last"), {
        ...extra,
        sectionProperties: LANDSCAPE,
      });
      const next = random(name.length);
      let model = loaded.model;
      let kept = 0;
      let rebuilt = 0;
      for (let step = 0; step < 36; step += 1) {
        const held = paragraphAt(model);
        const text = textOf(held);
        // Mostly a caret or a short selection; now and then a long one.
        const start = Math.floor(next() * (text.length + 1));
        const reach = next() < 0.5 ? 0 : next() < 0.8 ? 3 : text.length;
        const end = Math.min(text.length, start + Math.floor(next() * (reach + 1)));
        const typed =
          next() < 0.25 ? "" : TYPED[Math.floor(next() * TYPED.length)]!;
        if (start === end && typed === "") continue;
        // Never half of a two-unit character, which no editor selects.
        const whole = (at: number): boolean =>
          !(text.charCodeAt(at) >= 0xdc00 && text.charCodeAt(at) <= 0xdfff);
        if (!whole(start) || !whole(end)) continue;

        const wanted = text.slice(0, start) + typed + text.slice(end);
        const edited = updateParagraphText(
          model,
          0,
          wanted,
          next() < 0.8 ? { insertedStyle: styleAt(held, start) } : undefined
        );
        expect(textOf(paragraphAt(edited))).toBe(wanted);
        if (paragraphAt(edited).sourceXml === undefined) {
          // Written afresh, as before this change. Go on from the paragraph
          // as it was.
          rebuilt += 1;
          continue;
        }
        kept += 1;
        model = edited;
        if (step % 3 === 0) {
          await expectSavedAsHeld(model, loaded.pkg);
        }
      }
      await expectSavedAsHeld(model, loaded.pkg);
      // Nearly every keystroke stays inside the markup.
      expect(kept).toBeGreaterThan(rebuilt * 4);
    });
  }
});
