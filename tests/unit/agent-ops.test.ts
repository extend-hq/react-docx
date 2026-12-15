import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  paragraphText,
  pinDocxOps,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { updateParagraphText } from "@extend-ai/react-docx-editor-ops";
import {
  LANDSCAPE,
  PORTRAIT,
  bodyTexts,
  idAt,
  loadDocx,
  p,
  savedBody,
  tabbed,
} from "./agent-fixtures";

const STYLES = {
  parts: {
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style></w:styles>`,
  },
  relationships: [["rId1", "styles", "styles.xml"]] as Array<
    [string, string, string]
  >,
  contentTypes: [["word/styles.xml", "styles"]] as Array<[string, string]>,
};

const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLook w:val="04A0" w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:fill="DDDDDD"/></w:tcPr>${p("Name")}</w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>`;

function failure(result: ReturnType<typeof applyDocxOps>) {
  if (result.ok) {
    throw new Error("expected the edits to be refused");
  }
  return result.error;
}

function success(result: ReturnType<typeof applyDocxOps>) {
  if (!result.ok) {
    throw new Error(`expected the edits to apply: ${result.error.message}`);
  }
  return result;
}

describe("applyDocxOps", () => {
  it("replaces quoted text and keeps the rest of the file as it was", async () => {
    const { model, pkg } = await loadDocx(
      p("Title", '<w:pStyle w:val="Heading1"/>') +
        p("The fee is 100 dollars.", '<w:keepNext/><w:jc w:val="center"/>') +
        p("Untouched.")
    );
    const before = await savedBody(model, pkg);

    const result = success(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/1", find: "100", replace: "250" },
      ])
    );

    expect(bodyTexts(result.model)).toEqual([
      "Title",
      "The fee is 250 dollars.",
      "Untouched.",
    ]);
    expect(result.touched).toEqual([idAt(model, 1)]);
    // Patched into the original markup, so nothing else in the file moved.
    expect(result.rewritten).toEqual([]);
    expect(await savedBody(result.model, pkg)).toBe(
      before.replace("100 dollars", "250 dollars")
    );
  });

  it("returns a new document and leaves the one it was given alone", async () => {
    const { model } = await loadDocx(p("One") + p("Two"));
    const result = success(
      applyDocxOps(model, [{ op: "setText", block: "body/0", text: "Uno" }])
    );

    expect(bodyTexts(model)).toEqual(["One", "Two"]);
    expect(result.model).not.toBe(model);
    // Blocks the edit did not touch are the same objects, so caches keyed on
    // them stay valid.
    expect(result.model.nodes[1]).toBe(model.nodes[1]);
  });

  it("accepts a block's full id as well as its short one", async () => {
    const { model } = await loadDocx(p("One"));
    const full = idAt(model, 0);
    expect(full).not.toBe("body/0");
    expect(full.endsWith("/body/0")).toBe(true);

    const result = success(
      applyDocxOps(model, [{ op: "setText", block: full, text: "Uno" }])
    );
    expect(bodyTexts(result.model)).toEqual(["Uno"]);
  });

  it("names the blocks the structured extraction names", async () => {
    const { extractDocumentBlocks, flattenDocumentBlocks } = await import(
      "@extend-ai/react-docx-doc-model"
    );
    const { model } = await loadDocx(p("One") + TABLE);
    const extracted = flattenDocumentBlocks(
      (await extractDocumentBlocks(model)).blocks
    ).map((block) => block.id);

    expect(extracted).toContain(idAt(model, 0));
    expect(extracted).toContain(idAt(model, 1));
  });

  it("says what the block holds when the quoted text is not there", async () => {
    const { model } = await loadDocx(p("The fee is 100 dollars."));
    const error = failure(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "200", replace: "250" },
      ])
    );

    expect(error.code).toBe("text_not_found");
    expect(error.index).toBe(0);
    expect(error.message).toContain('"The fee is 100 dollars."');
  });

  it("asks for a longer quote when the text repeats, and takes an occurrence", async () => {
    const { model } = await loadDocx(p("one two one two one"));
    const error = failure(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "one", replace: "1" },
      ])
    );
    expect(error.code).toBe("text_ambiguous");
    expect(error.message).toContain("3 times");

    const second = success(
      applyDocxOps(model, [
        {
          op: "replaceText",
          block: "body/0",
          find: "one",
          replace: "1",
          occurrence: 2,
        },
      ])
    );
    expect(bodyTexts(second.model)).toEqual(["one two 1 two one"]);

    const missing = failure(
      applyDocxOps(model, [
        {
          op: "replaceText",
          block: "body/0",
          find: "one",
          replace: "1",
          occurrence: 4,
        },
      ])
    );
    expect(missing.code).toBe("text_not_found");
  });

  it("matches a quote typed with plain quotes and spaces", async () => {
    const { model } = await loadDocx(
      p("The “Supplier” shall pay 100 dollars.")
    );
    const result = success(
      applyDocxOps(model, [
        {
          op: "replaceText",
          block: "body/0",
          find: '"Supplier" shall pay 100',
          replace: "“Vendor” shall pay 250",
        },
      ])
    );
    expect(bodyTexts(result.model)).toEqual([
      "The “Vendor” shall pay 250 dollars.",
    ]);
  });

  it("prefers an exact match over a loose one", async () => {
    const { model } = await loadDocx(p("it's and it’s"));
    const result = success(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "it's", replace: "it is" },
      ])
    );
    expect(bodyTexts(result.model)).toEqual(["it is and it’s"]);
  });

  it("fills an empty paragraph and an empty table cell", async () => {
    const { model, pkg } = await loadDocx("<w:p/>" + TABLE);
    const emptyCell = model.nodes[1]!;
    if (emptyCell.type !== "table") throw new Error("expected a table");
    const cellParagraph = emptyCell.rows[0]!.cells[1]!.nodes[0]!.blockId!;

    const result = success(
      applyDocxOps(model, [
        { op: "setText", block: "body/0", text: "Introduction" },
        { op: "setText", block: cellParagraph, text: "Ada" },
      ])
    );
    const body = await savedBody(result.model, pkg);
    expect(body).toContain("Introduction");
    expect(body).toContain("Ada");
    // The table's own settings survive an edit to one of its cells.
    expect(body).toContain('<w:shd w:val="clear"');
    expect(body).toContain('<w:tblW w:w="5000" w:type="pct"/>');
  });

  it("adds paragraphs after, before and at the end", async () => {
    const { model, pkg } = await loadDocx(p("A") + p("B"));
    const result = success(
      applyDocxOps(model, [
        {
          op: "insertParagraphs",
          after: "body/0",
          paragraphs: [{ text: "A1" }, { text: "A2" }],
        },
        { op: "insertParagraphs", before: "body/0", paragraphs: [{ text: "Start" }] },
        { op: "insertParagraphs", paragraphs: [{ text: "End" }] },
      ])
    );

    expect(bodyTexts(result.model)).toEqual(["Start", "A", "A1", "A2", "B", "End"]);
    expect(result.results[0]!.created).toHaveLength(2);
    expect(result.bodyEdits).toEqual([
      { index: 1, inserted: 2, removed: 0 },
      { index: 0, inserted: 1, removed: 0 },
      { index: 5, inserted: 1, removed: 0 },
    ]);
    const body = await savedBody(result.model, pkg);
    expect(body.indexOf("Start")).toBeLessThan(body.indexOf(">A<"));
    expect(body.indexOf("A2")).toBeLessThan(body.indexOf(">B<"));
    expect(body.indexOf(">B<")).toBeLessThan(body.indexOf("End"));
  });

  it("lets a later edit in the batch name a block an earlier one changed", async () => {
    const { model } = await loadDocx(p("A"));
    const result = success(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "A", replace: "AB" },
        { op: "replaceText", block: "body/0", find: "AB", replace: "ABC" },
      ])
    );
    expect(bodyTexts(result.model)).toEqual(["ABC"]);
  });

  it("gives a new paragraph the list and look of the one beside it", async () => {
    const { model, pkg } = await loadDocx(
      p("Clauses", '<w:pStyle w:val="Heading1"/>') +
        p(
          "First clause",
          '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/>'
        ),
      STYLES
    );
    const result = success(
      applyDocxOps(model, [
        {
          op: "insertParagraphs",
          after: "body/1",
          paragraphs: [{ text: "Second clause" }],
        },
        {
          op: "insertParagraphs",
          after: "body/0",
          paragraphs: [{ text: "Not a heading" }],
        },
      ])
    );
    const body = await savedBody(result.model, pkg);
    const second = body.slice(body.lastIndexOf("<w:p>", body.indexOf("Second clause")));
    expect(second).toContain('<w:numId w:val="1"/>');
    expect(second).toContain('<w:ind w:left="720" w:hanging="360"/>');

    const afterHeading = result.model.nodes[1]!;
    expect(afterHeading.type === "paragraph" && afterHeading.style?.headingLevel).toBeFalsy();
  });

  it("previews inherited heading typography and spacing while keeping direct formatting", async () => {
    const styles = STYLES.parts["word/styles.xml"]
      .replace("<w:style ", '<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style ')
      .replace('<w:outlineLvl w:val="0"/>', '<w:keepNext/><w:spacing w:before="200" w:after="0"/><w:outlineLvl w:val="0"/>');
    const { model, pkg } = await loadDocx(
      p("") + '<w:p><w:pPr><w:spacing w:after="80"/></w:pPr><w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>Custom</w:t></w:r></w:p>',
      { ...STYLES, parts: { "word/styles.xml": styles } }
    );
    const { model: edited } = success(applyDocxOps(model, [
      { op: "setText", block: "body/0", text: "Report" },
      { op: "setParagraphStyle", block: "body/0", heading: 1, align: "center" },
      { op: "setParagraphStyle", block: "body/1", heading: 1 },
      { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "Introduction" }, { text: "Scope", heading: 1 }] },
      { op: "replaceText", block: "body/0", find: "Report", replace: "Final report" },
    ]));
    for (const node of [edited.nodes[0], edited.nodes[2]]) {
      expect(node).toMatchObject({
        style: { headingLevel: 1, keepNext: true, spacing: { beforeTwips: 200, afterTwips: 0, lineTwips: 264 } },
        children: [{ style: { bold: true, fontSizePt: 16 } }],
      });
    }
    expect(edited.nodes[1]).toMatchObject({ style: { spacing: { afterTwips: 140, lineTwips: 264 } } });
    expect(edited.nodes[3]).toMatchObject({
      style: { spacing: { afterTwips: 80 } }, children: [{ style: { fontSizePt: 22 } }],
    });
    const body = await savedBody(edited, pkg);
    expect(body).toContain("Final report");
    expect(body).toContain('<w:sz w:val="44"/>');
  });

  it("adds a heading in the document's own heading style", async () => {
    const { model, pkg } = await loadDocx(p("Body text"), STYLES);
    const result = success(
      applyDocxOps(model, [
        {
          op: "insertParagraphs",
          before: "body/0",
          paragraphs: [{ text: "Scope", heading: 2 }],
        },
      ])
    );
    expect(await savedBody(result.model, pkg)).toMatch(
      /<w:pStyle w:val="Heading2"\/>[\s\S]*Scope/
    );
  });

  it("deletes a block and refuses to empty the document", async () => {
    const { model } = await loadDocx(p("A") + TABLE + p("C"));
    const result = success(
      applyDocxOps(model, [
        { op: "deleteBlock", block: "body/1" },
        { op: "deleteBlock", block: "body/0" },
      ])
    );
    expect(bodyTexts(result.model)).toEqual(["C"]);
    expect(result.results[0]!.removed).toEqual([idAt(model, 1)]);

    const error = failure(
      applyDocxOps(result.model, [{ op: "deleteBlock", block: "body/2" }])
    );
    expect(error.code).toBe("unsupported_target");
    expect(error.message).toContain("empty string");
  });

  it("keeps each section's start in step with added and removed blocks", async () => {
    const { model, pkg } = await loadDocx(
      p("S1 first") +
        p("S1 last", PORTRAIT) +
        p("S2 first") +
        p("S2 last"),
      { sectionProperties: LANDSCAPE }
    );
    expect(model.metadata.sections?.map((s) => s.startNodeIndex)).toEqual([0, 2]);

    const added = success(
      applyDocxOps(model, [
        { op: "insertParagraphs", before: "body/1", paragraphs: [{ text: "S1 middle" }] },
        // Placed after the paragraph that closes section 1, so it opens section 2.
        { op: "insertParagraphs", after: "body/1", paragraphs: [{ text: "S2 new first" }] },
      ])
    );
    expect(bodyTexts(added.model)).toEqual([
      "S1 first",
      "S1 middle",
      "S1 last",
      "S2 new first",
      "S2 first",
      "S2 last",
    ]);
    expect(added.model.metadata.sections?.map((s) => s.startNodeIndex)).toEqual([0, 3]);
    const body = await savedBody(added.model, pkg);
    expect(body.indexOf("S1 middle")).toBeLessThan(body.indexOf('w:h="15840"'));
    expect(body.indexOf("S2 new first")).toBeGreaterThan(body.indexOf('w:h="15840"'));

    const removed = success(
      applyDocxOps(model, [{ op: "deleteBlock", block: "body/0" }])
    );
    expect(removed.model.metadata.sections?.map((s) => s.startNodeIndex)).toEqual([0, 1]);
  });

  it("refuses to delete the paragraph that ends a section", async () => {
    const { model } = await loadDocx(
      p("S1 first") + p("S1 last", PORTRAIT) + p("S2 first") + p("S2 last"),
      { sectionProperties: LANDSCAPE }
    );
    const error = failure(
      applyDocxOps(model, [{ op: "deleteBlock", block: "body/1" }])
    );
    expect(error.code).toBe("protected_content");
    expect(error.protected).toEqual(["sectionBreak"]);
  });

  it("turns a paragraph into a heading and back, and aligns it", async () => {
    const { model, pkg } = await loadDocx(p("Scope") + p("Body"), STYLES);
    const styled = success(
      applyDocxOps(model, [
        { op: "setParagraphStyle", block: "body/0", heading: 2, align: "center" },
      ])
    );
    const body = await savedBody(styled.model, pkg);
    const heading = body.slice(0, body.indexOf("</w:p>"));
    expect(heading).toContain('<w:pStyle w:val="Heading2"/>');
    expect(heading).toContain('<w:jc w:val="center"/>');
    expect(styled.rewritten).toEqual([]);

    const back = success(
      applyDocxOps(styled.model, [
        { op: "setParagraphStyle", block: "body/0", heading: null },
      ])
    );
    const plain = back.model.nodes[0]!;
    expect(plain.type === "paragraph" && plain.style?.headingLevel).toBeUndefined();
    expect(plain.type === "paragraph" && plain.style?.styleId).toBe("Normal");

    const same = success(
      applyDocxOps(back.model, [
        { op: "setParagraphStyle", block: "body/0", heading: null, align: "center" },
      ])
    );
    expect(same.model).toBe(back.model);
    expect(same.touched).toEqual([]);
  });

  it("applies all of a batch or none of it", async () => {
    const { model } = await loadDocx(p("A") + p("B"));
    const error = failure(
      applyDocxOps(model, [
        { op: "setText", block: "body/0", text: "changed" },
        { op: "replaceText", block: "body/1", find: "missing", replace: "x" },
      ])
    );
    expect(error.index).toBe(1);
    expect(bodyTexts(model)).toEqual(["A", "B"]);
  });

  it("can instead leave a refused edit out and make the others", async () => {
    const { model } = await loadDocx(p("A") + p("B") + p("C"));
    const ops = [
      { op: "setText", block: "body/0", text: "first" },
      { op: "replaceText", block: "body/1", find: "missing", replace: "x" },
      { op: "bold", block: "body/1" },
      // Builds on the first edit, across the two that were refused.
      { op: "replaceText", block: "body/0", find: "first", replace: "first, again" },
      { op: "deleteBlock", block: "body/2" },
    ];

    const result = success(applyDocxOps(model, ops, { onRefusal: "skip" }));

    expect(bodyTexts(result.model)).toEqual(["first, again", "B"]);
    expect(result.results.map((made) => [made.index, made.op])).toEqual([
      [0, "setText"],
      [3, "replaceText"],
      [4, "deleteBlock"],
    ]);
    expect(result.refused.map((error) => [error.index, error.code])).toEqual([
      [1, "text_not_found"],
      [2, "invalid_op"],
    ]);
    expect(result.touched).toEqual([idAt(model, 0), idAt(model, 2)]);
    expect(bodyTexts(model)).toEqual(["A", "B", "C"]);

    // With every edit refused the document comes back as it was given.
    const none = success(
      applyDocxOps(model, [ops[1], ops[2]], { onRefusal: "skip" })
    );
    expect(none.model).toBe(model);
    expect(none.results).toEqual([]);
    expect(none.refused).toHaveLength(2);
    // The default is unchanged: all or nothing.
    expect(success(applyDocxOps(model, [ops[0]])).refused).toEqual([]);
  });

  it("distinguishes cell paragraphs from the table and keeps a final paragraph", async () => {
    const { model } = await loadDocx(TABLE + p("After"));
    const table = model.nodes[0]!;
    if (table.type !== "table") throw new Error("expected a table");
    const cell = table.rows[0]!.cells[0]!.nodes[0]!.blockId!;

    const inserted = success(applyDocxOps(model, [
      { op: "insertParagraphs", after: cell, paragraphs: [{ text: "x" }] },
    ]));
    expect(inserted.model.nodes).toHaveLength(2);
    expect(inserted.bodyEdits).toEqual([]);
    const error = failure(applyDocxOps(model, [{ op: "deleteBlock", block: cell }]));
    expect(error.code).toBe("unsupported_target");
    expect(error.message).toContain("inside a table");
    const wholeTable = failure(
      applyDocxOps(model, [{ op: "setText", block: "body/0", text: "x" }])
    );
    expect(wholeTable.code).toBe("unsupported_target");
    expect(wholeTable.message).toContain("is a table");
  });

  it("checks edits that come straight from a model", async () => {
    const { model } = await loadDocx(p("A"));
    const cases: Array<[unknown, string]> = [
      ["replaceText", "object"],
      [{ op: "rewrite", block: "body/0" }, "Unknown op"],
      [{ op: "setText", block: "body/0" }, '"text" must be a string'],
      [{ op: "setText", block: 3, text: "x" }, "block id"],
      [{ op: "replaceText", block: "body/0", find: "", replace: "x" }, "setText"],
      [{ op: "setText", block: "body/0", text: "bad\u0001" }, "control characters"],
      [{ op: "insertParagraphs", paragraphs: [] }, "at least one"],
      [
        { op: "insertParagraphs", after: "body/0", before: "body/0", paragraphs: [{ text: "x" }] },
        "not both",
      ],
      [{ op: "setParagraphStyle", block: "body/0" }, '"heading", "align"'],
      [{ op: "setParagraphStyle", block: "body/0", heading: 12 }, "1 to 9"],
      [{ op: "setParagraphStyle", block: "body/0", align: "middle" }, "one of"],
    ];
    for (const [op, expected] of cases) {
      const error = failure(applyDocxOps(model, [op]));
      expect(error.code).toBe("invalid_op");
      expect(error.message).toContain(expected);
    }
    const missing = failure(
      applyDocxOps(model, [{ op: "setText", block: "body/9", text: "x" }])
    );
    expect(missing.code).toBe("block_not_found");
  });

  it("turns Windows line ends into line breaks inside the paragraph", async () => {
    const { model, pkg } = await loadDocx(p("A"));
    const result = success(
      applyDocxOps(model, [
        { op: "setText", block: "body/0", text: "line one\r\nline two" },
      ])
    );
    expect(bodyTexts(result.model)).toEqual(["line one\nline two"]);
    expect(await savedBody(result.model, pkg)).toContain(
      "<w:t>line one</w:t><w:br/><w:t>line two</w:t>"
    );
    expect(result.model.nodes).toHaveLength(1);
  });

  it("uses pinned ids when a recorded batch is replayed", async () => {
    const { model } = await loadDocx(p("A"));
    const ops = [
      {
        op: "insertParagraphs",
        after: "body/0",
        paragraphs: [{ text: "B" }],
        ids: ["replayed-1"],
      },
      { op: "replaceText", block: "replayed-1", find: "B", replace: "BB" },
    ];
    const result = success(applyDocxOps(model, ops));
    expect(bodyTexts(result.model)).toEqual(["A", "BB"]);
    expect(idAt(result.model, 1)).toBe("replayed-1");

    const clash = failure(applyDocxOps(result.model, ops));
    expect(clash.code).toBe("invalid_op");
    expect(clash.message).toContain("already names a block");
  });

  it("records a batch so that replaying it rebuilds the same document", async () => {
    const { model } = await loadDocx(p("A") + p("C"));
    const first = [
      { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "B" }, { text: "B2" }] },
      { op: "replaceText", block: "body/9", find: "nothing", replace: "x" },
      { op: "setText", block: "body/1", text: "C!" },
    ];
    const made = success(applyDocxOps(model, first, { onRefusal: "skip" }));
    const [b, b2] = [idAt(made.model, 1), idAt(made.model, 2)];
    // A second request names a block the first one created.
    const second = [{ op: "deleteBlock", block: b2 }, { op: "setText", block: b, text: "B!" }];
    const after = success(applyDocxOps(made.model, second));

    // Only the edits that were made are kept, with the new ids written in.
    const log = [
      pinDocxOps(first, made.results),
      pinDocxOps(second, after.results),
    ];
    expect(log[0]).toEqual([
      { ...first[0], ids: [b, b2] },
      first[2],
    ]);

    // A fresh start from the same file, as a server with no memory would.
    let rebuilt = (await loadDocx(p("A") + p("C"))).model;
    for (const batch of log) {
      rebuilt = success(applyDocxOps(rebuilt, batch)).model;
    }
    expect(bodyTexts(rebuilt)).toEqual(["A", "B!", "C!"]);
    expect(bodyTexts(rebuilt)).toEqual(bodyTexts(after.model));
    expect(idAt(rebuilt, 1)).toBe(b);
  });
});

describe("paragraphText", () => {
  it("agrees with the edit functions about what a paragraph's text is", () => {
    // If the two disagreed, offsets worked out here would land in the wrong
    // place there. Writing a paragraph's own text back must change nothing.
    const model: DocModel = {
      nodes: [
        {
          type: "paragraph",
          blockId: "p0",
          children: [
            { type: "text", text: "Agree: " },
            { type: "form-field", fieldType: "checkbox", checked: true },
            { type: "form-field", fieldType: "checkbox" },
            { type: "form-field", fieldType: "checkbox", checked: true, checkedSymbol: "Y" },
            {
              type: "form-field",
              fieldType: "dropdown",
              options: [{ displayText: "Red" }, { displayText: "Blue" }],
            },
            { type: "form-field", fieldType: "dropdown", value: "Blue" },
            { type: "form-field", fieldType: "text", value: "typed" },
            {
              type: "form-field",
              fieldType: "text",
              widget: { text: { defaultText: "default" } },
            },
            { type: "form-field", fieldType: "date", value: "2026-01-01" },
            { type: "image", src: "", width: 1, height: 1 } as never,
            { type: "text", text: " end" },
          ],
        },
      ],
      metadata: {
        sourceParts: 0,
        warnings: [],
        headerSections: [],
        footerSections: [],
        paragraphStyles: [],
      },
    };
    const paragraph = model.nodes[0]!;
    if (paragraph.type !== "paragraph") throw new Error("expected a paragraph");
    const text = paragraphText(paragraph);

    expect(text).toBe("Agree: ☒☐YRedBluetypeddefault2026-01-01 end");
    expect(updateParagraphText(model, 0, text).nodes[0]).toBe(paragraph);
  });
});

describe("ids for new blocks", () => {
  it("never repeat one the document already holds", async () => {
    const { model } = await loadDocx(p("One"));
    const add = (current: typeof model, text: string, ids?: string[]) => {
      const result = applyDocxOps(current, [
        { op: "insertParagraphs", paragraphs: [{ text }], ...(ids ? { ids } : {}) },
      ]);
      if (!result.ok) throw new Error(result.error.message);
      return result.model;
    };

    // A stored edit list is replayed with its ids pinned. Here one of them is
    // the very id this process would hand out next.
    const first = add(model, "a");
    const counted = Number(idAt(first, 1).slice(1));
    const replayed = add(first, "b", [`b${counted + 1}`]);
    const next = add(replayed, "c");

    const ids = next.nodes.map((node) => node.blockId);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids[2]).toBe(`b${counted + 1}`);

    // The same id pinned twice is refused.
    expect(
      applyDocxOps(model, [
        {
          op: "insertParagraphs",
          paragraphs: [{ text: "x" }, { text: "y" }],
          ids: ["dup", "dup"],
        },
      ]).ok
    ).toBe(false);
  });
});

describe("the look of a new paragraph", () => {
  const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
  /** Body text set in 10pt Arial by hand, as the text in many real files is. */
  const prose = (text: string) =>
    `<w:p><w:r><w:rPr>${ARIAL}<w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  /**
   * A section title made by hand, with no heading style: bold, kept with the
   * next line, maybe larger, maybe with a full stop that is not bold.
   */
  const madeHeading = (text: string, size = 28, stop = "") =>
    `<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:rPr>${ARIAL}<w:b/><w:sz w:val="${size}"/></w:rPr><w:t>${text}</w:t></w:r>${
      stop
        ? `<w:r><w:rPr>${ARIAL}<w:sz w:val="${size}"/></w:rPr><w:t>${stop}</w:t></w:r>`
        : ""
    }</w:p>`;
  const item = (text: string) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

  /** The saved markup of the body paragraph that holds this text. */
  function paragraphWith(body: string, text: string): string {
    const at = body.indexOf(text);
    expect(at).toBeGreaterThan(-1);
    const start = Math.max(
      body.lastIndexOf("<w:p>", at),
      body.lastIndexOf("<w:p ", at)
    );
    return body.slice(start, body.indexOf("</w:p>", at) + "</w:p>".length);
  }

  function expectProse(paragraph: string): void {
    expect(paragraph).toContain('w:ascii="Arial"');
    expect(paragraph).toContain('<w:sz w:val="20"/>');
    expect(paragraph).not.toContain("<w:b/>");
    expect(paragraph).not.toContain("<w:keepNext/>");
  }

  it("is the body text's next to a line set out as a heading", async () => {
    const { model, pkg } = await loadDocx(
      madeHeading("Scope") +
        prose("The work covers the east wing.") +
        prose("It ends in May.") +
        // Bold, the size of the text around it, with a full stop that is not.
        madeHeading("Payment terms", 20, ".") +
        prose("Invoices are due in 30 days.")
    );
    const result = success(
      applyDocxOps(model, [
        { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "Under the first." }] },
        { op: "insertParagraphs", before: "body/3", paragraphs: [{ text: "Before the second." }] },
        { op: "insertParagraphs", after: "body/3", paragraphs: [{ text: "Under the second." }] },
      ])
    );
    const body = await savedBody(result.model, pkg);
    for (const text of ["Under the first.", "Before the second.", "Under the second."]) {
      expectProse(paragraphWith(body, text));
    }
    expect(bodyTexts(result.model)).toEqual([
      "Scope",
      "Under the first.",
      "The work covers the east wing.",
      "It ends in May.",
      "Before the second.",
      "Payment terms.",
      "Under the second.",
      "Invoices are due in 30 days.",
    ]);
  });

  it("is still the one named, as after Enter, for body text next to such a line", async () => {
    const { model, pkg } = await loadDocx(
      prose("It ends in May.") + madeHeading("Payment terms")
    );
    const result = success(
      applyDocxOps(model, [
        { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "Added." }] },
      ])
    );
    expectProse(paragraphWith(await savedBody(result.model, pkg), "Added."));
  });

  it("is the list item's, short and bold as the items are", async () => {
    const { model, pkg } = await loadDocx(
      prose("Why it works:") + item("Fast") + item("Secure") + prose("That is all.")
    );
    const result = success(
      applyDocxOps(model, [
        { op: "insertParagraphs", after: "body/2", paragraphs: [{ text: "Cheap" }] },
      ])
    );
    const added = paragraphWith(await savedBody(result.model, pkg), "Cheap");
    expect(added).toContain('<w:numId w:val="1"/>');
    expect(added).toContain("<w:b/>");
  });

  it("is the body text's on either side of a heading", async () => {
    const { model, pkg } = await loadDocx(
      prose("Intro.") +
        p("Scope", '<w:pStyle w:val="Heading1"/>') +
        prose("Covers the wing."),
      STYLES
    );
    const result = success(
      applyDocxOps(model, [
        { op: "insertParagraphs", after: "body/1", paragraphs: [{ text: "Under it." }] },
        { op: "insertParagraphs", before: "body/1", paragraphs: [{ text: "Before it." }] },
      ])
    );
    const body = await savedBody(result.model, pkg);
    for (const text of ["Under it.", "Before it."]) {
      const added = paragraphWith(body, text);
      expectProse(added);
      expect(added).not.toContain("Heading1");
    }
  });

  it("starts from the style Enter switches to when there is no body text beside it", async () => {
    const styles = {
      ...STYLES,
      parts: {
        "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:rPr><w:sz w:val="52"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Lead"><w:name w:val="Lead"/><w:basedOn w:val="Normal"/><w:next w:val="BodyText"/><w:rPr><w:i/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/></w:style></w:styles>`,
      },
    };
    const { model, pkg } = await loadDocx(
      p("Annual report", '<w:pStyle w:val="Title"/>') +
        TABLE +
        p("In short", '<w:pStyle w:val="Lead"/>'),
      styles
    );
    const result = success(
      applyDocxOps(model, [
        // Next to a title, with a table on the other side.
        { op: "insertParagraphs", after: "body/0", paragraphs: [{ text: "After the title." }] },
        // At the end, after a paragraph whose style hands over to another.
        { op: "insertParagraphs", paragraphs: [{ text: "At the end." }] },
      ])
    );
    const body = await savedBody(result.model, pkg);
    const afterTitle = paragraphWith(body, "After the title.");
    expect(afterTitle).not.toContain("<w:pStyle");
    expect(afterTitle).not.toContain('<w:sz w:val="52"/>');
    const atEnd = paragraphWith(body, "At the end.");
    expect(atEnd).toContain('<w:pStyle w:val="BodyText"/>');
    expect(atEnd).not.toContain("<w:i/>");
  });

  it("is normal text after a line set out as a heading at the very end", async () => {
    const { model, pkg } = await loadDocx(
      prose("The work covers the east wing.") + madeHeading("Appendix")
    );
    const result = success(
      applyDocxOps(model, [{ op: "insertParagraphs", paragraphs: [{ text: "Added." }] }])
    );
    const added = paragraphWith(await savedBody(result.model, pkg), "Added.");
    expect(added).not.toContain("<w:b/>");
    expect(added).not.toContain('<w:sz w:val="28"/>');
    expect(added).not.toContain("<w:keepNext/>");
  });
});
