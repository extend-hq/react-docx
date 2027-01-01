import { describe, expect, it } from "vitest";

import { buildDocModel, type TableNode } from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  packageToArrayBuffer,
  parseDocx,
} from "@extend-ai/react-docx-ooxml-core";
import { serializeDocModel } from "@extend-ai/react-docx-serializer";
import type { DocxEditorController } from "../../packages/react-viewer/src/editor";
import { getDocxEditorStore } from "../../packages/react-viewer/src/index";
import { captureEditor } from "./editor-fixtures";

const cell = (text: string, properties = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const start = (text: string, span = ""): string => cell(text, `${span}<w:vMerge w:val="restart"/>`);
const next = (span = "", content = "<w:p/>"): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${span}<w:vMerge/></w:tcPr>${content}</w:tc>`;
const SPAN_2 = '<w:gridSpan w:val="2"/>';

const MERGED_THREE_ROWS = [
  [cell("Top"), cell("t")],
  [start("Merged"), cell("a")],
  [next(), cell("b")],
  [next(), cell("c")],
  [cell("End"), cell("e")],
];

async function openTable(rows: string[][], firstRowProperties = ""): Promise<{
  editor: DocxEditorController;
  table: () => TableNode;
  saved: () => Promise<string[]>;
}> {
  const body = rows
    .map((cells, index) => `<w:tr>${index === 0 ? firstRowProperties : ""}${cells.join("")}</w:tr>`)
    .join("");
  const pkg = await parseDocx(await packageToArrayBuffer(createMinimalDocxPackage(
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${body}</w:tbl><w:p/></w:body></w:document>`
  )));
  const editor = captureEditor(await buildDocModel(pkg));
  const model = () => getDocxEditorStore(editor).getModel();
  return {
    editor,
    table: () => model().nodes[0] as TableNode,
    /** One line per saved row: `[text` starts a merge and `|` continues it. */
    saved: async () => {
      const serialized = await serializeDocModel(model(), pkg);
      const xml = serialized.parts.get("word/document.xml")?.content ?? "";
      return [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gs)].map(([row]) =>
        [...row.matchAll(/<w:tc>.*?<\/w:tc>/gs)].map(([tc]) => {
          const text = [...tc.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((match) => match[1]).join("");
          const merge = tc.match(/<w:vMerge[^>]*>/)?.[0];
          return merge ? (merge.includes("restart") ? `[${text}` : `|${text}`) : text || "-";
        }).join(" ")
      );
    },
  };
}

describe("row edits in a table with vertically merged cells", () => {
  it.each([
    [1, "below", 2],
    [2, "above", 2],
    [2, "below", 3],
    [3, "above", 3],
  ] as const)("keeps the merge when a row is inserted inside it (row %i, %s)", async (row, direction, at) => {
    const { editor, table, saved } = await openTable(MERGED_THREE_ROWS);
    editor.insertTableRow(0, row, direction);
    const expected = ["Top t", "[Merged a", "| b", "| c", "End e"];
    expected.splice(at, 0, "| -");
    expect(await saved()).toEqual(expected);
    expect(table().rows[1].cells[0].style?.rowSpan).toBe(4);
  });

  it.each([
    [0, "below", 1],
    [1, "above", 1],
    [3, "below", 4],
    [4, "above", 4],
    [4, "below", 5],
  ] as const)("leaves the merge alone when a row is inserted beside it (row %i, %s)", async (row, direction, at) => {
    const { editor, saved } = await openTable(MERGED_THREE_ROWS);
    editor.insertTableRow(0, row, direction);
    const expected = ["Top t", "[Merged a", "| b", "| c", "End e"];
    expected.splice(at, 0, "- -");
    expect(await saved()).toEqual(expected);
  });

  it.each([
    [0, ["[Merged a", "| b", "| c", "End e"]],
    [1, ["Top t", "[Merged b", "| c", "End e"]],
    [2, ["Top t", "[Merged a", "| c", "End e"]],
    [3, ["Top t", "[Merged a", "| b", "End e"]],
    [4, ["Top t", "[Merged a", "| b", "| c"]],
  ])("keeps the merged cell and its text when row %i is deleted", async (row, expected) => {
    const { editor, saved } = await openTable(MERGED_THREE_ROWS);
    editor.deleteTableRow(0, row);
    expect(await saved()).toEqual(expected);
  });

  it.each([0, 1])("leaves a plain cell when one of two merged rows is deleted (row %i)", async (row) => {
    const { editor, table, saved } = await openTable([
      [start("Merged"), cell("a")],
      [next(), cell("b")],
    ]);
    editor.deleteTableRow(0, row);
    expect(await saved()).toEqual([row === 0 ? "Merged b" : "Merged a"]);
    expect(table().rows[0].cells[0].style?.rowSpan).toBeUndefined();
  });

  it.each([
    ["text", "<w:p><w:r><w:t>Kept</w:t></w:r></w:p>", 2, "MergedKept"],
    ["two paragraphs", "<w:p/><w:p><w:r><w:t>Kept</w:t></w:r></w:p>", 3, "MergedKept"],
    ["a page number", '<w:p><w:fldSimple w:instr=" PAGE "/></w:p>', 2, "Merged"],
    ["deleted text", '<w:p><w:del w:id="9" w:author="Ada"><w:r><w:delText>Old</w:delText></w:r></w:del></w:p>', 2, "Merged"],
    ["a footnote mark", '<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p>', 2, "Merged"],
    ["a bookmark", '<w:p><w:bookmarkStart w:id="5" w:name="Total"/><w:bookmarkEnd w:id="5"/></w:p>', 2, "Merged"],
    ["one empty paragraph", "<w:p/>", 1, "Merged"],
    ["an empty formatted run", "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:rPr><w:b/></w:rPr></w:r></w:p>", 1, "Merged"],
    ["no paragraph", "", 1, "Merged"],
  ])("moves the merged cell onto a cell that holds %s", async (_, content, paragraphs, text) => {
    const { editor, table, saved } = await openTable([
      [start("Merged"), cell("a")],
      [next("", content), cell("b")],
    ]);
    editor.deleteTableRow(0, 0);
    expect(await saved()).toEqual([`${text} b`]);
    expect(table().rows[0].cells[0].nodes).toHaveLength(paragraphs);
  });

  it.each([
    ["page number", '<w:fldSimple w:instr=" PAGE "/>', "fieldInstruction"],
    ["footnote mark", '<w:r><w:footnoteReference w:id="2"/></w:r>', "noteReference"],
  ])("keeps a %s in a merged cell that was edited before", async (_, content, kept) => {
    const { editor, table } = await openTable([
      [start("Merged"), cell("a")],
      [next("", `<w:p>${content}</w:p>`), cell("b")],
    ]);
    editor.splitParagraphAtSelection("", 0, 0, {
      kind: "table-cell", tableIndex: 0, rowIndex: 1, cellIndex: 0, paragraphIndex: 0,
    });
    editor.deleteTableRow(0, 0);
    expect(JSON.stringify(table().rows[0].cells[0].nodes)).toContain(kept);
  });

  it("matches merged cells by grid column", async () => {
    const rows = [
      [start("Wide", SPAN_2)],
      [next(SPAN_2), cell("b")],
      [cell("x"), cell("y"), cell("z")],
    ];
    const gridBefore = '<w:trPr><w:gridBefore w:val="1"/></w:trPr>';
    const shifted = [
      [start("Late"), cell("a")],
      [cell("b"), next(), cell("c")],
    ];
    const wide = await openTable([[...rows[0], cell("a")], rows[1], rows[2]]);
    wide.editor.insertTableRow(0, 0, "below");
    expect(await wide.saved()).toEqual(["[Wide a", "| -", "| b", "x y z"]);
    wide.editor.deleteTableRow(0, 0);
    expect(await wide.saved()).toEqual(["[Wide -", "| b", "x y z"]);

    const late = await openTable(shifted, gridBefore);
    late.editor.insertTableRow(0, 1, "above");
    expect(await late.saved()).toEqual(["[Late a", "- | -", "b | c"]);
    const lateDelete = await openTable(shifted, gridBefore);
    lateDelete.editor.deleteTableRow(0, 0);
    expect(await lateDelete.saved()).toEqual(["b Late c"]);
  });

  it("gives an inserted row a cell of its own when every column is merged", async () => {
    const { editor, table } = await openTable([[start("One"), start("Two")], [next(), next()]]);
    editor.insertTableRow(0, 0, "below");
    expect(table().rows[1].cells.some((entry) => entry.style?.vMergeContinuation)).toBe(false);
  });

  it("restores the merge on undo", async () => {
    const { editor, saved } = await openTable(MERGED_THREE_ROWS);
    const original = await saved();
    editor.deleteTableRow(0, 1);
    editor.undo();
    expect(await saved()).toEqual(original);
    editor.insertTableRow(0, 1, "below");
    editor.undo();
    expect(await saved()).toEqual(original);
  });
});
