import { describe, expect, it } from "vitest";
import {
  createDocxAgent, createDocxSession, indexDocxBlocks, openDocxAgentDocument, paragraphText,
} from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, table } from "./agent-fixtures";

const first = "body/0/row/0/cell/0/0";
const second = "body/0/row/0/cell/0/1";

async function setup(body: string) {
  const { pkg } = await loadDocx(body);
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const agent = createDocxAgent(store, { trackChanges: true });
  const edit = (ops: unknown[]) => agent.callTool("docx_edit", { ops });
  const xml = async () => (await parseDocx(await store.getDocxBytes())).parts.get("word/document.xml")!.content;
  return { store, edit, xml };
}

describe("tracked blocks inside table cells", () => {
  it("keeps the original identities after deleting the leading paragraph and inserting another", async () => {
    const { store, edit, xml } = await setup(table([[p("Remove") + p("Keep"), "Other"]]));
    const original = indexDocxBlocks(store.getModel()).entries.map(e => e.id);
    const result = await edit([
      { op: "deleteBlock", block: first },
      { op: "insertParagraphs", before: second, paragraphs: [{ text: "New" }] },
      { op: "setTableCellStyle", block: "body/0", range: "r1c1", table: { verticalAlign: "bottom" } },
    ]);
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    expect(result.structuredContent?.refused).toEqual([]);
    const saved = await xml();
    expect(saved).toContain("<w:tcPrChange ");
    expect(saved).toMatch(/<w:delText[^>]*>Remove/);
    expect(saved).toMatch(/<w:ins [^>]+><w:r><w:t[^>]*>New/);
    expect(saved).not.toMatch(/<w:cell(?:Ins|Del)\b|<w:trPr>\s*<w:(?:ins|del)\b/);
    const ids = indexDocxBlocks(store.getModel()).entries.map(e => e.id);
    expect(ids).toContain(original[2]);
    expect(new Set(ids).size).toBe(ids.length);
    const followup = await edit([{ op: "replaceText", block: second, find: "Keep", replace: "Retained" }]);
    expect(followup.isError, followup.content[0]!.text).toBeFalsy();
    expect(await xml()).toContain("Retained");
  });

  it("tracks rows inside an existing nested table and preserves neighboring paragraphs", async () => {
    const inner = table([["Inner"]]);
    const { store, edit, xml } = await setup(table([[p("Left") + inner + p("Right"), "Outside"]]));
    const nested = indexDocxBlocks(store.getModel()).entries.find(e => e.depth > 0 && e.node.type === "table")!;
    const result = await edit([{ op: "editTable", block: nested.id, action: "insertRow", index: 2, values: ["Added"] }]);
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    const saved = await xml();
    expect(saved.match(/<w:trPr><w:ins /g)).toHaveLength(1);
    expect(saved.indexOf("<w:trPr><w:ins ")).toBeGreaterThan(saved.lastIndexOf("<w:tbl>"));
    expect(saved).toContain(p("Outside"));
    const reloaded = await openDocxAgentDocument(await store.getDocxBytes());
    const innerNode = indexDocxBlocks(reloaded.getModel()).entries.find(e => e.depth > 0 && e.node.type === "table")!;
    expect(innerNode.node.type === "table" && innerNode.node.rows).toHaveLength(2);
  });

  it("marks only the newly inserted nested table", async () => {
    const { edit, xml } = await setup(table([["Tail"]]));
    const result = await edit([{ op: "insertTable", before: first, rows: [["Child"]] }]);
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    const saved = await xml();
    expect(saved.match(/<w:trPr><w:ins /g)).toHaveLength(1);
    expect(saved).toContain(p("Tail"));
    expect(saved.match(/<w:tbl>/g)).toHaveLength(2);
  });

  it("keeps the trailing paragraph addressable after a nested table deletion", async () => {
    const { store, edit, xml } = await setup(table([[p("Top") + table([["Child"]]) + p("Tail")]]));
    const index = indexDocxBlocks(store.getModel());
    const nested = index.entries.find(e => e.depth > 0 && e.node.type === "table")!;
    const tail = index.entries.find(e => e.node.type === "paragraph" && paragraphText(e.node) === "Tail")!;
    const result = await edit([{ op: "deleteBlock", block: nested.id }]);
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    const saved = await xml();
    expect(saved.match(/<w:trPr><w:del /g)).toHaveLength(1);
    const current = indexDocxBlocks(store.getModel()).byId.get(tail.id)?.node;
    expect(current?.type === "paragraph" && paragraphText(current)).toBe("Tail");
  });

  it("applies structural edits untracked without dropping interleaved range markup", async () => {
    const marker = '<w:bookmarkStart w:id="20" w:name="target"/>';
    const body = table([["A", "B"]]).replace("</w:tc>", "</w:tc>" + marker)
      .replace("</w:tr>", '<w:bookmarkEnd w:id="20"/></w:tr>');
    const { store, edit, xml } = await setup(body);
    const before = store.getModel();
    const result = await edit([{ op: "insertParagraphs", after: first, paragraphs: [{ text: "New" }] }]);
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent?.results).toMatchObject([{ untracked: true }]);
    const saved = await xml();
    expect(saved).toContain(marker);
    expect(saved).toContain("New");
    expect(saved).not.toContain("<w:ins ");
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(before);
  });

  it("tracks paragraph insertion at an offset in a cell", async () => {
    const { store, xml } = await setup(table([["FirstLast"]]));
    const session = createDocxSession(store, { trackChanges: true });
    const result = session.apply([{
      op: "insertAtOffset", block: first, expectedText: "FirstLast", offset: 5,
      paragraphs: [{ text: "Middle" }],
    }]);
    expect(result.ok).toBe(true);
    const saved = await xml();
    expect(saved).not.toMatch(/<w:(?:cellIns|cellDel|trPr)\b/);
    expect(saved).toContain("<w:ins ");
    const reopened = await openDocxAgentDocument(await store.getDocxBytes());
    expect(indexDocxBlocks(reopened.getModel()).entries.flatMap(({ node }) =>
      node.type === "paragraph" ? [paragraphText(node)] : [])).toEqual(["First", "Middle", "Last"]);
  });

  it("does not reinterpret the replacement of every cell block as a row revision", async () => {
    const { store, xml } = await setup(table([["Old"]]));
    const session = createDocxSession(store, { trackChanges: true });
    const before = store.getModel();
    const result = session.apply([
      { op: "insertParagraphs", after: first, paragraphs: [{ text: "New" }] },
      { op: "deleteBlock", block: first },
    ]);
    expect(result).toMatchObject({ ok: true, results: [{ untracked: true }, { untracked: true }], refused: [] });
    const saved = await xml();
    expect(saved).toContain("New");
    expect(saved).not.toContain("Old");
    expect(saved).not.toMatch(/<w:(?:ins|del|cellIns|cellDel)\b/);
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(before);
  });
});
