import { expect, it } from "vitest";
import {
  applyDocxOps, indexDocxBlocks, paragraphText, pinDocxOps, shortDocxBlockId,
} from "@extend-ai/react-docx-agent";
import { createDocxAgent, openDocxAgentDocument } from "@extend-ai/react-docx/agent";
import { packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { LANDSCAPE, loadDocx, p, reopen, savedBody, table, W_NS } from "./agent-fixtures";

function apply(model: DocModel, ops: unknown[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  expect(result.bodyEdits).toEqual([]);
  return result;
}

function texts(model: DocModel) {
  return indexDocxBlocks(model).entries.map(({ node }) =>
    node.type === "table" ? "<table>" : paragraphText(node));
}

const first = "body/0/row/0/cell/0/0";
const second = "body/0/row/0/cell/1/0";

it("splits, joins, inserts and deletes in a single cell, preserving adjacent styles and pending text", async () => {
  const body = table([["Split here", "Outside"]])
    .replace("</w:tcPr>", '<w:shd w:fill="ABCDEF"/></w:tcPr>') + p("End", LANDSCAPE) + p("After");
  const { model, pkg } = await loadDocx(body);
  const index = indexDocxBlocks(model);
  const ref = shortDocxBlockId(index, index.entries[1]!.id);
  const ops = [
    { op: "replaceText", block: second, find: "Outside", replace: "Updated" },
    { op: "splitParagraph", block: ref, find: "here", ids: ["suffix"] },
    { op: "insertParagraphs", after: first, paragraphs: [{ text: "Middle" }], ids: ["middle"] },
    { op: "joinParagraphs", block: "middle", next: "suffix", text: " " },
    { op: "insertParagraphs", before: ref, paragraphs: [{ text: "Remove" }], ids: ["temp"] },
    { op: "deleteBlock", block: "temp" },
    { op: "formatText", block: "middle", style: { italic: true } },
  ];
  const result = apply(model, ops);
  expect(texts(model)).toEqual(["<table>", "Split here", "Outside", "End", "After"]);
  expect(result.model.metadata.sections).toBe(model.metadata.sections);
  const xml = await savedBody(result.model, pkg);
  expect(xml).toContain('<w:shd w:fill="ABCDEF"/>');
  expect(xml).toContain("<w:i");
  const saved = await reopen(result.model, pkg);
  expect(texts(saved.model)).toEqual(["<table>", "Split ", "Middle here", "Updated", "End", "After"]);
});

it("round trips rich blocks and lists in a cell with repeated paragraph markup", async () => {
  const { model, pkg } = await loadDocx(table([[p("A") + p("A"), "A"]]));
  const ops = [
    { op: "insertHtml", before: "body/0/row/0/cell/0/1", rich: { html: "<ol><li><b>New</b></li></ol>" } },
    { op: "insertOoxml", after: second, rich: { ooxml: p("Second").replace("<w:p>", '<w:p xmlns:w="' + W_NS + '">') } },
  ];
  const result = apply(model, ops);
  const pinned = pinDocxOps(ops, result.results);
  const replay = apply(model, [...pinned, {
    op: "replaceText", block: result.results[0]!.created[0], find: "New", replace: "List",
  }]);
  const saved = await reopen(replay.model, pkg);
  expect(texts(saved.model)).toEqual(["<table>", "A", "List", "A", "A", "Second"]);
  expect(indexDocxBlocks(saved.model).entries[2]!.node).toMatchObject({
    style: { numbering: { ilvl: 0 } }, children: [{ style: { bold: true } }],
  });
  expect(saved.model.metadata.numberingDefinitions?.instances).toHaveLength(1);
});

it("creates, resizes and edits a nested table without replacing adjacent paragraphs", async () => {
  const { model, pkg } = await loadDocx(table([[p("Top") + p("Bottom"), "Other"]]));
  const result = apply(model, [
    { op: "insertTable", after: first, rows: [["Nested"]], ids: ["inner", "value"] },
    { op: "editTable", block: "inner", action: "insertRow", index: 2, values: ["Next"], ids: ["next"] },
    { op: "insertParagraphs", after: "value", paragraphs: [{ text: "More" }], ids: ["extra"] },
    { op: "replaceText", block: "extra", find: "More", replace: "More text" },
    { op: "formatTableCells", block: "inner", range: "all", backgroundColor: "#00AABB" },
  ]);
  expect(await savedBody(result.model, pkg)).toContain('w:fill="00AABB"');
  const saved = await reopen(result.model, pkg);
  expect(texts(saved.model)).toEqual([
    "<table>", "Top", "<table>", "Nested", "More text", "Next", "Bottom", "Other",
  ]);
  const index = indexDocxBlocks(saved.model);
  const nested = index.entries[2]!.id;
  const id = index.entries[4]!.id;
  const removed = apply(saved.model, [{ op: "deleteBlock", block: id }]);
  const reopened = await reopen(removed.model, saved.pkg);
  expect(texts(reopened.model)).toEqual([
    "<table>", "Top", "<table>", "Nested", "Next", "Bottom", "Other",
  ]);
  const without = apply(removed.model, [{ op: "deleteBlock", block: nested }]);
  expect(texts((await reopen(without.model, saved.pkg)).model)).toEqual(["<table>", "Top", "Bottom", "Other"]);
});

it("targets one of two equal nested tables by position", async () => {
  const repeated = p("Lead") + table([["same"]]) + p("Trail");
  const { model, pkg } = await loadDocx(table([[repeated, repeated]]));
  const index = indexDocxBlocks(model);
  const inner = index.entries.filter(e => e.depth === 2)[1]!;
  const result = apply(model, [
    { op: "insertParagraphs", after: inner.id, paragraphs: [{ text: "added" }] },
  ]);
  expect(texts((await reopen(result.model, pkg)).model)).toEqual([
    "<table>", "Lead", "<table>", "same", "Trail", "Lead", "<table>", "same", "added", "Trail",
  ]);
});

it.each(["apply", "propose"] as const)("keeps cell operations atomic in %s mode", async edits => {
  const { pkg } = await loadDocx(table([["Original", "Other"]]));
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const initial = store.getModel();
  const agent = createDocxAgent(store, { edits });
  const response = await agent.callTool("docx_edit", { ops: [
    { op: "insertParagraphs", after: first, paragraphs: [{ text: "Third" }] },
    { op: "insertHtml", before: first, rich: { html: "<p>First</p>" } },
  ] });
  expect(response.isError, response.content[0]?.text).toBeFalsy();
  expect(response.structuredContent?.refused).toEqual([]);
  const after = ["<table>", "First", "Original", "Third", "Other"];
  if (edits === "propose") {
    const proposal = agent.getProposal()!;
    expect(texts(proposal.preview)).toEqual(after);
    expect(store.getModel()).toBe(initial);
    expect(proposal.accept()).toMatchObject({ ok: true });
  }
  const saved = await openDocxAgentDocument(await store.getDocxBytes());
  expect(texts(saved.getModel())).toEqual(after);
  expect(store.undo()).toBe(true);
  expect(store.getModel()).toBe(initial);
});

it("retains a pending text patch across nested insertions and removes it with its paragraph", async () => {
  const runs = '<w:p><w:r><w:t xml:space="preserve">Plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>cell</w:t></w:r></w:p>';
  const { model, pkg } = await loadDocx(table([[p("Before") + table([[runs]]) + p("After")]]));
  const nested = indexDocxBlocks(model).entries.find(entry => entry.depth === 2)!.id;
  const result = apply(model, [
    { op: "setText", block: nested, text: "Plain sell" },
    { op: "insertParagraphs", after: nested, paragraphs: [{ text: "Remaining" }] },
  ]);
  expect(result.model.nodes[0]).toMatchObject({ sourceTextPatches: [expect.anything()] });
  expect(texts((await reopen(result.model, pkg)).model)).toEqual([
    "<table>", "Before", "<table>", "Plain sell", "Remaining", "After",
  ]);
  const removed = apply(result.model, [{ op: "deleteBlock", block: nested }]);
  expect(removed.model.nodes[0]).toHaveProperty("sourceTextPatches", undefined);
  expect(texts((await reopen(removed.model, pkg)).model)).toEqual([
    "<table>", "Before", "<table>", "Remaining", "After",
  ]);
});

it("addresses a cell in a header through its short story id", async () => {
  const { model, pkg } = await loadDocx(p("Body"), {
    sectionProperties: '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>',
    parts: { "word/header1.xml": `<w:hdr xmlns:w="${W_NS}">${table([["Heading"]])}</w:hdr>` },
    relationships: [["h", "header", "header1.xml"]],
    contentTypes: [["word/header1.xml", "header"]],
  });
  const index = indexDocxBlocks(model, "header");
  const id = shortDocxBlockId(index, index.entries[1]!.id);
  const ops = [{ op: "insertParagraphs", after: id, paragraphs: [{ text: "Detail" }] }];
  const result = apply(model, ops);
  const inserted = result.results[0]!.created[0];
  const replay = apply(model, [
    ...pinDocxOps(ops, result.results),
    { op: "setText", block: inserted, text: "Updated" },
  ]);
  const saved = await reopen(replay.model, pkg);
  expect(texts(saved.model)).toEqual(["Body"]);
  const paragraphs = indexDocxBlocks(saved.model, "header").entries.flatMap(e =>
    e.node.type === "paragraph" ? [paragraphText(e.node)] : []);
  expect(paragraphs).toEqual(["Heading", "Updated"]);
});
