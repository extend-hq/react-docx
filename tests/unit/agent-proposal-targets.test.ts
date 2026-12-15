import { describe, expect, it } from "vitest";
import {
  createDocxMemoryStore,
  createDocxProposal,
  createDocxReview,
  createDocxSession,
  indexDocxBlocks,
  shortDocxBlockId,
} from "@extend-ai/react-docx-agent";
import { loadDocx, p, table } from "./agent-fixtures";

const block = "body/0";
const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
const header = { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Original" } as const;

async function setup(body = p("Body") + p("Other")) {
  const { model } = await loadDocx(body);
  const session = createDocxSession(createDocxMemoryStore(model));
  return { session, proposal: createDocxProposal(session) };
}

describe("proposal targets", () => {
  it("reviews newly created stories and keeps later story edits tied to their source", async () => {
    const { session, proposal } = await setup();
    const added = proposal.add([header]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.requiresAcceptance).toBe(true);
    const index = indexDocxBlocks(proposal.preview, "header");
    const id = shortDocxBlockId(index, index.entries[0]!.id);
    expect(proposal.add([{ op: "setText", block: id, text: "Final" }])).toMatchObject({ ok: true });
    expect(proposal.getSnapshot().edits).toMatchObject([
      { label: "Set header", context: expect.stringContaining("Section 1"), after: "Original" },
      { context: expect.stringContaining("Header"), before: "Original", after: "Final" },
    ]);
    expect(proposal.accept({ only: [1] }).ok).toBe(false);
    expect(session.getModel().metadata.headerSections).toHaveLength(0);
    expect(proposal.accept().ok).toBe(true);
    expect(proposal.requiresAcceptance).toBe(false);
    expect(session.getModel().metadata.headerSections[0]!.nodes[0]).toMatchObject({ children: [{ text: "Final" }] });
    expect(session.undo()).toBe(true);
    expect(session.getModel().metadata.headerSections).toHaveLength(0);
  });

  it("rejects a stale header overwrite and refreshes its review", async () => {
    const { session, proposal } = await setup();
    expect(session.apply([header]).ok).toBe(true);
    expect(proposal.add([{ ...header, text: "Suggested" }]).ok).toBe(true);
    expect(session.apply([{ ...header, text: "Latest" }], { origin: "user" }).ok).toBe(true);
    expect(proposal.accept().ok).toBe(false);
    expect(proposal.getSnapshot().edits[0]).toMatchObject({ before: "Latest", after: "Suggested" });
    expect(proposal.accept().ok).toBe(true);
  });

  it("requires fresh approval when the section settings change without a text change", async () => {
    const { session, proposal } = await setup();
    expect(proposal.add([{ op: "setPageSetup", block, pageSetup: { columns: 2 } }]).ok).toBe(true);
    expect(session.apply([{ op: "setPageSetup", block, pageSetup: { columns: 3 } }]).ok).toBe(true);
    expect(proposal.accept().ok).toBe(false);
    expect(proposal.getSnapshot().edits[0]).toMatchObject({ before: "columns 3", after: "columns 2" });
    expect(proposal.accept().ok).toBe(true);
  });

  it("keeps image bytes out of the snapshot while preserving replay and selection safety", async () => {
    const { session, proposal } = await setup();
    const added = proposal.add([
      { op: "insertImage", block, image: { dataBase64: png, alt: "Logo" } },
      { op: "resizeImage", block, image: { index: 1, widthPx: 85 } },
      { op: "setText", block: "body/1", text: "Heading" },
    ]);
    if (!added.ok) throw Error(added.error.message);
    const snapshot = proposal.getSnapshot();
    expect(JSON.stringify(snapshot)).not.toContain(png);
    expect(JSON.stringify(snapshot)).not.toContain("dataBase64");
    expect(snapshot.edits[0]!.after).toContain("Logo");
    expect(snapshot.edits[1]!.before).toContain("Logo");
    expect(proposal.ops[0]).toMatchObject({ image: { dataBase64: png } });
    expect(proposal.accept({ only: [1] }).ok).toBe(false);
    expect(proposal.accept({ only: [0, 1] })).toMatchObject({ ok: true });
    expect(session.getModel().nodes[0]).toMatchObject({ children: [{ text: "Body" }, { widthPx: 85 }] });
  });

  it("detects changed pictures even when the alt text and display size stay the same", async () => {
    const { session, proposal } = await setup();
    expect(session.apply([{ op: "insertImage", block, image: { dataBase64: png, alt: "Logo", widthPx: 10, heightPx: 10 } }]).ok).toBe(true);
    expect(proposal.add([{ op: "deleteImage", block, image: { index: 1 } }]).ok).toBe(true);
    const other = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
    expect(session.apply([{ op: "replaceImage", block, image: { index: 1, dataBase64: other } }]).ok).toBe(true);
    expect(proposal.accept().ok).toBe(false);
  });

  it("reviews the move destination and paragraph settings separately", async () => {
    const { session, proposal } = await setup();
    expect(session.apply([{ op: "insertImage", block, image: { dataBase64: png, alt: "Mark" } }]).ok).toBe(true);
    const added = proposal.add([
      { op: "moveImage", block, next: "body/1", image: { index: 1 } },
      { op: "applyParagraphStyle", block, paragraph: { tabStops: [{ positionTwips: 720 }] } },
    ]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.getSnapshot().edits).toMatchObject([
      { label: "Move picture", before: expect.stringContaining("Mark"), after: expect.stringContaining("Other") },
      { label: "Apply paragraph style", after: expect.stringContaining("720") },
    ]);
    expect(session.apply([{ op: "setText", block: "body/1", text: "Edited" }]).ok).toBe(true);
    expect(proposal.accept().ok).toBe(false);
    expect(proposal.accept({ only: [1] }).ok).toBe(true);
  });

  it("shows rendered text, fields, notes and table operations in one proposal", async () => {
    const { session, proposal } = await setup(p("Body") + p("More") + table([["A", "B"]]));
    const added = proposal.add([
      { op: "insertHtml", rich: { html: "<p><b>Important</b> text</p>" } },
      { op: "insertField", block, field: { code: "PAGE" }, text: "1" },
      { op: "insertNote", block: "body/1", note: { kind: "endnote" }, text: "Details" },
      { op: "mergeTableCells", block: "body/2", range: "r1c1:r1c2" },
    ]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.getSnapshot().edits).toMatchObject([
      { after: "Important text" },
      { after: expect.stringContaining("PAGE") },
      { label: "Insert endnote", after: "Details" },
      { label: "Merge cells", context: expect.stringContaining("R1C1:R1C2"), before: "A | B" },
    ]);
    expect(proposal.accept({ only: [0, 1, 2] }).ok).toBe(true);
    expect(session.getModel().metadata.endnotes?.[0]?.text).toBe("Details");
  });

  it("shows rich insertion text at the target cell depth", async () => {
    const { proposal } = await setup(table([["A", "B"]]));
    const added = proposal.add([{
      op: "insertHtml", after: "body/0/row/0/cell/0/0", rich: { html: "<p><i>Cell text</i></p>" },
    }]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.getSnapshot().edits[0]?.after).toBe("Cell text");
  });

  it("rechecks a generated table of contents against only the selected heading edits", async () => {
    const { proposal } = await setup();
    const added = proposal.add([
      { op: "setParagraphStyle", block, heading: 1 },
      { op: "insertField", block: "body/1", field: { code: "TOC" } },
    ]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.getSnapshot().edits[1]!.after).toContain("Body");
    expect(proposal.accept({ only: [1] }).ok).toBe(false);
    expect(proposal.accept().ok).toBe(true);
  });

  it("requires re-review when a note or a comment thread changes", async () => {
    const { session, proposal } = await setup();
    const initial = session.apply([
      { op: "insertNote", block, note: { kind: "footnote" }, text: "Note" },
      { op: "addComment", block: "body/1", text: "Question" },
    ]);
    if (!initial.ok) throw Error(initial.error.message);
    const model = session.getModel();
    const id = model.metadata.footnotes![0]!.id;
    const commentId = model.metadata.comments![0]!.id;
    const added = proposal.add([
      { op: "deleteNote", note: { kind: "footnote", id } },
      { op: "review", review: { action: "delete", commentId } },
    ]);
    if (!added.ok) throw Error(added.error.message);
    const update = session.apply([
      { op: "setText", block: indexDocxBlocks(model, "footnote").entries[0]!.id, text: "New note" },
      { op: "review", review: { action: "reply", commentId }, text: "Answer" },
    ]);
    if (!update.ok) throw Error(update.error.message);
    expect(proposal.accept({ only: [1] }).ok).toBe(false);
    expect(proposal.getSnapshot().edits[0]?.before).toBe("New note");
    expect(proposal.getSnapshot().edits[1]?.context).toContain("Answer");
    expect(proposal.accept().ok).toBe(true);
  });

  it("allows independent table selections and rejects stale formatting in a selected cell", async () => {
    const { session, proposal } = await setup(table([["A", "B"]]));
    const cell = { op: "setTableCellStyle", block, range: "r1c2", table: { verticalAlign: "bottom" } } as const;
    const added = proposal.add([
      { ...cell, range: "r1c1" },
      cell,
      { op: "formatTableColumns", block, range: "c2", table: { widthTwips: 1800 } },
    ]);
    if (!added.ok) throw Error(added.error.message);
    expect(proposal.accept({ only: [1, 2] })).toMatchObject({ ok: true });
    const next = createDocxProposal(session);
    expect(next.add([{ ...cell, table: { verticalAlign: "top" } }]).ok).toBe(true);
    expect(session.apply([{ ...cell, table: { verticalAlign: "center" } }]).ok).toBe(true);
    expect(next.accept().ok).toBe(false);
    expect(next.getSnapshot().edits[0]?.before).toContain("center");
  });

  it("surfaces story paragraphs and their original text in the discard review", async () => {
    const { session } = await setup();
    expect(session.apply([header]).ok).toBe(true);
    const review = createDocxReview(session);
    const id = indexDocxBlocks(session.getModel(), "header").entries[0]!.id;
    expect(session.apply([{ op: "setText", block: id, text: "Proposed" }]).ok).toBe(true);
    expect(review.pending).toContainEqual({ block: id, change: "changed", before: "Original", after: "Proposed" });
    expect(review.discard([id])).toBe(true);
    expect(review.pending).toHaveLength(0);
    expect(session.getModel().metadata.headerSections[0]!.nodes[0]).toMatchObject({ children: [{ text: "Original" }] });
  });
});
