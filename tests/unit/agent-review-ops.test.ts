import { describe, expect, it } from "vitest";
import { extractDocumentReviewSync, type DocModel } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import {
  applyDocxOps,
  createDocxAgent,
  createDocxSession,
  createDocxProposal,
  openDocxAgentDocument,
} from "@extend-ai/react-docx/agent";
import { W_NS, bodyTexts, loadDocx, p, reopen, table } from "./agent-fixtures";

const replacement =
  '<w:p><w:del w:id="1" w:author="Reviewer"><w:r><w:rPr><w:b/></w:rPr><w:delText>old</w:delText></w:r></w:del>' +
  '<w:ins w:id="2" w:author="Reviewer"><w:r><w:t>new</w:t></w:r></w:ins></w:p>';

function run(model: DocModel, ...ops: unknown[]) {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result.model;
}

const bulk = (action: "acceptAll" | "rejectAll") => ({ op: "review", review: { action } });
const one = (action: "accept" | "reject", revisionId: string) => ({
  op: "review",
  review: { action, revisionId },
});
const comment = (action: string, commentId: number, text?: string) => ({
  op: "review",
  review: { action, commentId },
  text,
});

async function commented(rich = "") {
  return loadDocx(
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>abc</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>',
    {
      parts: {
        "word/comments.xml": `<w:comments xmlns:w="${W_NS}"><w:comment w:id="0" w:author="Reviewer" w:initials="AB"><w:p><w:r><w:t>First</w:t></w:r>${rich}</w:p></w:comment></w:comments>`,
      },
      relationships: [["rId1", "comments", "comments.xml"]],
      contentTypes: [["word/comments.xml", "comments"]],
    }
  );
}

describe("native review commands", () => {
  it("addresses a single revision with its read id, preserving sibling markup and avoiding stale replays", async () => {
    const { model, pkg } = await loadDocx(replacement + p("Untouched"));
    const [del, ins] = extractDocumentReviewSync(model).revisions;
    const accepted = run(model, one("accept", ins!.id));
    expect(extractDocumentReviewSync(accepted).revisions.map((r) => r.id)).toEqual([del!.id]);
    expect(applyDocxOps(accepted, [one("reject", ins!.id)])).toMatchObject({ ok: false });
    const { model: next } = await reopen(run(accepted, one("reject", del!.id)), pkg);
    expect(bodyTexts(next)).toEqual(["oldnew", "Untouched"]);
    expect(next.nodes[0]).toMatchObject({
      children: [{ text: "old", style: { bold: true } }, { text: "new" }],
    });
    expect(extractDocumentReviewSync(next).revisions).toHaveLength(0);
    expect(extractDocumentReviewSync(model).revisions).toHaveLength(2);
  });

  it.each(["acceptAll", "rejectAll"] as const)(
    "round-trips %s across text, paragraph marks, tables and formatting",
    async (action) => {
      const { model, pkg } = await loadDocx(
        replacement +
          p(
            "Start",
            '<w:rPr><w:ins w:id="3"/></w:rPr><w:pPrChange w:id="4"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange>'
          ) +
          p("end") +
          table([
            [
              '<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="5"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>',
            ],
          ])
      );
      const apply = run(model, bulk(action));
      const { model: next, pkg: saved } = await reopen(apply, pkg);
      const accepted = action === "acceptAll";
      expect(bodyTexts(next)).toEqual(
        accepted ? ["new", "Start", "end", "<table>"] : ["old", "Startend", "<table>"]
      );
      const xml = saved.parts.get("word/document.xml")!.content;
      expect(xml.includes("<w:i/>")).toBe(!accepted);
      expect(xml.includes('<w:jc w:val="right"')).toBe(!accepted);
      expect(extractDocumentReviewSync(next).revisions).toHaveLength(0);
    }
  );

  it.each(["acceptAll", "rejectAll"] as const)("restores row identities for %s", async (action) => {
    const body = table([["a"], ["b"], ["c"]])
      .replace("<w:tr>", '<w:tr><w:trPr><w:del w:id="1"/></w:trPr>')
      .replace("<w:tr><w:tc>", '<w:tr><w:trPr><w:ins w:id="2"/></w:trPr><w:tc>');
    const { model, pkg } = await loadDocx(body);
    const updated = run(model, bulk(action));
    const lastCell = (model: DocModel) => {
      const n = model.nodes[0]!;
      return n.type === "table" && n.rows.at(-1)?.cells[0]?.nodes[0]?.blockId;
    };
    expect(lastCell(updated)).toBe(lastCell(model));
    const { model: next, pkg: saved } = await reopen(updated, pkg);
    const xml = saved.parts.get("word/document.xml")!.content;
    expect(xml.includes("<w:t>b")).toBe(action === "acceptAll");
    expect(xml.includes("<w:t>a")).toBe(action === "rejectAll");
    expect(xml.includes("<w:t>c")).toBe(true);
    expect(extractDocumentReviewSync(next).revisions).toHaveLength(0);
  });

  it("refuses invalid bulk arguments and atomic decisions that would discard unrelated anchors", async () => {
    const { model } = await loadDocx(
      replacement.replace("<w:t>new", '<w:commentReference w:id="2"/><w:t>new')
    );
    expect(
      applyDocxOps(model, [{ op: "review", review: { action: "acceptAll", revisionId: "9" } }])
    ).toMatchObject({ ok: false, error: { code: "invalid_op" } });
    expect(applyDocxOps(model, [bulk("rejectAll")])).toMatchObject({
      ok: false,
      error: { code: "protected_content", protected: ["comment"] },
    });
    expect(extractDocumentReviewSync(model).revisions).toHaveLength(2);
  });

  it("resolves a comment through its reply, then reopens, edits, removes a reply, and deletes the whole thread", async () => {
    const { model, pkg } = await commented();
    const first = run(
      model,
      { ...comment("reply", 0, "Thanks\nfor this."), author: "Review & QA" },
      comment("resolve", 1)
    );
    const resolved = await reopen(first, pkg);
    expect(resolved.model.metadata.comments).toMatchObject([
      { id: 0, text: "First", author: "Reviewer", resolved: true },
      { id: 1, parentId: 0, text: "Thanks\nfor this.", author: "Review & QA" },
    ]);
    const second = run(
      resolved.model,
      comment("reopen", 1),
      comment("edit", 0, "Second & last"),
      comment("reply", 1, "Again"),
      comment("delete", 1)
    );
    const updated = await reopen(second, resolved.pkg);
    expect(updated.model.metadata.comments).toMatchObject([
      { id: 0, text: "Second & last", author: "Reviewer", initials: "AB", resolved: false },
      { id: 2, parentId: 0, text: "Again", author: "Assistant" },
    ]);
    const third = run(updated.model, comment("delete", 0));
    const saved = await reopen(third, updated.pkg);
    expect(extractDocumentReviewSync(saved.model).comments).toHaveLength(0);
    expect(saved.pkg.parts.get("word/document.xml")!.content).not.toContain("w:comment");
    expect(bodyTexts(saved.model)).toEqual(["abc"]);
  });

  it("rejects stale ids, invalid text and destructive edits to rich comments", async () => {
    const { model } = await commented(
      '<w:hyperlink w:anchor="x"><w:r><w:t>link</w:t></w:r></w:hyperlink>'
    );
    for (const op of [
      comment("reply", 10, "Reply"),
      comment("edit", 0, "Replace"),
      comment("reply", 0, "\u0000"),
      comment("reply", 0, " "),
    ])
      expect(applyDocxOps(model, [op])).toMatchObject({ ok: false });
    expect(run(model, comment("reply", 0, "Reply")).metadata.comments).toHaveLength(2);
  });

  it("uses the configured author for replies and saves direct decisions without new revisions", async () => {
    const { pkg } = await commented();
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { commentAuthor: "From host", trackChanges: { date: "2024-04-01T13:00:00+01:00" } });
    const result = await agent.callTool("docx_edit", { ops: [comment("reply", 0, "From agent")] });
    expect(result.isError, result.content[0]?.text).not.toBe(true);
    const saved = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(extractDocumentReviewSync(saved.getModel()).comments[1]).toMatchObject({
      parentId: 0,
      author: "From host",
      date: "2024-04-01T12:00:00.000Z",
    });
  });

  it("adds a second comment on an overlapping substring and preserves both anchors", async () => {
    const { model, pkg } = await commented();
    const next = run(model, { op: "addComment", block: "body/0", find: "b", text: "Second" });
    const { model: reopened } = await reopen(next, pkg);
    const { comments } = extractDocumentReviewSync(reopened);
    expect(comments).toMatchObject([
      { id: 0, text: "First", targets: [{ start: 0, end: 3 }] },
      { id: 1, text: "Second", targets: [{ start: 1, end: 2 }] },
    ]);
    const result = applyDocxOps(reopened, [comment("resolve", 1)]);
    expect(result).toMatchObject({ ok: true, touched: [reopened.nodes[0]!.blockId] });
  });

  it("adds a comment to the matching cell without changing a neighboring identical value", async () => {
    const { model, pkg } = await loadDocx(table([["hello", "hello"]]));
    const next = run(model, {
      op: "addComment",
      block: "body/0/row/0/cell/1/0",
      find: "ell",
      text: "Second",
    });
    const { model: reopened } = await reopen(next, pkg);
    const { comments } = extractDocumentReviewSync(reopened);
    expect(comments).toMatchObject([
      {
        text: "Second",
        targets: [{ nodeId: expect.stringMatching(/row\/0\/cell\/1\/0$/), start: 1, end: 4 }],
      },
    ]);
    expect(
      extractDocumentReviewSync((await reopen(run(reopened, comment("delete", 0)), pkg)).model).comments
    ).toHaveLength(0);
  });

  it("retains existing revisions when adding an anchor to an insertion", async () => {
    const { model, pkg } = await loadDocx(replacement);
    const next = run(model, { op: "addComment", block: "body/0", find: "ew", text: "Second" });
    const { model: reopened } = await reopen(next, pkg);
    const { comments, revisions } = extractDocumentReviewSync(reopened);
    expect(comments).toMatchObject([{ text: "Second", targets: [{ start: 1, end: 3 }] }]);
    expect(revisions.map((r) => r.text)).toEqual(["old", "new"]);
  });

  it("resolves existing legacy comments without a preexisting thread", async () => {
    const { model, pkg } = await commented();
    const { model: reopened } = await reopen(run(model, comment("resolve", 0)), pkg);
    expect(reopened.metadata.comments?.[0]?.resolved).toBe(true);
  });

  it("applies read ids and bulk decisions to revisions from the same tracked session", async () => {
    const { pkg } = await loadDocx(p("Before"));
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const agent = createDocxAgent(doc, { trackChanges: true });
    const edit = await agent.callTool("docx_edit", {
      ops: [{ op: "setText", block: "body/0", text: "After" }],
    });
    expect(edit.isError, edit.content[0]?.text).not.toBe(true);
    const read = await agent.callTool("docx_read", { revisions: true });
    const entries = read.structuredContent!.revisions as { id: string }[];
    expect(entries).toHaveLength(2);
    const result = await agent.callTool("docx_edit", {
      ops: [one("reject", entries[0]!.id), bulk("rejectAll")],
    });
    expect(result.isError, result.content[0]?.text).not.toBe(true);
    const saved = await openDocxAgentDocument(await doc.getDocxBytes());
    expect(bodyTexts(saved.getModel())).toEqual(["Before"]);
    expect(extractDocumentReviewSync(saved.getModel()).revisions).toHaveLength(0);
  });

  it("prevents a pending thread deletion from silently removing a new reply", async () => {
    const { pkg } = await commented();
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const session = createDocxSession(doc);
    const proposal = createDocxProposal(session);
    expect(proposal.add([{ op: "review", review: { action: "delete", commentId: 0 } }]).ok).toBe(true);
    expect(
      session.apply([{ op: "review", review: { action: "reply", commentId: 0 }, text: "New reply" }]).ok
    ).toBe(true);
    expect(proposal.accept().ok).toBe(false);
    expect(doc.getModel().metadata.comments).toHaveLength(2);
    expect(proposal.getSnapshot().edits[0]?.context).toContain("New reply");
    expect(proposal.accept().ok).toBe(true);
    expect(doc.getModel().metadata.comments).toHaveLength(0);
    expect(doc.undo()).toBe(true);
    expect(doc.getModel().metadata.comments).toHaveLength(2);
  });

  it("recovers previous table, grid, row and cell formatting without replacing cell content", async () => {
    const xml = table([["text"]])
      .replace(
        "</w:tblPr>",
        '<w:tblPrChange w:id="1"><w:tblPr><w:jc w:val="right"/></w:tblPr></w:tblPrChange></w:tblPr>'
      )
      .replace(
        "</w:tblGrid>",
        '<w:tblGridChange w:id="2"><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid></w:tblGridChange></w:tblGrid>'
      )
      .replace(
        "<w:tr>",
        '<w:tr><w:trPr><w:trPrChange w:id="3"><w:trPr><w:cantSplit/></w:trPr></w:trPrChange></w:trPr>'
      )
      .replace(
        "</w:tcPr>",
        '<w:tcPrChange w:id="4"><w:tcPr><w:shd w:fill="FFFF00"/></w:tcPr></w:tcPrChange></w:tcPr>'
      );
    const { model, pkg } = await loadDocx(xml);
    const { model: next, pkg: saved } = await reopen(run(model, bulk("rejectAll")), pkg);
    const result = saved.parts.get("word/document.xml")!.content;
    for (const value of ['w:val="right"', 'w:w="4500"', "<w:cantSplit", 'w:fill="FFFF00"', "<w:t>text"])
      expect(result).toContain(value);
    expect(extractDocumentReviewSync(next).revisions).toHaveLength(0);
  });

  it("guards stale paragraph source and unrelated nested revisions", async () => {
    const { model } = await loadDocx(replacement);
    const node = model.nodes[0]!;
    if (node.type !== "paragraph") throw new Error("Expected a paragraph.");
    node.children = [{ type: "text", text: "Independent change" }];
    expect(applyDocxOps(model, [bulk("acceptAll")])).toMatchObject({
      ok: false,
      error: { code: "unsupported_target" },
    });
    expect(bodyTexts(model)).toEqual(["Independent change"]);

    const xml = table([[replacement]]).replace(
      "<w:tr>",
      '<w:tr><w:trPr><w:ins w:id="4" w:author="Other"/></w:trPr>'
    );
    const loaded = await loadDocx(xml);
    const revision = extractDocumentReviewSync(loaded.model).revisions.find(
      (r) => r.scope === "table_row"
    )!;
    expect(applyDocxOps(loaded.model, [one("reject", revision.id)])).toMatchObject({
      ok: false,
      error: { code: "protected_content", protected: ["trackedChange"] },
    });
  });

  it("never retargets a stale numeric id after deleting and re-adding a comment", async () => {
    const { model, pkg } = await commented();
    const updated = run(model, comment("delete", 0), {
      op: "addComment",
      block: "body/0",
      text: "Replacement",
    });
    expect(applyDocxOps(updated, [comment("delete", 0)])).toMatchObject({ ok: false });
    const next = await reopen(updated, pkg);
    expect(next.model.metadata.comments).toMatchObject([{ id: 1, text: "Replacement" }]);
  });
  it("resolves single formatting changes inside tables without losing other pending edits", async () => {
    const source =
      '<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>text</w:t></w:r></w:p>';
    const { model, pkg } = await loadDocx(table([[source, replacement]]));
    const revision = extractDocumentReviewSync(model).revisions.find((r) => r.sourceId === "7")!;
    const { model: next, pkg: saved } = await reopen(run(model, one("reject", revision.id)), pkg);
    const result = saved.parts.get("word/document.xml")!.content;
    expect(result).toContain("<w:i/>");
    expect(extractDocumentReviewSync(next).revisions.map((r) => r.text)).toEqual(["old", "new"]);
  });
});

const move =
  '<w:p><w:moveFromRangeStart w:id="1" w:name="move" w:author="R"/><w:moveFrom w:id="2" w:author="R"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>' +
  '<w:p><w:moveToRangeStart w:id="3" w:name="move" w:author="R"/><w:moveTo w:id="4" w:author="R"><w:r><w:t>Moved</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="3"/></w:p>';

it.each(["accept", "reject"] as const)(
  "resolves both named endpoints of a move on %s",
  async (action) => {
    const { model, pkg } = await loadDocx(move + replacement);
    const { revisions } = extractDocumentReviewSync(model);
    const { model: next, pkg: saved } = await reopen(run(model, one(action, revisions[0]!.id)), pkg);
    expect(bodyTexts(next)).toEqual(action === "accept" ? ["", "Moved", "new"] : ["Moved", "", "new"]);
    expect(saved.parts.get("word/document.xml")!.content).not.toContain("w:move");
    expect(extractDocumentReviewSync(next).revisions.map((r) => r.text)).toEqual(["old", "new"]);
  }
);

it("retains the final editable paragraph when rejecting all inserted content", async () => {
  const xml =
    '<w:p><w:pPr><w:rPr><w:ins w:id="1"/></w:rPr></w:pPr>' +
    '<w:ins w:id="2"><w:r><w:t>First</w:t></w:r></w:ins></w:p>';
  const { model, pkg } = await loadDocx(xml);
  const { model: next } = await reopen(run(model, bulk("rejectAll")), pkg);
  expect(bodyTexts(next)).toEqual([""]);
  expect(extractDocumentReviewSync(next).revisions).toHaveLength(0);
});

it("stores host timestamps independently for comments and revisions", async () => {
  const { pkg } = await loadDocx(p("First") + p("Next"));
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const date = "2025-05-01T09:00:00.000Z";
  const commentDate = "2025-05-01T10:00:00.000Z";
  const agent = createDocxAgent(store, { trackChanges: { author: "Reviewer", date }, commentDate });
  const result = await agent.callTool("docx_edit", {
    ops: [
      { op: "addComment", block: "body/0", text: "Review", date: "invalid" },
      { op: "replaceText", block: "body/1", find: "Next", replace: "Last" },
    ],
  });
  expect(result.isError, result.content[0]?.text).not.toBe(true);
  const reopened = await openDocxAgentDocument(await store.getDocxBytes());
  const review = extractDocumentReviewSync(reopened.getModel());
  expect(review.comments[0]).toMatchObject({ date: commentDate, author: "Reviewer" });
  expect(review.revisions.length).toBeGreaterThan(0);
  for (const revision of review.revisions) expect(revision.date).toBe(date);
});
