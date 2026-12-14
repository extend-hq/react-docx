import { describe, expect, it } from "vitest";
import { extractDocumentReview } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer, parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { createDocxAgent, createDocxTextCopy, openDocxAgentDocument } from "@extend-ai/react-docx/agent";
import { bodyTexts, loadDocx, p } from "./agent-fixtures";

async function documentFor(body: string) {
  const { pkg } = await loadDocx(body);
  return openDocxAgentDocument(await packageToArrayBuffer(pkg));
}

describe("review workflows", () => {
  it("exports just the previewed body text without source data, revisions or comments", async () => {
    const initial = await documentFor(
      p("Private &amp; &lt;public&gt; 🙂") +
      "<w:tbl><w:tr><w:tc>" + p("Ref") + "</w:tc><w:tc>" + p("001") + "</w:tc></w:tr></w:tbl>"
    );
    const agent = createDocxAgent(initial, { trackChanges: { author: "Private author" } });
    const edit = await agent.callTool("docx_edit", { ops: [
      { op: "replaceText", block: "body/0", find: "Private", replace: "[REDACTED]" },
      { op: "addComment", block: "body/0", find: "[REDACTED]", text: "Private note" },
    ] });
    expect(edit.structuredContent?.refused).toEqual([]);
    const original = await parseDocx(await initial.getDocxBytes());
    expect(original.parts.get("word/comments.xml")?.content).toContain("Private note");
    const copy = createDocxTextCopy(initial.getModel());
    expect(copy.text).toEqual("[REDACTED] & <public> 🙂\nRef\t001");
    expect(initial.undo()).toBe(true);
    const bytes = await copy.getDocxBytes();
    const parts = await parseDocx(bytes);
    expect([...parts.parts.keys()].sort()).toEqual([
      "[Content_Types].xml", "_rels/.rels", "word/_rels/document.xml.rels", "word/document.xml",
    ]);
    expect(parts.binaryAssets.size).toBe(0);
    expect([...parts.parts.values()].map(part => part.content).join("")).not.toContain("Private");
    const reopened = await openDocxAgentDocument(bytes);
    expect(bodyTexts(reopened.getModel()).join("\n")).toEqual(copy.text);
    expect(bodyTexts(initial.getModel())[0]).toContain("Private");
  });

  it.each(["apply", "propose"] as const)("anchors a comment to revised text in %s mode", async edits => {
    const store = await documentFor(p("Allow three days.") + p("Unchanged."));
    const agent = createDocxAgent(store, { edits, trackChanges: { author: "Reviewer" } });
    const original = store.getModel();
    const outcome = await agent.callTool("docx_edit", { ops: [
      { op: "replaceText", block: "body/0", find: "three", replace: "six" },
      { op: "addComment", block: "body/0", find: "six days", text: "Allow time to review." },
    ] });
    expect(outcome.structuredContent?.refused).toEqual([]);
    expect(original.metadata.comments ?? []).toHaveLength(0);
    if (edits === "propose") expect(store.getModel()).toBe(original);
    const bytes = await store.getDocxBytes();
    const xml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
    expect(xml).toContain("w:commentRangeStart");
    expect(xml.match(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g)?.join("")).not.toContain("w:comment");
    const reopened = await openDocxAgentDocument(bytes);
    const review = await extractDocumentReview(reopened.getModel());
    expect(review.revisions.map(r => r.text)).toEqual(["three", "six"]);
    expect(review.comments).toMatchObject([{ author: "Reviewer", text: "Allow time to review." }]);
    expect(review.comments[0]?.targets).toMatchObject([{ start: 6, end: 14 }]);
    expect(bodyTexts(reopened.getModel())).toEqual(["Allow six days.", "Unchanged."]);
    if (edits === "propose") {
      expect(agent.getProposal()?.accept().ok).toBe(true);
      expect(store.getModel().nodes[1]).toBe(original.nodes[1]);
      const accepted = await extractDocumentReview(store.getModel());
      expect(accepted.comments[0]?.targets).toMatchObject([{ start: 6, end: 14 }]);
      expect(accepted.revisions).toHaveLength(0);
    }
    expect(store.undo()).toBe(true);
    expect(bodyTexts(store.getModel())).toEqual(["Allow three days.", "Unchanged."]);
    expect(store.getModel().metadata.comments ?? []).toHaveLength(0);
  });
});

describe("read-only inputs", () => {
  it("pages through long comments without splitting characters or repeating text", async () => {
    const doc = await documentFor(p("Long anchor"));
    const text = "Review 🙂 and check the accompanying schedule. ".repeat(6).trim();
    const edit = await createDocxAgent(doc).callTool("docx_edit", {
      ops: [{ op: "addComment", block: "body/0", text }],
    });
    expect(edit.isError).toBeFalsy();
    const agent = createDocxAgent(doc, { readOnly: true, readLimit: 12 });
    let from: unknown;
    let seen = "";
    do {
      const result = await agent.callTool("docx_read", { comments: true, from });
      const [entry] = result.structuredContent?.comments as Array<{ text: string; partialAnchor: boolean }>;
      expect(entry!.text).not.toMatch(/[\uD800-\uDFFF]/u);
      expect(entry!.partialAnchor).toBe(true);
      expect(entry!.text.length).toBeGreaterThan(0);
      seen += entry!.text;
      expect(seen.length).toBeLessThanOrEqual(text.length);
      from = result.structuredContent?.next;
    } while (from);
    expect(seen).toBe(text);
    for (const input of [{ comments: true, from: "comment:0:8" }, { comments: "true" }, { reference: 1 }]) {
      expect((await agent.callTool("docx_read", input)).isError).toBe(true);
    }
  });

  it("keeps reviewer anchors on the changed words through proposal and acceptance", async () => {
    const initial = await documentFor(p("Allow five business days.") + p("Reply by April 30, 2027."));
    const written = await createDocxAgent(initial).callTool("docx_edit", { ops: [
      { op: "addComment", block: "body/0", find: "five business days", text: "Double this." },
      { op: "addComment", block: "body/1", find: "April 30, 2027", text: "Move to May 14." },
    ] });
    expect(written.structuredContent?.refused).toEqual([]);
    const doc = await openDocxAgentDocument(await initial.getDocxBytes());
    const agent = createDocxAgent(doc, { edits: "propose" });
    const result = await agent.callTool("docx_read", { comments: true, limit: 1 });
    expect(result.structuredContent?.comments).toMatchObject([
      { text: "Double this.", quote: "five business days", resolved: false },
    ]);
    const from = result.structuredContent?.next;
    expect(from).toBeTruthy();
    const next = await agent.callTool("docx_read", { comments: true, from });
    expect(next.structuredContent?.comments).toMatchObject([
      { text: "Move to May 14.", quote: "April 30, 2027" },
    ]);
    const edited = await agent.callTool("docx_edit", { ops: [
      { op: "replaceText", block: "body/0", find: "five", replace: "ten" },
      { op: "replaceText", block: "body/1", find: "April 30, 2027", replace: "May 14, 2027" },
    ] });
    expect(edited.structuredContent?.refused).toEqual([]);
    for (const pending of [true, false]) {
      if (!pending) expect(agent.getProposal()?.accept().ok).toBe(true);
      const bytes = await doc.getDocxBytes();
      const xml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
      expect(xml.match(/<w:commentRangeStart/g)).toHaveLength(2);
      const opened = await openDocxAgentDocument(bytes);
      const feedback = await createDocxAgent(opened, { readOnly: true }).callTool("docx_read", { comments: true });
      expect(feedback.structuredContent?.comments).toMatchObject([
        { quote: "ten business days" }, { quote: "May 14, 2027" },
      ]);
    }
  });

  it("reads an attached body separately, without exposing any reference edit targets", async () => {
    const store = await documentFor(p("New terms"));
    const earlier = await documentFor(p("Prior terms") + p("Unchanged"));
    const reference = earlier.getModel();
    const agent = createDocxAgent(store, { reference });
    const result = await agent.callTool("docx_read", { reference: true, limit: 1 });
    expect(result.content[0]!.text).toContain("Prior terms");
    expect(result.content[0]!.text).not.toContain("New terms");
    expect(result.structuredContent?.blocks).toEqual([{ type: "paragraph", text: "Prior terms" }]);
    const from = result.structuredContent?.next;
    expect(from).toBeTruthy();
    expect((await agent.callTool("docx_read", { reference: true, from })).content[0]!.text).toContain("Unchanged");
    expect((await agent.callTool("docx_read", { from })).isError).toBe(true);
    expect((await agent.callTool("docx_read", { reference: true, comments: true })).isError).toBe(true);
    expect((await agent.callTool("docx_edit", { ops: [{ op: "setText", block: from, text: "Wrong" }] })).isError).toBe(true);
    expect(bodyTexts(earlier.getModel())).toEqual(["Prior terms", "Unchanged"]);
    expect(bodyTexts(store.getModel())).toEqual(["New terms"]);
    const detached = createDocxAgent(store);
    expect((await detached.callTool("docx_read", { reference: true })).isError).toBe(true);
    expect(detached.tools[0]?.inputSchema.properties).not.toHaveProperty("reference");
  });
});
