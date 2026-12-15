import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  diffDocxBlocks,
  revertDocxBlocks,
  type DocxOp,
} from "@extend-ai/react-docx-agent";
import { extractDocumentReviewSync, type DocModel } from "@extend-ai/react-docx-doc-model";
import { bodyTexts, idAt, LANDSCAPE, loadDocx, p, PORTRAIT, reopen } from "./agent-fixtures";

function edit(model: DocModel, ...ops: DocxOp[]) {
  const outcome = applyDocxOps(model, ops);
  if (!outcome.ok) throw new Error(outcome.error.message);
  return outcome;
}

function discard(model: DocModel, op: DocxOp) {
  const edited = edit(model, op);
  const diff = diffDocxBlocks(model, edited.model);
  expect([...diff.changed, ...diff.created, ...diff.removed]).toEqual(
    expect.arrayContaining(edited.touched)
  );
  expect(edited.touched.length).toBeGreaterThan(0);
  const last = idAt(model, model.nodes.length - 1);
  const later = edit(edited.model, { op: "setText", block: last, text: "Later" });
  const restored = revertDocxBlocks(later.model, model, edited.touched);
  expect(diffDocxBlocks(model, restored)).toEqual({ changed: [last], created: [], removed: [] });
  expect(bodyTexts(restored).at(-1)).toBe("Later");
  return restored;
}

describe("selectively discarding document edits", () => {
  it.each(["header", "footer"] as const)("restores the %s part, references and page options together", async type => {
    const { model, pkg } = await loadDocx(p("First") + p("Last"));
    const create = {
      op: "setHeaderFooter",
      headerFooter: { type, variant: "even" },
      text: "Page {PAGE}",
    } as const;
    const key = type === "header" ? "headerSections" : "footerSections";
    const restored = discard(model, create);
    expect(restored.metadata[key]).toHaveLength(0);
    expect(restored.metadata.headerFooterEdits ?? []).toHaveLength(0);
    const clean = await reopen(restored, pkg);
    expect(clean.model.metadata[key]).toHaveLength(0);
    expect(clean.model.metadata.compatibility?.evenAndOddHeaders).toBeFalsy();

    const initial = await reopen(edit(model, create).model, pkg);
    expect(initial.model.metadata[key]).toHaveLength(1);
    const withPart = discard(initial.model, {
      op: "setHeaderFooter",
      headerFooter: { type, variant: "even", action: "remove" },
    });
    const saved = await reopen(withPart, initial.pkg);
    const part = initial.model.metadata[key][0]!;
    expect(saved.model.metadata[key][0]?.partName).toBe(part.partName);
    expect(saved.pkg.parts.get(part.partName)?.content).toContain("PAGE");
    expect(saved.model.metadata.compatibility?.evenAndOddHeaders).toBe(true);
  });

  it("restores page settings in the selected section while retaining a second layout edit", async () => {
    const { model, pkg } = await loadDocx(p("First", PORTRAIT) + p("Second"), {
      sectionProperties: LANDSCAPE,
    });
    const first = edit(model, { op: "setPageSetup", block: "body/0", pageSetup: { columns: 2 } });
    const second = edit(first.model, {
      op: "setPageSetup", block: "body/1", pageSetup: { pageNumberStart: 7 },
    });
    expect(diffDocxBlocks(first.model, second.model).changed).toContain(idAt(model, 1));
    const restored = revertDocxBlocks(second.model, model, first.touched);
    expect(diffDocxBlocks(model, restored).changed).toEqual([idAt(model, 1)]);
    const saved = await reopen(restored, pkg);
    expect(saved.model.metadata.sections?.[0]?.sectionPropertiesXml).not.toContain("w:cols");
    expect(saved.model.metadata.sectionPropertiesXml).toContain('w:start="7"');
  });

  it("leaves a later page setup in place when discarding a header text edit", async () => {
    const { model, pkg } = await loadDocx(p("First"));
    const header = edit(model, { op: "setHeaderFooter", headerFooter: { type: "header" }, text: "Original" });
    const block = header.results[0]!.created[0]!;
    const text = edit(header.model, { op: "setText", block, text: "Different" });
    const setup = edit(text.model, { op: "setPageSetup", block: "body/0", pageSetup: { columns: 2 } });
    const restored = revertDocxBlocks(setup.model, header.model, text.touched);
    expect(diffDocxBlocks(header.model, restored).changed).toEqual([idAt(model, 0)]);
    const saved = await reopen(restored, pkg);
    expect(saved.model.metadata.sectionPropertiesXml).toContain('w:num="2"');
    const part = saved.model.metadata.headerSections[0]!;
    expect(saved.pkg.parts.get(part.partName)?.content).toContain("Original");
  });

  it("reverts section splits and joins in the model and the saved document", async () => {
    const { model, pkg } = await loadDocx(p("First") + p("Second") + p("Last"));
    const split = {
      op: "insertBreak", block: "body/0",
      pageSetup: { breakType: "section", orientation: "landscape" },
    } as const;
    const saved = await reopen(discard(model, split), pkg);
    expect(saved.model.metadata.sections).toHaveLength(1);
    expect(saved.model.metadata.sectionPropertiesXml).not.toContain("landscape");
    const initial = await reopen(edit(model, split).model, pkg);
    const joined = discard(initial.model, {
      op: "removeBreak", block: "body/0", pageSetup: { breakType: "section" },
    });
    const again = await reopen(joined, initial.pkg);
    expect(again.model.metadata.sections?.map(section => section.startNodeIndex)).toEqual([0, 1]);
    expect(again.model.metadata.sectionPropertiesXml).toContain("landscape");
  });

  it.each(["footnote", "endnote"] as const)("keeps each %s definition with its reference", async kind => {
    const { model, pkg } = await loadDocx(p("First") + p("Last"));
    const insert = { op: "insertNote", block: "body/0", text: "Note body", note: { kind } } as const;
    const key = kind === "footnote" ? "footnotes" : "endnotes";
    const restored = await reopen(discard(model, insert), pkg);
    expect(restored.model.metadata[key] ?? []).toHaveLength(0);
    expect(restored.model.nodes[0]?.sourceXml).not.toContain(kind + "Reference");
    const initial = await reopen(edit(model, insert).model, pkg);
    const id = initial.model.metadata[key]![0]!.id;
    const removed = discard(initial.model, { op: "deleteNote", note: { kind, id } });
    expect(removed.metadata.deletedNoteIds?.[kind] ?? []).not.toContain(id);
    const saved = await reopen(removed, initial.pkg);
    expect(saved.model.metadata[key]).toMatchObject([{ id, text: "Note body" }]);
    expect(saved.model.nodes[0]?.sourceXml).toContain(kind + "Reference");
  });

  it.each(["reply", "resolve", "edit", "delete"] as const)(
    "discards a comment %s without rolling back another thread",
    async action => {
      const { model, pkg } = await loadDocx(p("First") + p("Second"));
      const added = edit(model,
        { op: "addComment", block: "body/0", text: "One" },
        { op: "addComment", block: "body/1", text: "Two" },
      );
      const initial = await reopen(added.model, pkg);
      const [a, b] = initial.model.metadata.comments!;
      const first = edit(initial.model, {
        op: "review", review: { action, commentId: a!.id },
        ...(action === "reply" || action === "edit" ? { text: "Discarded" } : {}),
      });
      expect(first.touched).toEqual([idAt(initial.model, 0)]);
      expect(diffDocxBlocks(initial.model, first.model).changed).toEqual(first.touched);
      const later = edit(first.model, {
        op: "review", review: { action: "edit", commentId: b!.id }, text: "Kept",
      });
      const restored = revertDocxBlocks(later.model, initial.model, first.touched);
      expect(diffDocxBlocks(initial.model, restored).changed).toEqual([idAt(initial.model, 1)]);
      const saved = await reopen(restored, initial.pkg);
      const comments = extractDocumentReviewSync(saved.model).comments;
      expect(comments).toHaveLength(2);
      expect(comments.find(c => c.id === a!.id)).toMatchObject({
        text: "One", targets: [{ nodeId: idAt(saved.model, 0) }],
      });
      expect(comments.find(c => c.id === a!.id)?.resolved).toBeFalsy();
      expect(comments.find(c => c.id === b!.id)?.text).toBe("Kept");
    }
  );
});
