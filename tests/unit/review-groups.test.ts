import { describe, expect, it } from "vitest";
import { groupTrackedChanges, type DocxTrackedChange } from "@extend-ai/react-docx";

function revision(
  nodeIndex: number,
  scope: "paragraph_mark" | "text",
  kind: "insertion" | "deletion" = "insertion"
): DocxTrackedChange {
  const id = `${nodeIndex}-${scope}-${kind}`;
  return {
    id,
    nodeIndex,
    kind,
    location: { kind: "paragraph", nodeIndex },
    documentLoadNonce: 1,
    sourceFingerprint: id,
    author: "A",
    date: "2026-01-01T00:00:00Z",
    revision: { id, kind, scope, sourceRefs: [] },
  };
}

describe("paragraph revision groups", () => {
  it("pairs trailing breaks with appended paragraphs after a rewrite", () => {
    const deletion = revision(0, "text", "deletion");
    const replacement = revision(0, "text");
    const firstBreak = revision(0, "paragraph_mark");
    const first = revision(1, "text");
    const secondBreak = revision(1, "paragraph_mark");
    const second = revision(2, "text");
    expect(groupTrackedChanges([firstBreak, deletion, replacement, secondBreak, first, second])).toEqual([
      [deletion], [replacement], [first, firstBreak], [second, secondBreak],
    ]);
  });

  it("keeps independent breaks, edits and reviewers separate", () => {
    const mark = revision(1, "paragraph_mark", "deletion");
    const text = revision(1, "text", "deletion");
    expect(groupTrackedChanges([mark, text])).toEqual([[text, mark]]);
    for (const other of [
      { ...text, author: "B" },
      { ...text, date: "2026-02-01T00:00:00Z" },
      revision(1, "text"),
      revision(3, "text", "deletion"),
      revision(2, "paragraph_mark", "deletion"),
    ]) {
      expect(groupTrackedChanges([mark, other])).toEqual([[mark], [other]]);
    }
    const local = { ...text, id: "local" };
    expect(groupTrackedChanges([mark, text, local])).toEqual([[mark], [text], [local]]);
  });
});
