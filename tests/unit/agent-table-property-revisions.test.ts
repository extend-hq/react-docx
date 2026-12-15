import { describe, expect, it } from "vitest";
import { createDocxAgent, openDocxAgentDocument } from "@extend-ai/react-docx/agent";
import { extractDocumentReview } from "@extend-ai/react-docx-doc-model";
import { packageToArrayBuffer } from "@extend-ai/react-docx-ooxml-core";
import { reviseTable, revisionWriter } from "../../packages/agent/src/revision-xml";
import { loadDocx, reopen, table } from "./agent-fixtures";

const plain = table([["one", "two"], ["three", "four"]]);

async function track(before: string, after: string) {
  const { model } = await loadDocx(before);
  const original = model.nodes[0]!;
  if (original.type !== "table") throw new Error("Missing table");
  return reviseTable(before, after, revisionWriter([before], { author: "Editor" }), original, original);
}

describe("Word table property revisions", () => {
  it.each(["apply", "propose"] as const)("round-trips mixed styles in %s mode", async (edits) => {
    const { pkg } = await loadDocx(plain);
    const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const initial = store.getModel();
    const agent = createDocxAgent(store, { edits, trackChanges: { author: "Editor" } });
    const block = "body/0";
    const result = await agent.callTool("docx_edit", {
      ops: [
        { op: "formatTable", block, table: { alignment: "center" } },
        { op: "formatTableRows", block, range: "r1", table: { isHeader: true } },
        { op: "formatTableColumns", block, range: "c2", table: { widthTwips: 4200 } },
        { op: "setTableCellStyle", block, range: "r1c2", table: { verticalAlign: "bottom" } },
      ],
    });
    expect(result.isError, result.content[0]!.text).toBeFalsy();
    expect(result.structuredContent?.refused).toEqual([]);
    const reopened = await openDocxAgentDocument(await store.getDocxBytes());
    const model = reopened.getModel();
    const node = model.nodes[0]!;
    expect(node).toMatchObject({ style: { alignment: "center", columnWidthsTwips: [3000, 4200] } });
    if (node.type !== "table") throw new Error("Missing table");
    expect(node.rows[0]!.style?.isHeader).toBe(true);
    expect(node.rows[0]!.cells[1]!.style?.verticalAlign).toBe("bottom");
    const { revisions } = await extractDocumentReview(model);
    expect(new Set(revisions.map((r) => r.scope))).toEqual(
      new Set(["table", "table_grid", "table_row", "table_cell"])
    );
    expect(node.sourceXml?.match(/<w:tcPrChange /g)).toHaveLength(2);
    if (edits === "propose") {
      expect(store.getModel()).toBe(initial);
      expect(agent.getProposal()!.accept().ok).toBe(true);
      expect((await extractDocumentReview(store.getModel())).revisions).toHaveLength(0);
    }
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(initial);
  });

  it("saves one prior state per changed property set", async () => {
    const before = plain
      .replace("</w:tblPr>", '<w:jc w:val="left"/></w:tblPr>')
      .replace("<w:tr>", '<w:tr><w:trPr><w:trHeight w:val="200"/></w:trPr>')
      .replace("</w:tcPr>", '<w:vAlign w:val="bottom"/></w:tcPr>');
    const after = before
      .replace('w:val="left"', 'w:val="right"')
      .replace('w:val="200"', 'w:val="250"')
      .replace('w:val="bottom"', 'w:val="top"')
      .replace('w:gridCol w:w="3000"', 'w:gridCol w:w="3100"')
      .replace("one", "changed");
    const saved = await track(before, after);
    const { model, pkg } = await loadDocx(saved);
    const reopened = await reopen(model, pkg);
    const node = reopened.model.nodes[0]!;
    expect(node.sourceXml).toBe(saved);
    expect(saved).toMatch(/<w:tblPrChange [^>]+w:author="Editor"[^>]*><w:tblPr><w:tblW [^>]+\/><w:jc w:val="left"/);
    expect(saved).toMatch(/<w:tblGridChange w:id="\d+"><w:tblGrid>(?:<w:gridCol w:w="3000"\/>){2}/);
    expect(saved).toMatch(/<w:trPrChange [^>]+><w:trPr><w:trHeight w:val="200"/);
    expect(saved).toMatch(/<w:tcPrChange [^>]+><w:tcPr><w:tcW [^>]+\/><w:vAlign w:val="bottom"/);
    expect(node).toMatchObject({ style: { alignment: "right", columnWidthsTwips: [3100, 3000] } });
    if (node.type !== "table") throw new Error("Missing table");
    expect(node.rows[0]!.style?.heightTwips).toBe(250);
    expect(node.rows[0]!.cells[0]!.style?.verticalAlign).toBe("top");
    const { revisions } = await extractDocumentReview(reopened.model);
    expect(revisions.map((r) => r.scope)).toEqual([
      "table", "table_grid", "table_row", "table_cell", "text", "text",
    ]);
    expect(new Set(revisions.map((r) => r.sourceId)).size).toBe(revisions.length);
  });

  it("tracks previously unset properties inside a nested table", async () => {
    const inner = table([["nested"]]);
    const before = plain.replace("<w:p>", inner + "<w:p>");
    const changed = inner
      .replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>")
      .replace("</w:tblPr>", '<w:jc w:val="center"/></w:tblPr>');
    const saved = await track(before, before.replace(inner, changed));
    expect(saved.match(/<w:tblPrChange /g)).toHaveLength(1);
    expect(saved).toMatch(/<w:trPr><w:tblHeader\/><w:trPrChange [^>]+><w:trPr><\/w:trPr>/);
    expect(saved.indexOf("<w:tblPrChange ")).toBeGreaterThan(saved.lastIndexOf("<w:tbl>"));
  });

  it("keeps row insertion marks separate from row property revisions", async () => {
    const insertion = '<w:ins w:id="9" w:author="Existing"/>';
    const before = plain.replace("<w:tr>", "<w:tr><w:trPr>" + insertion + "</w:trPr>");
    const after = before.replace(insertion, "<w:cantSplit/>" + insertion);
    const saved = await track(before, after);
    expect(saved).toContain(insertion + '<w:trPrChange w:id="10"');
    expect(saved.match(/<w:ins /g)).toHaveLength(1);
    await expect(track(before, after.replace(insertion, ""))).rejects.toThrow("pending row or cell");
  });

  it("preserves unrelated pending revisions and refuses overlapping property edits", async () => {
    const pending = '<w:trPrChange w:id="40" w:author="Existing"><w:trPr/></w:trPrChange>';
    const before = plain.replace("<w:tr>", "<w:tr><w:trPr>" + pending + "</w:trPr>");
    const after = before.replace("</w:tcPr>", "<w:noWrap/></w:tcPr>");
    const saved = await track(before, after);
    expect(saved).toContain(pending);
    expect(saved).toContain('<w:tcPrChange w:id="41"');
    await expect(track(before, after.replace(pending, "<w:cantSplit/>" + pending)))
      .rejects.toThrow("existing table formatting revision");
  });
});
