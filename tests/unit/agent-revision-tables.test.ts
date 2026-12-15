import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxAgent,
  findInDocx,
  openDocxAgentDocument,
  readDocx,
  resolveDocxInsertionConflict,
  type DocxOpError,
} from "@extend-ai/react-docx/agent";
import {
  packageToArrayBuffer,
  parseDocx,
} from "@extend-ai/react-docx-ooxml-core";
import { loadDocx, p, table } from "./agent-fixtures";

const inserted =
  '<w:ins w:id="5" w:author="A"><w:r><w:t>June</w:t></w:r></w:ins>';
const deleted =
  '<w:del w:id="6" w:author="B"><w:r><w:delText>old</w:delText></w:r></w:del>';
const earlier =
  '<w:ins w:id="8" w:author="B"><w:r><w:t>Due </w:t></w:r></w:ins>';
const header = ["Service", "Date"];
const grid = (xml: string) =>
  xml.replace('<w:gridCol w:w="3000"/>', '<w:gridCol w:w="4200"/>');
const first = grid(table([header, ["Setup", "May"]]));
const second = grid(
  table([
    header,
    [
      '<w:p><w:r><w:rPr><w:i/><w:sz w:val="19"/></w:rPr><w:t>Support</w:t></w:r>' +
        deleted +
        "</w:p>",
      "<w:p>" + earlier + inserted + "<w:r><w:t> 2026</w:t></w:r></w:p>",
    ],
  ])
).replace("<w:tr>", '<w:tr><w:trPr><w:del w:id="7" w:author="B"/></w:trPr>');
const body =
  first +
  "<w:p>" +
  deleted.replace('id="6"', 'id="4"') +
  "</w:p>" +
  second +
  p("End");

async function open() {
  const { pkg } = await loadDocx(body);
  const store = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
  const read = () => readDocx(store.getModel(), { formatting: true }).blocks;
  const cells = read().filter((b) => b.cell);
  const xml = async () =>
    (await parseDocx(await store.getDocxBytes())).parts.get(
      "word/document.xml"
    )!.content;
  return { store, read, xml, cells };
}

describe("editing tables with earlier Word revisions", () => {
  it("links split tables with matching deleted headings only across invisible content", async () => {
    const { read, store } = await open();
    const [a, b] = read().filter((block) => block.type === "table");
    expect(a.continuedBy).toBe(b.id);
    expect(b.continues).toBe(a.id);
    expect(b.rows).toBe(1);
    expect(findInDocx(store.getModel(), "June").matches[0]).toMatchObject({
      cell: { table: b.id, row: 1, column: 2 },
      continues: a.id,
    });
    for (const content of [
      first + p("Next group") + second,
      first + second.replace("Service", "Product"),
      first + second.replace("4200", "4500"),
      first + first,
    ]) {
      const { model } = await loadDocx(content);
      expect(readDocx(model).text).not.toContain("continues=");
    }
  });

  it("patches just the year after an insertion without changing its author or text", async () => {
    const { store, xml, cells } = await open();
    const result = await createDocxAgent(store).callTool("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block: cells[5].id,
          find: " 2026",
          replace: " 2027",
        },
      ],
    });
    expect(result.isError).not.toBe(true);
    const saved = await xml();
    expect(saved).toContain(inserted);
    expect(saved).toContain(earlier);
    expect(saved).toContain(" 2027");
    expect(saved).toContain(deleted);
  });

  it.each(["direct", "propose", "track"])(
    "keeps the layout and resolves only the overlapping insertion in %s mode",
    async (mode) => {
      const { store, xml, cells } = await open();
      const options = {
        trackChanges: mode === "track",
        edits: mode === "propose" ? ("propose" as const) : ("apply" as const),
      };
      const original = await xml();
      const hidden = '<w:del w:id="7" w:author="B"/>';
      expect(original).toContain(hidden);
      const agent = createDocxAgent(store, options);
      const result = await agent.callTool("docx_edit", {
        ops: [
          { op: "setText", block: cells[0].id, text: "Servicio" },
          { op: "setText", block: cells[4].id, text: "Asistencia" },
          {
            op: "replaceText",
            block: cells[5].id,
            find: "June",
            replace: "junio",
          },
        ],
      });
      expect(result.structuredContent?.refused).toMatchObject([
        { index: 2, insertions: [{ id: "5", text: "June" }] },
      ]);
      expect(await xml()).toContain(inserted);
      const [conflict] = result.structuredContent!
        .refused as Required<DocxOpError>[];
      const resolved = resolveDocxInsertionConflict(store, conflict, options);
      expect(resolved).toBeDefined();
      expect(
        resolveDocxInsertionConflict(store, conflict, options)
      ).toBeUndefined();
      const saved = await xml();
      expect(saved).toContain(earlier);
      expect(saved).toContain(deleted);
      expect(saved).toContain(hidden);
      expect(saved).not.toContain(inserted);
      expect(saved.match(/<w:tbl>/g)).toHaveLength(2);
      expect(saved.match(/<w:tr>/g)).toHaveLength(4);
      expect(saved.match(/<w:gridCol w:w="4200"/g)).toHaveLength(2);
      if (mode === "direct")
        expect(saved).not.toContain('w:author="Assistant"');
      else expect(saved).toContain('w:author="Assistant"');
      const reopened = await openDocxAgentDocument(await store.getDocxBytes());
      const after = readDocx(reopened.getModel(), {
        formatting: true,
      }).blocks.filter((b) => b.cell);
      expect(after.map((b) => b.text)).toEqual([
        "Servicio",
        "Date",
        "Setup",
        "May",
        "Asistencia",
        "Due junio 2026",
      ]);
      expect(after[4].formatting).toContain("italic=true");
      expect(after[4].formatting).toContain("fontSizePt=9.5");
      if (mode === "propose") {
        expect(resolved?.proposal?.ops).toHaveLength(3);
        expect(createDocxAgent(store, options).getProposal()).toBe(
          resolved?.proposal
        );
        expect(resolved?.proposal?.accept().ok).toBe(true);
        expect(await xml()).not.toContain('w:author="Assistant"');
      }
    }
  );

  it("blocks a protected table replacement even in a partially applied batch", async () => {
    const { store, read } = await open();
    const id = read().find((b) => b.continues)!.id;
    const model = store.getModel();
    for (const ops of [
      [
        { op: "insertHtml", after: id, rich: { html: "<table><tr><td>New</td></tr></table>" } },
        { op: "deleteBlock", block: id },
      ],
      [
        { op: "deleteBlock", block: id },
        { op: "insertOoxml", before: id, rich: { ooxml: "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>" } },
      ],
      [
        { op: "insertTable", after: id, rows: [["New"]] },
        { op: "deleteBlock", block: id },
      ],
      [
        { op: "deleteBlock", block: id },
        { op: "insertTable", before: id, rows: [["New"]] },
      ],
      [
        { op: "deleteBlock", block: id },
        {
          op: "insertTable",
          after: read().find((b) => b.text === "")!.id,
          rows: [["New"]],
        },
      ],
    ]) {
      const outcome = applyDocxOps(model, ops, { onRefusal: "skip" });
      expect(outcome).toMatchObject({
        ok: true,
        refused: [{ code: "protected_content" }, { code: "protected_content" }],
      });
      expect(outcome.ok && outcome.model).toBe(model);
    }
  });

  it("keeps protected table replacement checks across untracked edits", async () => {
    const { store, read } = await open();
    const id = read().find(b => b.continues)!.id;
    const agent = createDocxAgent(store, { trackChanges: true });
    const result = await agent.callTool("docx_edit", { ops: [
      { op: "deleteBlock", block: id },
      { op: "setPageSetup", block: id, pageSetup: { columns: 2 } },
      { op: "insertTable", before: id, rows: [["New"]] },
    ] });
    expect(result.structuredContent).toMatchObject({
      results: [{ index: 1, untracked: true }],
      refused: [{ index: 0, code: "protected_content" }, { index: 2, code: "protected_content" }],
    });
  });

  it("retains the font and weight of a title following a tab", async () => {
    const { pkg } = await loadDocx(
      '<w:p><w:r><w:tab/></w:r><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>Annual Report</w:t></w:r></w:p>'
    );
    const doc = await openDocxAgentDocument(await packageToArrayBuffer(pkg));
    const block = readDocx(doc.getModel()).blocks[0].id;
    const response = await createDocxAgent(doc).callTool("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block,
          find: "Annual Report",
          replace: "Quarterly Summary",
        },
      ],
    });
    expect(response.isError).not.toBe(true);
    const reopened = await openDocxAgentDocument(await doc.getDocxBytes());
    const title = reopened.getModel().nodes[0];
    expect(title.type === "paragraph" && title.children).toMatchObject([
      { text: "\t" },
      { text: "Quarterly Summary", style: { bold: true, fontSizePt: 14 } },
    ]);
  });
});
