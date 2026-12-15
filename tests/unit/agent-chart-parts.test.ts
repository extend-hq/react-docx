import { describe, expect, it } from "vitest";
import { buildDocModel, type ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { applyDocxOps } from "../../packages/agent/src/apply";
import {
  drawingChartData,
  withDrawingParts,
  type DrawingChart,
} from "../../packages/serializer/src/drawing-parts";
import { idAt, loadDocx, p, reopen } from "./agent-fixtures";

const name = "word/charts/chartAgent12.xml";
const embedded = "word/embeddings/chartAgent12.xlsx";
const input: DrawingChart = {
  title: "<Totals & change>",
  chartType: "column",
  categories: ["A & B", "=2+3"],
  series: [{ name: "First", values: [1, 3.5] }],
};

async function fixture(chart: DrawingChart = input) {
  const ns = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const { model, pkg } = await loadDocx(
    `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5000000" cy="3000000"/><wp:docPr id="12" name="Chart"/>` +
    `<a:graphic><a:graphicData uri="${ns}"><c:chart xmlns:c="${ns}" r:id="rIdAgentChart12"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  );
  const p = model.nodes[0] as ParagraphNode;
  p.children = [{ type: "image", chartPartName: name, chartData: drawingChartData(chart) }];
  return { model, pkg };
}

describe("native drawing chart parts", () => {
  it.each(["column", "bar", "line", "area", "pie", "doughnut"] as const)(
    "preserves %s chart data, editable worksheet and live previews",
    async (chartType) => {
      const { model, pkg } = await fixture({ ...input, chartType });
      const seeded = withDrawingParts(model, pkg)!;
      expect(pkg.parts.has(name)).toBe(false);
      expect(pkg.binaryAssets.has(embedded)).toBe(false);
      expect(withDrawingParts(model, seeded)).toEqual(seeded);
      const loaded = await buildDocModel(seeded);
      expect(withDrawingParts(loaded, seeded)).toBe(seeded);
      const result = await reopen(loaded, seeded);
      const image = (result.model.nodes[0] as ParagraphNode).children[0];
      expect(image).toMatchObject({
        type: "image",
        src: expect.stringMatching(/^data:image\/svg\+xml/),
        chartPartName: name,
        chartData: {
          title: input.title,
          series: [{
            chartType: chartType === "column" ? "bar" : chartType,
            name: "First",
            points: [
              { index: 0, categories: [{ level: 0, label: "A & B" }], value: "1" },
              { index: 1, categories: [{ level: 0, label: "=2+3" }], value: "3.5" },
            ],
          }],
        },
      });
      const content = result.pkg.parts.get(name)!.content;
      expect(content).toContain("<a:srgbClr");
      if (chartType === "pie" || chartType === "doughnut")
        expect(content).toContain("<c:manualLayout>");
      else expect(content).toContain('<c:tickLblPos val="nextTo"/>');
      if (chartType === "column" || chartType === "bar")
        expect(content).toContain(`<c:barDir val="${chartType === "bar" ? "bar" : "col"}"/>`);
      expect(content).toContain("<c:f>Data!$B$2:$B$3</c:f>");
      expect(result.pkg.parts.get("word/charts/_rels/chartAgent12.xml.rels")!.content)
        .toContain('Target="../embeddings/chartAgent12.xlsx"');
      expect(result.pkg.parts.get("[Content_Types].xml")!.content).toContain("drawingml.chart+xml");
      const bytes = result.pkg.binaryAssets.get(embedded)!;
      const book = await parseDocx(Uint8Array.from(bytes).buffer);
      const xml = book.parts.get("xl/worksheets/sheet1.xml")!.content;
      expect(xml).toContain('<c r="B3"><v>3.5</v></c>');
      expect(xml).toContain("A &amp; B");
      expect(xml).toContain(">=2+3</t>");
      expect(xml).not.toContain("<f>");
    }
  );

  it("keeps owner relationships local and rejects collisions", async () => {
    const { model, pkg } = await fixture();
    model.metadata.headerSections = [{ partName: "word/header2.xml", nodes: model.nodes }];
    model.nodes = [];
    const result = withDrawingParts(model, pkg)!;
    expect(result.parts.get("word/_rels/header2.xml.rels")!.content).toContain("rIdAgentChart12");
    expect(result.parts.get("word/_rels/document.xml.rels")!.content).not.toContain("rIdAgentChart12");
    pkg.parts.set(name, { name, content: "<other/>" });
    expect(() => withDrawingParts(model, pkg)).toThrow(/already in use/);
  });

  it("keeps data editable when deleting and inserting again after reopen", async () => {
    let doc = await loadDocx(p("Before"));
    for (const action of ["insertDrawing", "deleteDrawing", "insertDrawing"] as const) {
      const edit = applyDocxOps(doc.model, [{
        op: action,
        block: idAt(doc.model, 0),
        drawing: action === "deleteDrawing" ? { index: 1 } : { kind: "chart", chart: input },
      }]);
      if (!edit.ok) throw new Error(edit.error.message);
      doc = await reopen(edit.model, doc.pkg);
      const paragraph = doc.model.nodes[0] as ParagraphNode;
      const charts = paragraph.children.filter(c => c.type === "image");
      if (action === "deleteDrawing") expect(charts).toHaveLength(0);
      else {
        expect(charts).toHaveLength(1);
        expect(charts[0].chartData?.title).toBe(input.title);
        const workbook = charts[0].chartPartName!.replace("/charts/", "/embeddings/").replace(".xml", ".xlsx");
        expect(doc.pkg.binaryAssets.get(workbook)?.length).toBeGreaterThan(0);
      }
    }
  });

  it("rejects unrepresentable chart data", () => {
    for (const invalid of [
      { chartType: "bar><c:chart" },
      { sourceXml: "<c:chart/>" },
      { series: [{ name: "S", values: [1, 2], url: "unsafe" }] },
      { categories: ["A"] },
      { title: "\u0000" },
      { series: [{ name: "S", values: [1, NaN] }] },
      { chartType: "pie", series: [input.series[0], input.series[0]] },
    ]) expect(() => drawingChartData({ ...input, ...invalid } as DrawingChart)).toThrow();
  });
});
