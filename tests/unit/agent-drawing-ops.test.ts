import { describe, expect, it } from "vitest";
import type { DocModel, ImageRunNode, ParagraphNode } from "@extend-ai/react-docx-doc-model";
import { applyDocxOps } from "../../packages/agent/src/apply";
import { indexDocxBlocks } from "../../packages/agent/src/blocks";
import { drawingKind } from "../../packages/agent/src/drawing-preview";
import { idAt, loadDocx, p, reopen, savedBody, table } from "./agent-fixtures";

const chart = {
  chartType: "column", title: "Regions & territories", categories: ["East", "West"],
  series: [{ name: "Total", values: [1.5, 4] }],
};
function apply(model: DocModel, ...ops: unknown[]): DocModel {
  const result = applyDocxOps(model, ops);
  if (!result.ok) throw new Error(result.error.message);
  return result.model;
}
function images(model: DocModel): ImageRunNode[] {
  return (model.nodes[0]! as ParagraphNode).children.filter(c => c.type === "image");
}
function insert(block: string, drawing: object) {
  return { op: "insertDrawing", block, drawing };
}

describe("native drawing edits", () => {
  it("renders a styled story with adjacent shapes, formulas and editable chart parts", async () => {
    const { model, pkg } = await loadDocx(p("Before after"));
    const block = idAt(model, 0);
    const next = apply(model,
      insert(block, { kind: "equation", equation: "x_1^2=\\frac{1}{\\sqrt{3}}", offset: 7 }),
      insert(block, { kind: "textBox", text: "First & <second>\nThird", fill: "#DDEEFF", stroke: "#123456", bold: true, align: "right", widthPx: 180 }),
      insert(block, { kind: "shape", preset: "ellipse", rotation: 20, alt: 'A & "B"', wrap: "square", xPx: 14, yPx: 25 }),
      insert(block, { kind: "chart", chart }),
    );
    expect(images(model)).toHaveLength(0);
    expect(images(next).map(drawingKind)).toEqual(["equation", "textBox", "shape", "chart"]);
    expect(images(next)[3]!.src).toMatch(/^data:image\/svg/);
    const body = await savedBody(next, pkg);
    expect(body).toContain('<a:xfrm rot="1200000">');
    expect(body).toContain("<m:sSubSup>");
    expect(body).toContain("<m:rad>");
    expect(body).toContain("<m:f>");
    expect(body).toContain("First &amp; &lt;second&gt;");
    const saved = await reopen(next, pkg);
    const [formula, box, shape, plot] = images(saved.model);
    expect(formula!.mathMl).toContain("<mfrac>");
    expect(box!.widthPx).toBe(180);
    expect(box!.contentNodes).toHaveLength(2);
    expect(box!.contentNodes![0]).toMatchObject({ children: [{ text: "First & <second>", style: { bold: true } }] });
    expect(shape).toMatchObject({ alt: 'A & "B"', floating: { wrapType: "square", xPx: 14, yPx: 25 } });
    expect(plot!.chartData?.title).toBe(chart.title);
    expect(saved.pkg.parts.get(plot!.chartPartName!)!.content).toContain("<c:barChart>");
    expect([...saved.pkg.binaryAssets.keys()].some(k => k.endsWith(".xlsx"))).toBe(true);
    const later = await reopen(saved.model, saved.pkg);
    expect(images(later.model).map(drawingKind)).toEqual(["equation", "textBox", "shape", "chart"]);
  });

  it("replaces or deletes a precise object after reopening and preserves neighboring content", async () => {
    const { model, pkg } = await loadDocx('<w:p><w:bookmarkStart w:name="here" w:id="1"/><w:r><w:t>Keep</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>');
    const block = idAt(model, 0);
    const before = apply(model,
      insert(block, { kind: "shape", preset: "diamond" }),
      insert(block, { kind: "textBox", text: "Original", stroke: "#223344" }),
      insert(block, { kind: "chart", chart }),
    );
    const opened = await reopen(before, pkg);
    const id = idAt(opened.model, 0);
    const changed = apply(opened.model,
      { op: "replaceDrawing", block: id, drawing: { index: 3, kind: "chart", chart: { ...chart, chartType: "line", title: "Revised" } } },
      { op: "replaceDrawing", block: id, drawing: { index: 2, kind: "equation", equation: "π < 4" } },
      { op: "deleteDrawing", block: id, drawing: { index: 2 } },
    );
    const body = await savedBody(changed, opened.pkg);
    expect(body).toContain('w:name="here"');
    expect(body).toContain('prst="diamond"');
    expect(body).not.toContain("Original");
    expect(body).not.toContain("<m:oMath");
    const final = await reopen(changed, opened.pkg);
    expect(images(final.model).map(drawingKind)).toEqual(["shape", "chart"]);
    expect(images(final.model)[1]!.chartData!.title).toBe("Revised");
  });

  it("inserts inside a table cell while keeping the enclosing table", async () => {
    const { model, pkg } = await loadDocx(table([["One", "Two"]]));
    const target = indexDocxBlocks(model).entries.at(-1)!;
    const next = apply(model, insert(target.id, { kind: "textBox", text: "Inside" }));
    const body = await savedBody(next, pkg);
    expect(body.indexOf("Inside")).toBeGreaterThan(body.indexOf("Two"));
    const result = await reopen(next, pkg);
    expect(indexDocxBlocks(result.model, "textBox").entries).toHaveLength(1);
  });

  it("retains native objects while rebuilding a paragraph around a picture", async () => {
    const { model, pkg } = await loadDocx(p("Live"));
    const block = idAt(model, 0);
    const dataBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
    const next = apply(model,
      insert(block, { kind: "chart", chart }),
      insert(block, { kind: "equation", equation: "x^2" }),
      { op: "insertImage", block, image: { dataBase64 } },
      insert(block, { kind: "shape", preset: "roundRect" }),
      insert(block, { kind: "textBox", text: "Editable" }),
    );
    const { model: saved } = await reopen(next, pkg);
    expect(images(saved).map(drawingKind)).toEqual(["chart", "equation", undefined, "shape", "textBox"]);
    expect(images(saved)[0]!.chartData!.title).toBe(chart.title);
  });

  it("edits a newly inserted text box through its own story", async () => {
    const { model, pkg } = await loadDocx(p("Keep"));
    const next = apply(model, insert(idAt(model, 0), { kind: "textBox", text: "Initial" }));
    const block = indexDocxBlocks(next, "textBox").entries[0]!.id;
    const edited = apply(next, { op: "replaceText", block, find: "Initial", replace: "Changed" });
    const { model: saved } = await reopen(edited, pkg);
    expect(images(saved)[0]!.contentNodes![0]).toMatchObject({ children: [{ text: "Changed" }] });
  });

  it("formats imported native shapes and charts without rewriting their content", async () => {
    const { model, pkg } = await loadDocx(p("Hello"));
    const block = idAt(model, 0);
    const next = apply(model,
      insert(block, { kind: "textBox", text: "Unchanged", italic: true, stroke: "#113344" }),
      insert(block, { kind: "chart", chart }),
    );
    const opened = await reopen(next, pkg);
    const [before, plot] = images(opened.model);
    expect(before!.paintBounds).toBeDefined();
    const size = (index: number, drawing: object) => ({
      op: "formatDrawing", block: idAt(opened.model, 0), drawing: { index, ...drawing },
    });
    const result = apply(opened.model,
      size(1, { widthPx: 220, heightPx: 100, alt: 'Q & "A"', rotation: 15, fill: "#FEDCBA", strokeWidthPt: 2, wrap: "square", xPx: 10, yPx: 20 }),
      size(2, { widthPx: 400, heightPx: 240, wrap: "behindText", xPx: 12 }),
      size(2, { yPx: 35 }),
    );
    const saved = await reopen(result, opened.pkg);
    const [box, chartImage] = images(saved.model);
    expect(box).toMatchObject({ widthPx: 220, heightPx: 100, alt: 'Q & "A"', floating: { wrapType: "square", xPx: 10, yPx: 20 } });
    expect(box!.sourceXml).toContain('val="FEDCBA"');
    expect(box!.sourceXml).toContain('rot="900000"');
    expect(box!.sourceXml).toContain('w="25400"');
    expect(box!.contentNodes![0]!.sourceXml).toBe(before!.contentNodes![0]!.sourceXml);
    expect(chartImage).toMatchObject({
      widthPx: 400, heightPx: 240, chartPartName: plot!.chartPartName, chartData: plot!.chartData,
      floating: { behindDocument: true, xPx: 12, yPx: 35 },
    });
    expect(saved.pkg.parts.get(plot!.chartPartName!)!.content).toBe(opened.pkg.parts.get(plot!.chartPartName!)!.content);
    const inline = apply(result, size(2, { wrap: "inline" }), size(1, { wrap: "inline", stroke: "none" }));
    const body = await savedBody(inline, opened.pkg);
    expect(body).not.toContain("<wp:anchor");
    expect(body).not.toContain("<wp:position");
    expect((await reopen(inline, opened.pkg)).model.nodes[0]).toMatchObject({ type: "paragraph" });
  });

  it("rejects raw markup, malformed formulas and numeric or enum injection", async () => {
    const { model } = await loadDocx(p("Text"));
    const block = idAt(model, 0);
    for (const drawing of [
      { kind: "equation", equation: "\\frac{1}" },
      { kind: "equation", equation: "2^" },
      { kind: "shape", preset: 'rect" onload="' },
      { kind: "shape", preset: "rect", fill: 'FFFFFF">' },
      { kind: "textBox", text: "a\u0000b" },
      { kind: "textBox", text: "ok", sourceXml: "<w:p/>" },
      { kind: "chart", chart: { ...chart, categories: ["A"] } },
      { kind: "chart", chart, widthPx: Infinity },
    ]) {
      expect(applyDocxOps(model, [insert(block, drawing)])).toMatchObject({ ok: false, error: { code: "invalid_op" } });
    }
    expect(applyDocxOps(model, [{ op: "deleteDrawing", block, drawing: { index: 1 } }])).toMatchObject({ ok: false });
  });
});
