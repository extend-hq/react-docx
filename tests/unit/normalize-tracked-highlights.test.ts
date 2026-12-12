import { expect, it } from "vitest";
import { normalizeDocModel, type DocModel } from "@extend-ai/react-docx-doc-model";
import { initWasm, wasmReviewReady } from "@extend-ai/react-docx-wasm";

it("normalizes prebuilt models before and during WASM startup without forcing initialization", async () => {
  const sourceXml =
    '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:r><w:rPr><w:rPrChange w:id="1" w:author="Editor"><w:rPr><w:highlight w:val="yellow"/>' +
    '</w:rPr></w:rPrChange></w:rPr><w:t>Text</w:t></w:r></w:p>';
  const model: DocModel = {
    nodes: [{
      type: "paragraph",
      sourceXml,
      children: [{ type: "text", text: "Text", style: { highlight: "yellow" } }],
      sourceRunProvenance: { runs: [{ style: { highlight: "yellow" } }] },
    }],
    metadata: { sourceParts: 1, warnings: [], headerSections: [], footerSections: [], paragraphStyles: [] },
  };

  expect(wasmReviewReady()).toBe(false);
  const cold = normalizeDocModel(model);
  expect(wasmReviewReady()).toBe(false);
  expect(cold.nodes).toEqual(model.nodes);

  const loading = initWasm();
  expect(normalizeDocModel(model).nodes).toEqual(cold.nodes);
  await loading;

  const [paragraph] = normalizeDocModel(cold).nodes;
  expect(paragraph).toMatchObject({
    sourceXml,
    children: [{ text: "Text", style: { highlight: undefined } }],
    sourceRunProvenance: { runs: [{ style: { highlight: undefined } }] },
  });
  expect(cold.nodes[0]).toMatchObject({ children: [{ style: { highlight: "yellow" } }] });
});
