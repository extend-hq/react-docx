import { expect, it } from "vitest";
import { applyDocxOps } from "@extend-ai/react-docx-agent";
import { loadDocx, reopen } from "./agent-fixtures";

it("edits a contents label without overwriting the page field", async () => {
  const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Target </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const { model, pkg } = await loadDocx('<w:p><w:hyperlink w:anchor="_Target"><w:r><w:t>Old title</w:t></w:r><w:r><w:tab/></w:r>' + field + '</w:hyperlink></w:p>');
  const result = applyDocxOps(model, [{ op: "replaceText", block: "body/0", find: "Old", replace: "New & revised" }]);
  if (!result.ok) throw Error(result.error.message);
  const saved = await reopen(result.model, pkg);
  const xml = saved.pkg.parts.get("word/document.xml")!.content;
  expect(xml).toContain("New &amp; revised title");
  expect(xml).toContain(field);
  expect(applyDocxOps(model, [{ op: "replaceText", block: "body/0", find: "7", replace: "8" }]).ok).toBe(false);
});
