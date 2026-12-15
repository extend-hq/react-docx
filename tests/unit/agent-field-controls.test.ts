import { describe, expect, it } from "vitest";
import {
  editControl,
  insertControl,
  readControl,
  removeControl,
} from "../../packages/agent/src/field-controls";
import { loadDocx, reopen, savedBody } from "./agent-fixtures";

const bold = "<w:rPr><w:b/></w:rPr>";
const result = (text: string) => `<w:r>${bold}<w:t>${text}</w:t></w:r>`;
const sdt = (props: string, body = result("old")) =>
  `<w:sdt><w:sdtPr>${props}</w:sdtPr><w:sdtContent>${body}</w:sdtContent></w:sdt>`;
const legacy = (code: string, options: string, text?: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="widget"/><w:enabled/>' +
  options +
  "</w:ffData></w:fldChar></w:r>" +
  `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>` +
  (text === undefined ? "" : '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + result(text)) +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';

async function roundtrip(controls: string[]) {
  const { model, pkg } = await loadDocx("<w:p>" + controls.join("") + "</w:p>");
  const opened = await reopen(model, pkg);
  const node = opened.model.nodes[0]!;
  if (node.type !== "paragraph") throw new Error("Expected a paragraph");
  return { children: node.children, xml: await savedBody(opened.model, opened.pkg) };
}

describe("native content controls", () => {
  it("creates editable controls with formatting and escaped values through a save", async () => {
    const controls = [
      insertControl({ kind: "text", tag: 'a&"b', title: "<label>" }, "Left & <right>", 1, bold),
      insertControl({ kind: "richText" }, "body", 2, ""),
      insertControl({ kind: "checkbox", checked: true }, undefined, 3, ""),
      insertControl({ kind: "date" }, "2028-02-29", 4, ""),
      insertControl({ kind: "dropdown", options: ["A", "B&C"] }, "B&C", 5, ""),
    ];
    const { children, xml } = await roundtrip(controls);
    expect(children).toMatchObject([
      {
        type: "form-field",
        fieldType: "text",
        value: "Left & <right>",
        style: { bold: true },
        tag: 'a&"b',
        title: "<label>",
        id: 1,
      },
      { type: "form-field", fieldType: "text", value: "body", id: 2 },
      { type: "form-field", fieldType: "checkbox", checked: true, id: 3 },
      { type: "form-field", fieldType: "date", value: "2028-02-29", id: 4 },
      { type: "form-field", fieldType: "dropdown", value: "B&C", id: 5 },
    ]);
    expect(xml).toContain('w:fullDate="2028-02-29T00:00:00Z"');
    expect(xml).toContain('w:lastValue="B&amp;C"');
    expect(xml).toContain('w14:checked w14:val="1"');
    expect(xml).toContain("<w:richText/>");
  });

  it("updates only the requested properties, clears placeholder mode and retains formatted runs", () => {
    const xml = sdt(
      '<w:alias w:val="old"/><w:id w:val="-9"/><w:showingPlcHdr/><w:richText/>',
      result("ab") + "<w:r><w:rPr><w:i/></w:rPr><w:t>c</w:t></w:r>"
    );
    const renamed = editControl(xml, { title: "new" }, undefined);
    expect(renamed).toBe(xml.replace('w:val="old"', 'w:val="new"'));
    const filled = editControl(renamed, { tag: "x'y" }, "a😊c\td\ne");
    expect(readControl(filled)).toEqual({
      kind: "richText",
      value: "a😊c\td\ne",
      title: "new",
      tag: "x'y",
      id: -9,
    });
    expect(filled).not.toContain("showingPlcHdr");
    expect(removeControl(filled, true)).toContain(
      '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">c</w:t><w:tab/>'
    );
    expect(removeControl(filled, false)).toBe("");
  });

  it("preserves custom checkbox symbols and dropdown stored values", async () => {
    const checkbox = sdt(
      '<w14:checkbox><w14:checkedState w14:val="2713"/><w14:uncheckedState w14:val="2610"/></w14:checkbox>',
      result("☐")
    );
    const menu = sdt(
      '<w:dropDownList><w:listItem w:displayText="Open" w:value="O"/><w:listItem w:displayText="Closed" w:value="C"/><w:lastValue w:val="O"/></w:dropDownList>',
      result("Open")
    );
    const checked = editControl(checkbox, { checked: true }, undefined);
    const selected = editControl(menu, {}, "C");
    expect(readControl(checked)).toMatchObject({ checked: true, value: "✓" });
    expect(checked).toContain(">✓</w:t>");
    expect(readControl(selected)).toMatchObject({ value: "Closed", options: ["Open", "Closed"] });
    const { xml, children } = await roundtrip([checked, selected]);
    expect(xml).toContain('w:lastValue="C"');
    expect(xml).not.toContain("<w:lastValue");
    expect(children).toMatchObject([
      { fieldType: "checkbox", checked: true, checkedSymbol: "✓" },
      { fieldType: "dropdown", value: "Closed", options: [{ value: "O" }, { value: "C" }] },
    ]);
  });

  it("selects a new default when replacing dropdown choices and clears a date", async () => {
    const menu = insertControl({ kind: "dropdown", options: ["One", "Two"] }, "Two", 1, "");
    const date = insertControl({ kind: "date" }, "2001-08-25", 2, "");
    const combo = sdt("<w:comboBox/>");
    const controls = [
      editControl(menu, { options: ["Three", "Four"] }, undefined),
      editControl(date, {}, ""),
      editControl(combo, {}, "outside the list"),
    ];
    const { xml, children } = await roundtrip(controls);
    expect(xml).not.toContain("w:fullDate");
    expect(xml).not.toContain("Two");
    expect(children).toMatchObject([
      { fieldType: "dropdown", value: "Three", options: [{ value: "Three" }, { value: "Four" }] },
      { fieldType: "date" },
      { fieldType: "dropdown", value: "outside the list" },
    ]);
  });

  it("fills plain multiline and implicit rich text controls", async () => {
    const plain = editControl(sdt("<w:text/>"), {}, "first\nsecond");
    expect(plain).toContain('w:multiLine="1"');
    expect((await roundtrip([plain])).children).toMatchObject([
      { fieldType: "text", value: "first\nsecond" },
    ]);
    const rich = editControl(sdt('<w:alias w:val="Caption"/>'), {}, "new");
    expect(readControl(rich)).toEqual({ kind: "richText", title: "Caption", value: "new" });
  });

  it("replaces a prompt without applying its placeholder style to the answer", async () => {
    const original = sdt(
      '<w:placeholder><w:docPart w:val="Prompt"/></w:placeholder><w:showingPlcHdr/><w:text/>',
      '<w:r><w:rPr><w:rStyle w:val="PlaceholderText"/><w:b/></w:rPr><w:t>Prompt</w:t></w:r>'
    );
    const { xml, children } = await roundtrip([editControl(original, {}, "Filled")]);
    expect(xml).not.toContain("PlaceholderText");
    expect(xml).not.toContain("showingPlcHdr");
    expect(children).toMatchObject([{ value: "Filled", placeholder: "Prompt", style: { bold: true } }]);
  });

  it("guards control boundaries, locks and bound values", () => {
    for (const xml of [
      sdt('<w:lock w:val="contentLocked"/><w:text/>'),
      sdt('<w:dataBinding w:xpath="item"/><w:text/>'),
      sdt("<w:richText/>", "<w:r><w:drawing/></w:r>"),
      sdt("<w:richText/>", '<w:bookmarkStart w:id="5"/>' + result("value")),
      sdt("<w:richText/>", "<w:ins>" + result("value") + "</w:ins>"),
      sdt("<w:richText/>", sdt("<w:text/>")),
    ]) {
      expect(() => editControl(xml, {}, "new")).toThrow();
      expect(() => removeControl(xml, false)).toThrow();
    }
    const protectedTag = sdt('<w:lock w:val="sdtLocked"/><w:text/>');
    expect(readControl(editControl(protectedTag, {}, "new"))?.value).toBe("new");
    expect(() => removeControl(protectedTag, true)).toThrow();
    expect(readControl("<w:sdt>")).toBeUndefined();
  });

  it("rejects invalid calendar dates, bad selections, control characters and mismatched inputs", () => {
    expect(() => insertControl({ kind: "date" }, "2027-02-29", 0, "")).toThrow();
    expect(() => insertControl({ kind: "dropdown", options: [] }, "a", 0, "")).toThrow();
    expect(() => insertControl({ kind: "dropdown", options: ["b"] }, "a", 0, "")).toThrow();
    expect(() => insertControl({ kind: "text", title: "\x00" }, "a", 0, "")).toThrow();
    expect(() => insertControl({ kind: "checkbox" }, "a", 0, "")).toThrow();
    expect(() => editControl(sdt("<w:text/>"), { checked: false }, undefined)).toThrow();
  });
});

describe("legacy fields", () => {
  it("fills text, checks a box and changes a dropdown while retaining settings", async () => {
    const text = legacy("FORMTEXT", '<w:textInput><w:maxLength w:val="4"/></w:textInput>', "old");
    const checkbox = legacy("FORMCHECKBOX", '<w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>');
    const menu = legacy(
      "FORMDROPDOWN",
      '<w:ddList><w:result w:val="0"/><w:listEntry w:val="A"/><w:listEntry w:val="B"/></w:ddList>',
      "A"
    );
    const controls = [
      editControl(text, {}, "new"),
      editControl(checkbox, { checked: true }, undefined),
      editControl(menu, {}, "B"),
    ];
    expect(readControl(controls[1]!)).toMatchObject({ kind: "checkbox", checked: true, title: "widget" });
    const { xml, children } = await roundtrip(controls);
    expect(children).toMatchObject([
      {
        sourceKind: "legacy",
        value: "new",
        style: { bold: true },
        widget: { name: "widget", text: { maxLength: 4 } },
      },
      {
        sourceKind: "legacy",
        checked: true,
        widget: { checkbox: { defaultChecked: false, sizeMode: "auto" } },
      },
      { sourceKind: "legacy", value: "B" },
    ]);
    expect(xml).toContain('<w:result w:val="1"/>');
    expect(removeControl(controls[0]!, true)).toContain(">new</w:t>");
    expect(() => editControl(text, {}, "too long")).toThrow();
    expect(() => editControl(text.replace("<w:enabled/>", '<w:enabled w:val="0"/>'), {}, "new")).toThrow();
  });

  it("guards automatic inputs and honors numeric restrictions and defaults", () => {
    const automatic = legacy("FORMTEXT", '<w:textInput><w:type w:val="calculated"/></w:textInput>', "old");
    const numeric = legacy(
      "FORMTEXT",
      '<w:textInput><w:type w:val="number"/><w:default w:val="12"/></w:textInput>'
    );
    expect(() => editControl(automatic, {}, "new")).toThrow();
    expect(() => editControl(numeric, {}, "wrong")).toThrow();
    expect(readControl(numeric)?.value).toBe("12");
    expect(readControl(editControl(numeric, {}, "25"))?.value).toBe("25");
    expect(removeControl(numeric, true)).toContain(">12</w:t>");
  });
});
