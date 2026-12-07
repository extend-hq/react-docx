import { describe, expect, it } from "vitest";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { buildDocModel } from "@extend-ai/react-docx-doc-model";
import { parseDocx } from "@extend-ai/react-docx-ooxml-core";
import {
  collectTableExplicitPageBreakInfo,
  collectTopLevelExplicitPageBreakStartNodeIndexes,
  paragraphJustifiedLineBreaks
} from "../../packages/react-viewer/src/pagination-breaks";
import { createZip } from "./helpers/zip";

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

const ROOT_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

async function buildModelFromDocumentXml(documentXml: string) {
  const pkg = await parseDocx(
    createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELS_XML },
      { name: "word/document.xml", content: documentXml }
    ])
  );
  return await buildDocModel(pkg);
}

describe("pagination-breaks", () => {
  it("honors imported style-based pageBreakBefore as a hard break", () => {
    const nodes: DocModel["nodes"] = [
      {
        type: "paragraph",
        children: [{ type: "text", text: "Intro" }]
      },
      {
        type: "paragraph",
        style: { pageBreakBefore: true },
        children: [{ type: "text", text: "Starts next page" }]
      }
    ];

    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(nodes)]).toEqual([1]);
  });

  it("keeps page breaks inside table rows as row boundaries instead of breaks after the table", async () => {
    const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Before break</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>After break</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:p><w:r><w:t>Next top-level paragraph</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const table = model.nodes[0];
    expect(table?.type).toBe("table");
    if (!table || table.type !== "table") {
      return;
    }

    expect(collectTableExplicitPageBreakInfo(table)).toEqual({
      startRowIndexes: [1],
      breakAfterTable: false
    });
    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(model.nodes)]).toEqual([2]);
  });

  it("treats a last-row page break with visible row content as a break after the table", async () => {
    const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Only row</w:t><w:br w:type="page"/></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>After table</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const table = model.nodes[0];
    expect(table?.type).toBe("table");
    if (!table || table.type !== "table") {
      return;
    }

    expect(collectTableExplicitPageBreakInfo(table)).toEqual({
      startRowIndexes: [],
      breakAfterTable: true
    });
    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(model.nodes)]).toEqual([1]);
  });

  it("starts a new page before a table when its first row is a page-break-only row", async () => {
    const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Intro</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Table body</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>After table</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const table = model.nodes[1];
    expect(table?.type).toBe("table");
    if (!table || table.type !== "table") {
      return;
    }

    expect(collectTableExplicitPageBreakInfo(table)).toEqual({
      startRowIndexes: [0],
      breakAfterTable: false
    });
    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(model.nodes)]).toEqual([1]);
  });

  it("ignores a first-row break-only cell when the same row already has real content", async () => {
    const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Intro</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p><w:r><w:br w:type="page"/></w:r></w:p>
          <w:p/>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>Visible row content</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>After table</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const table = model.nodes[1];
    expect(table?.type).toBe("table");
    if (!table || table.type !== "table") {
      return;
    }

    expect(collectTableExplicitPageBreakInfo(table)).toEqual({
      startRowIndexes: [],
      breakAfterTable: false
    });
    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(model.nodes)]).toEqual([]);
  });

  it("treats a single-row signature-style table break-only cell as a break before the table", async () => {
    const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Intro</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p><w:r><w:br w:type="page"/></w:r></w:p>
          <w:p/>
        </w:tc>
        <w:tc>
          <w:p/>
        </w:tc>
        <w:tc>
          <w:p/>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>Very truly yours,</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>After table</w:t></w:r></w:p>
  </w:body>
</w:document>`);

    const table = model.nodes[1];
    expect(table?.type).toBe("table");
    if (!table || table.type !== "table") {
      return;
    }

    expect(collectTableExplicitPageBreakInfo(table)).toEqual({
      startRowIndexes: [0],
      breakAfterTable: false
    });
    expect([...collectTopLevelExplicitPageBreakStartNodeIndexes(model.nodes)]).toEqual([1]);
  });

  describe("paragraphJustifiedLineBreaks", () => {
    const importParagraph = async (paragraphContentXml: string) => {
      const model = await buildModelFromDocumentXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:jc w:val="both"/></w:pPr>${paragraphContentXml}</w:p>
    <w:p><w:r><w:t>Next page</w:t></w:r></w:p>
  </w:body>
</w:document>`);
      const paragraph = model.nodes[0];
      if (!paragraph || paragraph.type !== "paragraph") {
        throw new Error("Expected a paragraph");
      }
      return paragraph;
    };
    const pageBreak = `<w:r><w:br w:type="page"/></w:r>`;
    const hasStretchedLine = (...args: Parameters<typeof paragraphJustifiedLineBreaks>) =>
      paragraphJustifiedLineBreaks(...args) !== undefined;

    it("does not stretch linked text before a trailing page break in any compatibility mode", async () => {
      const paragraph = await importParagraph(
        `<w:hyperlink w:anchor="appendix-b" w:history="1"><w:r><w:t>B. 数据口径说明</w:t></w:r></w:hyperlink>${pageBreak}`
      );

      expect(paragraph.children.map((child) => child.type === "text" ? child.text : "")).toEqual([
        "B. 数据口径说明",
        "\n"
      ]);
      for (const compatibilityMode of [undefined, 12, 14, 15]) {
        expect(hasStretchedLine(paragraph, compatibilityMode)).toBe(false);
      }
    });

    it("stretches the line before a page break only in compatibility mode when the paragraph continues", async () => {
      const paragraph = await importParagraph(
        `<w:r><w:t>Before</w:t></w:r>${pageBreak}<w:r><w:t>After</w:t></w:r>`
      );

      expect(hasStretchedLine(paragraph, 15)).toBe(false);
      expect(hasStretchedLine(paragraph, 14)).toBe(true);
      expect(hasStretchedLine(paragraph, undefined)).toBe(true);
    });

    it("keeps stretching the line before a manual line break", async () => {
      const softBreak = await importParagraph(`<w:r><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r>`);
      const softBreakThenPageBreak = await importParagraph(
        `<w:r><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r>${pageBreak}`
      );

      for (const compatibilityMode of [undefined, 14, 15]) {
        expect(hasStretchedLine(softBreak, compatibilityMode)).toBe(true);
        expect(hasStretchedLine(softBreakThenPageBreak, compatibilityMode)).toBe(true);
      }
    });

    it("reports the last break that stretches its line", async () => {
      const separateRuns = await importParagraph(
        `<w:r><w:t>First</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>Second</w:t></w:r>`
      );
      const softBreakThenPageBreak = await importParagraph(
        `<w:r><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r>${pageBreak}`
      );
      const pageBreakThenSoftBreak = await importParagraph(
        `<w:r><w:t>First</w:t></w:r>${pageBreak}<w:r><w:t>Second</w:t><w:br/><w:t>Third</w:t></w:r>`
      );
      const continuedPageBreak = await importParagraph(
        `<w:r><w:t>Before</w:t></w:r>${pageBreak}<w:r><w:t>After</w:t></w:r>`
      );
      const lastBreak = (paragraph: typeof separateRuns, compatibilityMode: number) => {
        const breaks = paragraphJustifiedLineBreaks(paragraph, compatibilityMode);
        return breaks && {
          breakCount: breaks.breakCount,
          lastBreakIndex: breaks.lastBreakIndex,
          text: paragraph.children.slice(0, breaks.lastBreakChildIndex + 1)
            .map((child) => child.type === "text" ? child.text : "").join("")
        };
      };

      expect(lastBreak(separateRuns, 15)).toEqual({ breakCount: 1, lastBreakIndex: 0, text: "First\n" });
      // The trailing page break does not stretch "Second", so the last stretched line is still "First".
      expect(lastBreak(softBreakThenPageBreak, 15)).toMatchObject({ breakCount: 2, lastBreakIndex: 0 });
      expect(lastBreak(softBreakThenPageBreak, 14)).toMatchObject({ breakCount: 2, lastBreakIndex: 0 });
      expect(lastBreak(pageBreakThenSoftBreak, 15)).toMatchObject({ breakCount: 2, lastBreakIndex: 1 });
      expect(lastBreak(continuedPageBreak, 14)).toEqual({ breakCount: 1, lastBreakIndex: 0, text: "Before\n" });
      expect(lastBreak(continuedPageBreak, 15)).toBeUndefined();
    });

    it("treats breaks as line breaks when the retained XML no longer matches the text", async () => {
      const paragraph = await importParagraph(`<w:r><w:t>Before</w:t></w:r>${pageBreak}`);
      const edited = {
        ...paragraph,
        children: [...paragraph.children, { type: "text" as const, text: "typed\nmore" }]
      };

      expect(hasStretchedLine(edited, 15)).toBe(true);
      expect(hasStretchedLine({ ...paragraph, children: [{ type: "text", text: "No breaks" }] }, 15)).toBe(false);
    });
  });
});
