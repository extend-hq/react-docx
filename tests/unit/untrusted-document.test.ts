import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { DocModel, DocNode } from "@extend-ai/react-docx-doc-model";
import { parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { serializeDocx } from "@extend-ai/react-docx-serializer";
import {
  cssFontFamily,
  safeCssColor,
  withoutEmbeddedFontNames,
} from "../../packages/react-viewer/src/css-values";
import {
  DocxEditorViewer,
  useDocxEditor,
} from "../../packages/react-viewer/src/editor";
import {
  parseDocxForViewer,
  type ParsedDocxDocument,
} from "../../packages/react-viewer/src/parsed-docx";
import { renderStaticHtml } from "../../packages/react-viewer/src/static-markup";
import { createZip } from "./helpers/zip";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${OFFICE}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
].join(" ");
const WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const OUTSIDE = "https://outside.example/";

const relationships = (entries: string): string =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries}</Relationships>`;
const relationship = (id: string, type: string, target: string, external = false): string =>
  `<Relationship Id="${id}" Type="${OFFICE}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ""}/>`;
const linkedPicture = (id: string): string => relationship(id, "image", `${OUTSIDE}${id}.png?a=1&amp;b=%20`, true);

function docx(
  body: string,
  { rels = "", header, fonts = [] }: { rels?: string; header?: string; fonts?: string[] } = {}
): ArrayBuffer {
  return createZip([
    {
      name: "[Content_Types].xml",
      content: `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="ttf" ContentType="application/x-font-ttf"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${WORD}.header+xml"/><Override PartName="/word/fontTable.xml" ContentType="${WORD}.fontTable+xml"/></Types>`,
    },
    { name: "_rels/.rels", content: relationships(relationship("rId1", "officeDocument", "word/document.xml")) },
    {
      name: "word/document.xml",
      content: `<w:document ${NAMESPACES}><w:body>${body}<w:sectPr>${header ? '<w:headerReference w:type="default" r:id="header"/>' : ""}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
    },
    {
      name: "word/_rels/document.xml.rels",
      content: relationships(`${rels}${header ? relationship("header", "header", "header1.xml") : ""}${fonts.length ? relationship("fonts", "fontTable", "fontTable.xml") : ""}`),
    },
    ...(header
      ? [
          { name: "word/header1.xml", content: `<w:hdr ${NAMESPACES}>${header}</w:hdr>` },
          { name: "word/_rels/header1.xml.rels", content: relationships(linkedPicture("inHeader")) },
        ]
      : []),
    ...(fonts.length
      ? [
          {
            name: "word/fontTable.xml",
            content: `<w:fonts ${NAMESPACES}>${fonts.map((family) => `<w:font w:name="${family}"><w:embedRegular r:id="font"/></w:font>`).join("")}</w:fonts>`,
          },
          { name: "word/_rels/fontTable.xml.rels", content: relationships(relationship("font", "font", "fonts/font1.ttf")) },
          { name: "word/fonts/font1.ttf", content: new Uint8Array([1, 2, 3]) },
        ]
      : []),
  ]);
}

const paragraph = (content: string): string => `<w:p>${content}</w:p>`;
const run = (properties: string, text: string): string =>
  `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const pageField = (properties: string): string =>
  ['<w:fldChar w:fldCharType="begin"/>', "<w:instrText> PAGE </w:instrText>", '<w:fldChar w:fldCharType="separate"/>', "<w:t>1</w:t>", '<w:fldChar w:fldCharType="end"/>']
    .map((content) => `<w:r><w:rPr>${properties}</w:rPr>${content}</w:r>`)
    .join("");
const textBox = (content: string): string =>
  paragraph(`<w:r><w:drawing><wp:inline><wp:extent cx="3905000" cy="1000000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3905000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
const table = (content: string, cellProperties = ""): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/>${cellProperties}</w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
const picture = (id: string): string =>
  paragraph(`<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="2" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:link="${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);

const parse = (
  bytes: ArrayBuffer,
  options: Parameters<typeof parseDocxForViewer>[1] = {}
): Promise<ParsedDocxDocument> => parseDocxForViewer(bytes, { useWorker: false, ...options });

function renderViewer(document: ParsedDocxDocument, mode: "read-only" | "edit"): string {
  function Viewer(): React.JSX.Element {
    return React.createElement(DocxEditorViewer, { editor: useDocxEditor({ document }), mode });
  }
  return renderToStaticMarkup(React.createElement(Viewer));
}

function styleAttributes(html: string): string[] {
  return [...html.matchAll(/\sstyle="([^"]*)"/g)].map((match) =>
    match[1].replaceAll("&quot;", '"').replaceAll("&#x27;", "'").replaceAll("&amp;", "&")
  );
}

afterEach(() => {
  vi.unstubAllGlobals();
});

describe("CSS values taken from a document", () => {
  it("leaves ordinary families as they were", () => {
    const css = (family: string): string | undefined => cssFontFamily(family, undefined);
    expect(css("Arial")).toBe("Arial, sans-serif");
    expect(css("Times New Roman")).toBe('"Times New Roman", serif');
    expect(css("'Courier New'")).toBe('"Courier New", monospace');
    expect(css("Calibri, 'Segoe UI', sans-serif")).toBe("Calibri, 'Segoe UI', sans-serif");
    expect(css("宋体")).toBe("宋体, sans-serif");
    expect(css("  ")).toBeUndefined();
  });

  it("keeps every family inside one font-family value", () => {
    for (const family of [
      "a,b;color:red",
      "a;color:red",
      'a";color:red;"',
      "a,'b;color:red'",
      "a\\",
      'a\\",b;color:red',
      "a\n;color:red",
      "a}b{color:red",
      "a/*",
      "@SimSun",
    ]) {
      const css = cssFontFamily(family, undefined)!;
      expect(css).not.toContain(";");
      // Nothing is left outside the quotes but names and commas.
      expect(css.replace(/"(?:[^"\\]|\\.)*"/g, "").replace(/'[^'\\]*'/g, "")).toMatch(/^[\w ,-]*$/);
    }
  });

  it("accepts only a single plain color", () => {
    for (const color of ["#fff", "#A1B2C3", "red", "currentColor", "rgb(1, 2, 3)", "rgba(1 2 3 / 50%)", "hsl(120deg, 50%, 50%)"]) {
      expect(safeCssColor(color)).toBe(color);
    }
    for (const color of ["red;color:blue", "url(https://outside.example)", "red, blue", "rgb(1,2,3), url(x)", "var(--x)", "#ggg", "", undefined]) {
      expect(safeCssColor(color)).toBeUndefined();
    }
    const started = performance.now();
    expect(safeCssColor(`rgb(${"1".repeat(200_000)}`)).toBeUndefined();
    expect(performance.now() - started).toBeLessThan(1_000);
  });

  it("drops a style value that would add declarations to static HTML", () => {
    const html = renderStaticHtml([
      React.createElement("p", { key: 1, style: { color: "red;background:url(x)", margin: 4 } },
        React.createElement("b", { style: { fontFamily: "a;b" } }, "text"), " & more"),
      "plain",
    ]);
    expect(html).toBe('<p style="margin:4px"><b>text</b> &amp; more</p>plain');
  });
});

describe("document formatting in the viewer", () => {
  const payload = `;background-image:url(${OUTSIDE}`;
  const color = `<w:color w:val="red${payload}color)"/>`;
  const font = `<w:rFonts w:ascii="a,b${payload}font)" w:hAnsi="a,b${payload}font)"/>`;
  const oneFont = `<w:rFonts w:ascii="b${payload}one-font)" w:hAnsi="b${payload}one-font)"/>`;
  const others = `<w:highlight w:val="red${payload}highlight)"/><w:shd w:val="clear" w:fill="red${payload}shade)"/><w:u w:val="single" w:color="red${payload}underline)"/><w:bdr w:val="single" w:sz="4" w:color="red${payload}border)"/>`;
  const contents = (properties: string): string =>
    paragraph(run(properties, "Text")) + paragraph(run(properties, "Page ") + pageField(properties)) +
    paragraph(`<w:hyperlink w:anchor="x">${run(properties, "Link")}</w:hyperlink>`);
  const cell = `<w:tcBorders><w:top w:val="single" w:sz="4" w:color="red${payload}cell-border)"/><w:tl2br w:val="single" w:sz="4" w:color="red${payload}diagonal)"/></w:tcBorders><w:shd w:val="clear" w:fill="red${payload}cell-shade)"/>`;

  it.each(["read-only", "edit"] as const)("adds no declarations of its own in %s mode", async (mode) => {
    for (const properties of [color, font, oneFont, others]) {
      const document = await parse(docx(
        contents(properties) + textBox(contents(properties)) + table(contents(properties), cell),
        { header: contents(properties) }
      ));
      const html = renderViewer(document, mode);
      expect(html).toContain("Text");
      const styles = styleAttributes(html);
      expect(styles.length).toBeGreaterThan(10);
      for (const style of styles) {
        expect(style.replace(/"(?:[^"\\]|\\.)*"/g, '""')).not.toContain("outside.example");
        expect(style).not.toContain(";background-image:url(https");
      }
    }
  });
});

describe("fonts embedded in a document", () => {
  class FakeFontFace {
    constructor(readonly family: string) {}
    async load(): Promise<this> {
      return this;
    }
  }

  function stubFonts(): Set<FakeFontFace> {
    const fonts = new Set<FakeFontFace>();
    vi.stubGlobal("FontFace", FakeFontFace);
    vi.stubGlobal("document", {
      fonts: Object.assign(fonts, {
        ready: Promise.resolve(),
        load: async () => [],
        addEventListener: () => undefined,
        removeEventListener: () => undefined,
      }),
    });
    return fonts;
  }

  const namesOf = (document: ParsedDocxDocument): Record<string, string> =>
    document.model.metadata.compatibility?.embeddedFontNames ?? {};
  const source = (): ArrayBuffer =>
    docx(paragraph(run('<w:rFonts w:ascii="Brand Sans" w:hAnsi="Brand Sans"/>', "Text")), { fonts: ["Brand Sans"] });

  it("registers them under names of the document's own", async () => {
    const fonts = stubFonts();
    const first = await parse(source());
    const second = await parse(source());

    const families = [...fonts].map((face) => face.family).filter((family) => family.startsWith("Brand Sans"));
    expect(families).toHaveLength(2);
    expect(families).not.toContain("Brand Sans");
    expect(new Set(families).size).toBe(2);
    expect(families).toEqual([namesOf(first)["brand sans"], namesOf(second)["brand sans"]]);

    first.dispose();
    expect([...fonts].map((face) => face.family)).toContain(namesOf(second)["brand sans"]);
    expect([...fonts].map((face) => face.family)).not.toContain(namesOf(first)["brand sans"]);
  });

  it("draws the document's text with them", async () => {
    const document = await parse(source());
    const name = namesOf(document)["brand sans"];
    expect(name).toMatch(/^Brand Sans docx-/);
    const styles = styleAttributes(renderViewer(document, "read-only"));
    expect(styles.some((style) => style.includes(`font-family:"${name}", "Brand Sans", sans-serif`))).toBe(true);
  });

  it("finds them whatever way the text names the family", () => {
    const typography = { embeddedFontNames: { "brand sans": "Brand Sans docx-1" } };
    expect(cssFontFamily("BRAND SANS", typography)).toBe('"Brand Sans docx-1", "BRAND SANS", sans-serif');
    expect(cssFontFamily('"Brand Sans", Arial', typography)).toBe('"Brand Sans docx-1", "Brand Sans", Arial');
    expect(cssFontFamily("Arial", typography)).toBe("Arial, sans-serif");
    expect(cssFontFamily("constructor", typography)).toBe("constructor, sans-serif");
    expect(withoutEmbeddedFontNames(cssFontFamily("Brand Sans", typography), typography)).toBe('"Brand Sans", sans-serif');
  });

  it("does not write the names to a file", async () => {
    const document = await parse(source(), { loadEmbeddedFonts: false });
    const saved = await parseDocx(await serializeDocx(document.model, document.package));
    for (const { content } of saved.parts.values()) {
      expect(content).not.toContain(namesOf(document)["brand sans"]);
    }
    expect(saved.parts.get("word/fontTable.xml")?.content).toContain('w:name="Brand Sans"');
  });
});

describe("loadExternalImages", () => {
  const vmlPicture = paragraph('<w:r><w:pict><v:shape style="width:75pt;height:75pt"><v:imagedata r:id="vml"/></v:shape></w:pict></w:r>');
  const source = (): ArrayBuffer => docx(
    picture("body") + vmlPicture + textBox(picture("box")) + table(picture("cell")),
    { rels: ["body", "vml", "box", "cell"].map(linkedPicture).join(""), header: picture("inHeader") }
  );

  function outsideSources(model: DocModel): string[] {
    const found: string[] = [];
    JSON.stringify(model, (key, value) => {
      if (key === "src" && typeof value === "string" && !value.startsWith("data:")) found.push(value);
      return value;
    });
    return [...new Set(found)].sort();
  }

  async function savedParts(model: DocModel, document: ParsedDocxDocument): Promise<Record<string, string>> {
    const saved = await parseDocx(await serializeDocx(model, document.package));
    return Object.fromEntries([...saved.parts].map(([name, part]) => [name, part.content]));
  }

  it("loads linked pictures unless told not to", async () => {
    const document = await parse(source());
    expect(outsideSources(document.model)).toEqual(
      ["body", "box", "cell", "inHeader", "vml"].map((id) => `${OUTSIDE}${id}.png?a=1&b=%20`)
    );
    expect(renderViewer(document, "read-only")).toContain(`src="${OUTSIDE}body.png`);
  });

  it("draws an empty frame for every linked picture when false", async () => {
    const document = await parse(source(), { loadExternalImages: false });
    expect(outsideSources(document.model)).toEqual([]);
    for (const mode of ["read-only", "edit"] as const) {
      const html = renderViewer(document, mode);
      expect(html).toContain('src="data:image/svg+xml');
      expect(html).not.toMatch(/(?:src|href)="https?:\/\/outside\.example/);
      expect(html).not.toMatch(/url\((?:&quot;|&#x27;)?https?:/);
    }
  });

  it("applies to a document that was parsed without the option", async () => {
    const document = await parse(source());
    function Viewer(): React.JSX.Element {
      return React.createElement(DocxEditorViewer, {
        editor: useDocxEditor({ document, loadExternalImages: false }),
        mode: "read-only",
      });
    }
    expect(renderToStaticMarkup(React.createElement(Viewer))).not.toContain(`src="${OUTSIDE}`);
    expect(outsideSources(document.model)).toHaveLength(5);
  });

  it("saves the links as they were, edited or not", async () => {
    const loaded = await parse(source());
    const blocked = await parse(source(), { loadExternalImages: false });
    expect(await savedParts(blocked.model, blocked)).toEqual(await savedParts(loaded.model, loaded));

    const resize = (model: DocModel): DocModel => {
      const copy = structuredClone(model);
      const visit = (nodes: DocNode[]): void => nodes.forEach((node) => {
        if (node.type === "table") {
          node.rows.forEach((row) => row.cells.forEach((cell) => visit(cell.nodes)));
          return;
        }
        for (const child of node.children) {
          if (child.type !== "image" || child.alt !== "Picture") continue;
          child.widthPx = 50;
          node.sourceXml = undefined;
          child.sourceXml = undefined;
        }
      });
      visit(copy.nodes);
      return copy;
    };
    const parts = await savedParts(resize(blocked.model), blocked);
    expect(parts).toEqual(await savedParts(resize(loaded.model), loaded));
    expect(parts["word/_rels/document.xml.rels"]).toContain(`${OUTSIDE}body.png?a=1&amp;b=%20`);
    expect(Object.values(parts).join("")).not.toContain("linked-picture");
  });
});
