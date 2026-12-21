import {
  createMinimalDocxPackage,
  packageToArrayBuffer,
  parseDocx,
  withPart,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import { buildDocModel, type DocModel } from "@extend-ai/react-docx-doc-model";
import { serializeDocModel } from "@extend-ai/react-docx-serializer";

export const W_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const NAMESPACES = [
  `xmlns:w="${W_NS}"`,
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(" ");

export const PORTRAIT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
export const LANDSCAPE =
  '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>';

/** A paragraph holding one run of plain text. */
export function p(text: string, properties = ""): string {
  const space = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
  return `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ""}<w:r><w:t${space}>${text}</w:t></w:r></w:p>`;
}

/** A paragraph the engine cannot patch in place, because it holds a tab. */
export function tabbed(text: string, properties = ""): string {
  return `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ""}<w:r><w:t>${text}</w:t><w:tab/><w:t>x</w:t></w:r></w:p>`;
}

export interface LoadedDocx {
  pkg: OoxmlPackage;
  model: DocModel;
}

export interface DocxParts {
  /** Extra package parts by name, such as "word/comments.xml". */
  parts?: Record<string, string>;
  /** Relationships of the main document: [id, type suffix, target]. */
  relationships?: Array<[string, string, string]>;
  /** Content-type overrides: [part name, type suffix]. */
  contentTypes?: Array<[string, string]>;
  /** Extension defaults, such as ["png", "image/png"]. */
  defaults?: Array<[string, string]>;
  binary?: Record<string, Uint8Array>;
  sectionProperties?: string;
}

const OFFICE_TYPES =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const RELATIONSHIP_TYPES =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Builds a .docx from body markup and loads it the way an app would. */
export async function loadDocx(
  body: string,
  extra: DocxParts = {}
): Promise<LoadedDocx> {
  let seed = createMinimalDocxPackage(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}${extra.sectionProperties ?? PORTRAIT}</w:body></w:document>`
  );
  for (const [name, content] of Object.entries(extra.parts ?? {})) {
    seed = withPart(seed, { name, content });
  }
  if (extra.relationships) {
    seed = withPart(seed, {
      name: "word/_rels/document.xml.rels",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${extra.relationships
        .map(
          ([id, type, target]) =>
            `<Relationship Id="${id}" Type="${RELATIONSHIP_TYPES}/${type}" Target="${target}"/>`
        )
        .join("")}</Relationships>`,
    });
  }
  if (extra.contentTypes || extra.defaults) {
    seed = withPart(seed, {
      name: "[Content_Types].xml",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${(
        extra.defaults ?? []
      )
        .map(
          ([extension, type]) =>
            `<Default Extension="${extension}" ContentType="${type}"/>`
        )
        .join(
          ""
        )}<Override PartName="/word/document.xml" ContentType="${OFFICE_TYPES}.document.main+xml"/>${(
        extra.contentTypes ?? []
      )
        .map(
          ([name, type]) =>
            `<Override PartName="/${name}" ContentType="${OFFICE_TYPES}.${type}+xml"/>`
        )
        .join("")}</Types>`,
    });
  }
  for (const [name, bytes] of Object.entries(extra.binary ?? {})) {
    seed.binaryAssets.set(name, bytes);
  }
  const pkg = await parseDocx(await packageToArrayBuffer(seed));
  return { pkg, model: await buildDocModel(pkg) };
}

/** The saved document's body markup. */
export async function savedBody(
  model: DocModel,
  pkg: OoxmlPackage
): Promise<string> {
  const saved = await serializeDocModel(model, pkg);
  const xml = saved.parts.get("word/document.xml")!.content;
  return xml.slice(xml.indexOf("<w:body>") + 8, xml.lastIndexOf("</w:body>"));
}

/** Saves the document and opens the saved file, as a later visit would. */
export async function reopen(
  model: DocModel,
  pkg: OoxmlPackage
): Promise<LoadedDocx> {
  const saved = await serializeDocModel(model, pkg);
  const next = await parseDocx(await packageToArrayBuffer(saved));
  return { pkg: next, model: await buildDocModel(next) };
}

/** A table of plain cells: one inner list of texts per row. */
export function table(rows: string[][]): string {
  const columns = Math.max(...rows.map((row) => row.length));
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(columns)}</w:tblGrid>${rows
    .map(
      (row) =>
        `<w:tr>${row
          .map(
            (text) =>
              `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${text.startsWith("<w:p>") ? text : p(text)}</w:tc>`
          )
          .join("")}</w:tr>`
    )
    .join("")}</w:tbl>`;
}

/** The text of the body's top-level paragraphs, tables shown as "<table>". */
export function bodyTexts(model: DocModel): string[] {
  return model.nodes.map((node) =>
    node.type === "paragraph"
      ? node.children
          .map((child) => (child.type === "text" ? child.text : ""))
          .join("")
      : "<table>"
  );
}

/** The id of the body block at an index. */
export function idAt(model: DocModel, index: number): string {
  return model.nodes[index]!.blockId!;
}
