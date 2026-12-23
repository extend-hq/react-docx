import type { DocModel } from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { fontFamilyKey } from "./css-values";
import { fontTableEntries } from "./font-table";

const FONT_TABLE_PART = "word/fontTable.xml";
const FONT_VARIANTS = [
  { tag: "embedRegular", style: "normal", weight: "400" },
  { tag: "embedBold", style: "normal", weight: "700" },
  { tag: "embedItalic", style: "italic", weight: "400" },
  { tag: "embedBoldItalic", style: "italic", weight: "700" },
] as const;

interface EmbeddedFontDescriptor {
  family: string;
  style: "normal" | "italic";
  weight: string;
  data: Uint8Array;
  fontKey?: string;
}

function xmlAttribute(xml: string, name: string): string | undefined {
  const escapedName = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return xml.match(new RegExp(`${escapedName}="([^"]*)"`, "i"))?.[1];
}

function relationshipPartName(partName: string): string {
  const segments = partName.split("/");
  const name = segments.pop() ?? partName;
  const directory = segments.join("/");
  return directory ? `${directory}/_rels/${name}.rels` : `_rels/${name}.rels`;
}

function resolveRelativePartName(basePartName: string, target: string): string {
  if (/^[a-z]+:/i.test(target)) {
    return target;
  }
  if (target.startsWith("/")) {
    return target.replace(/^\/+/, "");
  }

  const segments = basePartName.replace(/^\/+/, "").split("/");
  segments.pop();
  target.split("/").forEach((segment) => {
    if (!segment || segment === ".") {
      return;
    }
    if (segment === "..") {
      segments.pop();
      return;
    }
    segments.push(segment);
  });
  return segments.join("/");
}

function parseRelationships(
  pkg: OoxmlPackage,
  partName: string
): Map<string, string> {
  const relationships = new Map<string, string>();
  const xml = pkg.parts.get(relationshipPartName(partName))?.content;
  if (!xml) {
    return relationships;
  }

  const pattern =
    /<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"[^>]*\/?>/gi;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(xml))) {
    const id = match[1]?.trim();
    const target = match[2]?.trim();
    if (id && target) {
      relationships.set(id, resolveRelativePartName(partName, target));
    }
  }
  return relationships;
}

function deobfuscateFontData(data: Uint8Array, key?: string): ArrayBuffer {
  const output = Uint8Array.from(data);
  const normalizedKey = (key ?? "").replace(/[{}-]/g, "");
  if (/^[0-9a-f]{32}$/i.test(normalizedKey)) {
    const keyBytes = Uint8Array.from(
      normalizedKey.match(/../g)?.map((pair) => Number.parseInt(pair, 16)) ?? []
    ).reverse();
    const length = Math.min(32, output.length);
    for (let index = 0; index < length; index += 1) {
      output[index] ^= keyBytes[index % keyBytes.length] ?? 0;
    }
  }
  return output.buffer.slice(
    output.byteOffset,
    output.byteOffset + output.byteLength
  );
}

function embeddedFontDescriptors(pkg: OoxmlPackage): EmbeddedFontDescriptor[] {
  const xml = pkg.parts.get(FONT_TABLE_PART)?.content;
  if (!xml) {
    return [];
  }

  const relationships = parseRelationships(pkg, FONT_TABLE_PART);
  const descriptors: EmbeddedFontDescriptor[] = [];
  for (const { family, xml: fontXml } of fontTableEntries(xml)) {
    for (const { tag, style, weight } of FONT_VARIANTS) {
      const tagXml =
        fontXml.match(new RegExp(`<w:${tag}\\b[^>]*\\/?>`, "i"))?.[0] ?? "";
      const relationshipId = xmlAttribute(tagXml, "r:id");
      const partName = relationshipId
        ? relationships.get(relationshipId)
        : undefined;
      const data = partName ? pkg.binaryAssets.get(partName) : undefined;
      if (data) {
        descriptors.push({
          family,
          style,
          weight,
          data,
          fontKey: xmlAttribute(tagXml, "w:fontKey"),
        });
      }
    }
  }
  return descriptors;
}

// Two copies of this module can share a page, such as the React and vanilla
// builds, so a counter alone would not keep their documents apart.
const pageKey = Math.random().toString(36).slice(2, 8).padEnd(6, "0");
let documentCount = 0;

/**
 * Gives each font a document embeds a name nothing else on the page uses.
 *
 * `document.fonts` belongs to the whole page. A font registered under the name
 * the file gives it would also draw the host application's own text, and the
 * text of any other open document, wherever they use a font of that name.
 *
 * The names travel with the model's settings, so every copy of the model made
 * while editing keeps them. They are never written to a file.
 */
export function nameEmbeddedFonts(model: DocModel, pkg: OoxmlPackage): void {
  if (model.metadata.compatibility?.embeddedFontNames) {
    return;
  }
  const keys = new Map<string, string>();
  for (const { family } of embeddedFontDescriptors(pkg)) {
    const key = fontFamilyKey(family);
    if (!keys.has(key)) keys.set(key, family);
  }
  if (keys.size === 0) {
    return;
  }

  documentCount += 1;
  // Starts with the original name because that is what other applications show
  // when text is copied out of the page.
  const names = [...keys].map(([key, family], index): [string, string] => [
    key,
    `${family.replace(/[^\p{L}\p{N} _-]/gu, "_").replace(/(^|[ -])(?=\p{N})/gu, "$1_")} docx-${pageKey}-${documentCount}-${index}`,
  ]);
  model.metadata.compatibility = {
    ...model.metadata.compatibility,
    embeddedFontNames: Object.fromEntries(names),
  };
}

export interface LoadedEmbeddedFonts {
  faces: FontFace[];
  /** The document's own names for the loaded fonts, in lower case. */
  families: Set<string>;
}

/** Loads a document's embedded fonts. The caller adds them to `document.fonts`. */
export async function loadEmbeddedFontFaces(
  model: DocModel,
  pkg: OoxmlPackage
): Promise<LoadedEmbeddedFonts> {
  const families = new Set<string>();
  if (typeof FontFace === "undefined") {
    return { faces: [], families };
  }
  nameEmbeddedFonts(model, pkg);
  const names = new Map(
    Object.entries(model.metadata.compatibility?.embeddedFontNames ?? {})
  );
  const faces = await Promise.all(
    embeddedFontDescriptors(pkg).map(
      async ({ family, style, weight, data, fontKey }) => {
        const key = fontFamilyKey(family);
        const name = names.get(key);
        if (!name) return undefined;
        try {
          const face = new FontFace(name, deobfuscateFontData(data, fontKey), {
            style,
            weight,
          });
          await face.load();
          families.add(key);
          return face;
        } catch {
          return undefined;
        }
      }
    )
  );
  return {
    faces: faces.filter((face): face is FontFace => Boolean(face)),
    families,
  };
}
