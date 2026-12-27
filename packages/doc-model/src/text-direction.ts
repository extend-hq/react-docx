import type { ParagraphAlignment, ParagraphNode, ParagraphStyle } from "./types";
import { directChildElements, scanBalancedXml, xmlAttribute } from "./xml";

const OPPOSITE: Partial<Record<ParagraphAlignment, ParagraphAlignment>> = { left: "right", right: "left" };

/**
 * The file names the sides of a paragraph by its reading order, and "left" is
 * where its text starts. In a paragraph that runs from right to left that is
 * the right side, which is also where it stands when the file says nothing.
 */
export function readTextDirection(paragraph: ParagraphNode): void {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("<w:bidi") || paragraph.style?.rightToLeft !== undefined) return;
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  const properties = root && directChildElements(scan, root).find((child) => child.tagName === "w:pPr");
  const bidi = properties && directChildElements(scan, properties).find((child) => child.tagName === "w:bidi");
  if (!bidi || /^(?:0|false|off)$/.test(xmlAttribute(bidi.openTag, "w:val") ?? "")) return;
  const align = paragraph.style?.align ?? "left";
  paragraph.style = { ...paragraph.style, rightToLeft: true, align: OPPOSITE[align] ?? align };
}

/** The value of `w:jc` that puts the paragraph on the side it is on. */
export function writtenAlignment(style: ParagraphStyle): string | undefined {
  const side = style.rightToLeft && style.align ? OPPOSITE[style.align] ?? style.align : style.align;
  return side === "justify" ? "both" : side;
}
