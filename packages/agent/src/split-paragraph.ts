import { decodeXmlText, escapeXmlText, scanBalancedXml } from "@extend-ai/react-docx-editor-ops";

/** Splits the source runs without converting hard page breaks into line breaks. */
export function splitParagraphSource(xml: string, text: string, offset: number) {
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== "w:p") return;
  const children = new Map<number | undefined, typeof scan.elements>();
  for (const element of scan.elements) {
    const siblings = children.get(element.parentStart);
    if (siblings) siblings.push(element);
    else children.set(element.parentStart, [element]);
  }
  const raw = (element: typeof root) => xml.slice(element.start, element.end);
  const left: string[] = [], right: string[] = [];
  let position = 0;
  for (const run of children.get(root.start) ?? []) {
    if (run.tagName === "w:pPr") {
      left.push(raw(run));
      right.push(raw(run).replace(/<w:pageBreakBefore\b[^>]*\/>/g, '<w:pageBreakBefore w:val="0"/>'));
      continue;
    }
    if (run.tagName !== "w:r") return;
    const before: string[] = [], after: string[] = [];
    let properties = "";
    for (const el of children.get(run.start) ?? []) {
      if (el.tagName === "w:rPr") {
        properties = raw(el);
        continue;
      }
      const value = el.tagName === "w:t" ? decodeXmlText(xml.slice(el.openEnd, el.closeStart))
        : el.tagName === "w:tab" ? "\t" : el.tagName === "w:br" || el.tagName === "w:cr" ? "\n" : undefined;
      if (value === undefined || !text.startsWith(value, position)) return;
      const end = position + value.length;
      if (end <= offset) before.push(raw(el));
      else if (position >= offset) after.push(raw(el));
      else {
        const cut = offset - position;
        before.push(`<w:t xml:space="preserve">${escapeXmlText(value.slice(0, cut))}</w:t>`);
        after.push(`<w:t xml:space="preserve">${escapeXmlText(value.slice(cut))}</w:t>`);
      }
      position = end;
    }
    if (before.length) left.push(run.openTag + properties + before.join("") + "</w:r>");
    if (after.length) right.push(run.openTag + properties + after.join("") + "</w:r>");
  }
  if (position !== text.length) return;
  const newParagraph = root.openTag.replace(/\s+w14:(?:paraId|textId)\s*=\s*(?:"[^"]*"|'[^']*')/g, "");
  return { before: root.openTag + left.join("") + "</w:p>", after: newParagraph + right.join("") + "</w:p>" };
}
