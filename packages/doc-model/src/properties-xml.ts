import { directChildElements, scanBalancedXml, type XmlElementRange } from "./xml";

export type PropertiesTag = "w:rPr" | "w:pPr";

/**
 * The order the schema gives the properties of a run and of a paragraph. Word
 * reads them in any order, but a file that has them in another is not valid.
 */
const ORDER: Record<PropertiesTag, Map<string, number>> = {
  "w:rPr": ranks(
    // Of a paragraph mark: whether the mark itself was inserted or deleted.
    "ins del moveFrom moveTo",
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath"
  ),
  "w:pPr": ranks(
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle"
  ),
};
/** Extensions such as `w14:ligatures` follow the properties Word has always had. */
const EXTENSION = 1000;
const LAST = new Map(
  ["w:rPr", "w:sectPr", "w:rPrChange", "w:pPrChange"].map((name, index) => [name, EXTENSION + 1 + index])
);

function ranks(...names: string[]): Map<string, number> {
  return new Map(names.join(" ").split(" ").map((name, index) => [`w:${name}`, index]));
}

function rankOf(tag: PropertiesTag, name: string): number {
  return ORDER[tag].get(name) ?? LAST.get(name) ?? EXTENSION;
}

function parsed(xml: string, tag: PropertiesTag) {
  const scan = scanBalancedXml(xml);
  const root = scan.elements[0];
  if (scan.malformed || root?.tagName !== tag || root.start !== 0 || root.end !== xml.length) {
    return undefined;
  }
  return { root, children: directChildElements(scan, root) };
}

/**
 * Sets or removes properties in a `w:rPr` or `w:pPr`, by element name, and
 * leaves the rest of it as written. An empty string stands for none yet, and
 * is returned when nothing is left. Returns nothing for markup it cannot read.
 */
export function withProperties(
  xml: string,
  tag: PropertiesTag,
  changes: ReadonlyMap<string, string | undefined>
): string | undefined {
  const source = xml || `<${tag}/>`;
  const read = parsed(source, tag);
  if (!read) return undefined;
  const { root, children } = read;
  const edits: Array<{ start: number; end: number; xml: string }> = [];
  // Where several go in at one place, they go in by rank.
  const sorted = [...changes].sort(([a], [b]) => rankOf(tag, a) - rankOf(tag, b));
  for (const [name, value] of sorted) {
    const [first, ...rest] = children.filter((child) => child.tagName === name);
    for (const child of rest) edits.push({ start: child.start, end: child.end, xml: "" });
    if (first) {
      edits.push({ start: first.start, end: first.end, xml: value ?? "" });
    } else if (value) {
      const next = children.find((child) => rankOf(tag, child.tagName) > rankOf(tag, name));
      const at = next?.start ?? root.closeStart;
      edits.push({ start: at, end: at, xml: value });
    }
  }
  if (root.selfClosing) {
    const inner = edits.map((edit) => edit.xml).join("");
    return inner ? `${source.replace(/\s*\/>$/, ">")}${inner}</${tag}>` : xml;
  }
  const result = replaced(source, edits);
  return new RegExp(`^<${tag}\\s*>\\s*</${tag}\\s*>$`).test(result) ? "" : result;
}

function replaced(xml: string, edits: Array<{ start: number; end: number; xml: string }>): string {
  let result = "";
  let cursor = 0;
  // Edits at one place stay in the order they were made in.
  for (const edit of [...edits].sort((a, b) => a.start - b.start)) {
    result += xml.slice(cursor, edit.start) + edit.xml;
    cursor = edit.end;
  }
  return result + xml.slice(cursor);
}

/** Puts the properties of every run and paragraph in some markup in order. */
export function orderProperties(xml: string): string {
  if (!/<w:[rp]Pr[\s>]/.test(xml)) return xml;
  const scan = scanBalancedXml(xml);
  if (scan.malformed) return xml;
  const children = new Map<number, XmlElementRange[]>();
  for (const element of scan.elements) {
    if (element.tagName === "w:rPr" || element.tagName === "w:pPr") children.set(element.start, []);
    if (element.parentStart !== undefined) children.get(element.parentStart)?.push(element);
  }
  // A paragraph's properties hold those of its mark, so each piece is put
  // together from the pieces inside it.
  const inOrder = (from: number, to: number, elements: XmlElementRange[]): string => {
    let result = "";
    let cursor = from;
    for (const element of elements) {
      if (element.start < cursor || element.end > to) continue;
      result += xml.slice(cursor, element.start) + rendered(element);
      cursor = element.end;
    }
    return result + xml.slice(cursor, to);
  };
  const rendered = (element: XmlElementRange): string => {
    const held = children.get(element.start);
    if (!held || element.selfClosing) return xml.slice(element.start, element.end);
    const tag = element.tagName as PropertiesTag;
    const order = held
      .map((child, index) => ({ child, index, rank: rankOf(tag, child.tagName) }))
      .sort((a, b) => a.rank - b.rank || a.index - b.index);
    if (order.every((entry, index) => entry.index === index)) {
      return inOrder(element.start, element.end, held.filter((child) => children.has(child.start)));
    }
    return (
      xml.slice(element.start, element.openEnd) +
      order.map(({ child }) => rendered(child)).join("") +
      xml.slice(element.closeStart, element.end)
    );
  };
  return inOrder(0, xml.length, scan.elements.filter((element) => children.has(element.start)));
}
