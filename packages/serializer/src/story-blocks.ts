import {
  directChildElements,
  orderProperties,
  scanBalancedXml,
  withProperties,
  writtenAlignment,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type ParagraphNode,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

/** What can stand between the paragraphs and tables of a story. */
const BETWEEN =
  /^w:(?:altChunk|bookmark(?:Start|End)|(?:comment|moveFrom|moveTo)Range(?:Start|End)|perm(?:Start|End))$/;
/** Of a control: the text is a placeholder, or comes from data elsewhere. */
const FILLED_IN = new Set(["w:showingPlcHdr", "w:dataBinding", "w15:dataBinding"]);

/**
 * A paragraph with nothing in it but the place the file was last edited is
 * left out when a file is read, and is not counted.
 */
const isLeftOut = (xml: string): boolean =>
  xml.includes('"_GoBack"') && !/<w:(?:r|rPr)[\s/>]/.test(xml);

const isBlock = (element: XmlElementRange): boolean =>
  element.tagName === "w:p" || element.tagName === "w:tbl";

interface Between {
  xml: string;
  name: string;
  /** Where it stands among everything around the blocks, in source order. */
  order: number;
  /** How many blocks stand before it. */
  index: number;
}

/** A content control or custom XML element around whole blocks. */
interface Wrapper {
  first: number;
  /** After the last block in it. */
  end: number;
  opens: number;
  closes: number;
  open: string;
  close: string;
  /** What it says of itself, by where that stands in `open`. */
  filledIn: Array<{ start: number; end: number }>;
  text: string;
}

function textOf(xml: string): string {
  return [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map((match) => match[1]).join("");
}

function storyRoot(xml: string) {
  const scan = scanBalancedXml(xml);
  const body = scan.elements.find((element) => element.tagName === "w:body");
  const root = body ?? scan.elements[0];
  return scan.malformed || !root ? undefined : { scan, root, declared: scan.elements[0]!.openTag };
}

/** Everything around the blocks of a story, and the blocks by their number. */
function readStory(xml: string) {
  const story = storyRoot(xml);
  if (!story) return undefined;
  const children = new Map<number, XmlElementRange[]>();
  for (const element of story.scan.elements) {
    if (element.parentStart === undefined) continue;
    const siblings = children.get(element.parentStart);
    if (siblings) siblings.push(element);
    else children.set(element.parentStart, [element]);
  }
  const blocks: Array<{ name: string; xml: string }> = [];
  const between: Between[] = [];
  const wrappers: Wrapper[] = [];
  let order = 0;
  // Blocks are numbered straight through whatever holds them.
  const visit = (holder: XmlElementRange, known: boolean): void => {
    for (const element of children.get(holder.start) ?? []) {
      const markup = xml.slice(element.start, element.end);
      const leftOut = element.tagName === "w:p" && isLeftOut(markup);
      if (isBlock(element) && !leftOut) {
        blocks.push({ name: element.tagName, xml: markup });
      } else if (known && (leftOut || BETWEEN.test(element.tagName))) {
        between.push({
          xml: markup,
          name: element.tagName,
          order: order++,
          index: blocks.length,
        });
      } else if (known && (element.tagName === "w:sdt" || element.tagName === "w:customXml")) {
        const inside = children.get(element.start) ?? [];
        const content = element.tagName === "w:sdt"
          ? inside.find((child) => child.tagName === "w:sdtContent")
          : element;
        if (!content) continue;
        const properties = inside.find((child) => child.tagName === "w:sdtPr");
        const start = inside.find((child) => child.tagName === "w:customXmlPr")?.end ?? content.openEnd;
        const first = blocks.length;
        const opens = order++;
        visit(content, true);
        if (blocks.length === first) continue;
        wrappers.push({
          first,
          end: blocks.length,
          opens,
          closes: order++,
          open: xml.slice(element.start, start),
          close: xml.slice(content.closeStart, element.end),
          filledIn: (properties ? children.get(properties.start) ?? [] : [])
            .filter((child) => FILLED_IN.has(child.tagName))
            .map((child) => ({ start: child.start - element.start, end: child.end - element.start })),
          text: textOf(xml.slice(content.openEnd, content.closeStart)),
        });
      } else if (!leftOut) {
        visit(element, false);
      }
    }
  };
  visit(story.root, true);
  return { blocks, between, wrappers };
}

/** The number a block had in the file it came from. */
function sourceIndex(node: DocNode): number | undefined {
  const match = /^docx:.*\.\w+\/(?:body\/)?(\d+)$/.exec(node.blockId ?? "");
  return match ? Number(match[1]) : undefined;
}

/** Whether the numbers the blocks have are those of the same blocks here. */
function numbersMatch(nodes: DocNode[], blocks: Array<{ name: string; xml: string }>): boolean {
  const known = new Set(blocks.map((block) => block.xml));
  let same = 0;
  let elsewhere = 0;
  for (const node of nodes) {
    const index = sourceIndex(node);
    if (index === undefined) continue;
    const block = blocks[index];
    if (block?.name !== (node.type === "paragraph" ? "w:p" : "w:tbl")) return false;
    if (block.xml === node.sourceXml) same += 1;
    else if (node.sourceXml && known.has(node.sourceXml)) elsewhere += 1;
  }
  return elsewhere <= same;
}

/** Whether the saved file knows every prefix the markup uses. */
function declares(root: string, xml: string): boolean {
  return [...xml.replace(/"[^"]*"|'[^']*'/g, "").matchAll(/[<\s]([\w.-]+):[\w.-]+/g)].every(([, prefix]) =>
    prefix === "xml" || prefix === "xmlns" ||
    root.includes(`xmlns:${prefix}=`) || xml.includes(`xmlns:${prefix}=`));
}

/** What goes in before each block of the saved story, and after the last. */
function placed(
  nodes: DocNode[],
  source: NonNullable<ReturnType<typeof readStory>>,
  deletedComments: ReadonlySet<number>,
  root: string,
  savedText: (from: number, to: number) => string
): Map<number, string> {
  const from = nodes.map(sourceIndex);
  const positions = new Map<number, number>();
  from.forEach((index, position) => {
    if (index !== undefined) positions.set(index, position);
  });
  const events = new Map<number, Array<{ order: number; kind: 0 | 1 | 2; xml: string }>>();
  const add = (position: number, order: number, kind: 0 | 1 | 2, xml: string): void => {
    const held = events.get(position);
    if (held) held.push({ order, kind, xml });
    else events.set(position, [{ order, kind, xml }]);
  };
  for (const item of source.between) {
    if (item.name.startsWith("w:commentRange") &&
        deletedComments.has(Number(xmlAttribute(item.xml, "w:id")))) continue;
    const before = positions.get(item.index - 1);
    const after = positions.get(item.index);
    const position = item.name.endsWith("End") && before !== undefined
      ? before + 1
      : after ?? (before === undefined ? undefined : before + 1);
    if (position !== undefined) add(position, item.order, 1, item.xml);
  }
  for (const wrapper of source.wrappers) {
    const inside = (index: number | undefined): boolean =>
      index !== undefined && index >= wrapper.first && index < wrapper.end;
    const first = from.findIndex(inside);
    const last = from.map(inside).lastIndexOf(true);
    // Blocks from elsewhere were moved in between: there is no one stretch
    // left to put it around.
    if (first < 0 || !declares(root, wrapper.open) ||
        from.slice(first, last + 1).some((index) => index !== undefined && !inside(index))) continue;
    let open = wrapper.open;
    if (wrapper.filledIn.length && savedText(first, last) !== wrapper.text) {
      // Word would put the placeholder or the data back over what was typed.
      for (const range of [...wrapper.filledIn].reverse()) {
        open = open.slice(0, range.start) + open.slice(range.end);
      }
    }
    add(first, wrapper.opens, 2, open);
    add(last + 1, wrapper.closes, 0, wrapper.close);
  }
  const result = new Map<number, string>();
  for (const [position, held] of events) {
    held.sort((a, b) => a.order - b.order);
    // Where blocks changed places, what ends here may have come later in the
    // source than what starts here. It still has to end first.
    const lastClose = held.map((event) => event.kind).lastIndexOf(0);
    const firstOpen = held.findIndex((event) => event.kind === 2);
    if (firstOpen >= 0 && firstOpen < lastClose) held.sort((a, b) => a.kind - b.kind || a.order - b.order);
    result.set(position, held.map((event) => event.xml).join(""));
  }
  return result;
}

function paragraphsOf(node: DocNode): ParagraphNode[] {
  return node.type === "paragraph"
    ? [node]
    : node.rows.flatMap((row) => row.cells.flatMap((cell) => cell.nodes.flatMap(paragraphsOf)));
}

const isRebuilt = (node: DocNode): boolean => !node.sourceXml;

/** The document writer does not know of the direction of a paragraph. */
function withDirections(xml: string, node: DocNode): string {
  const paragraphs = paragraphsOf(node);
  const turned = (paragraph: ParagraphNode): boolean =>
    isRebuilt(paragraph) && paragraph.style?.rightToLeft === true;
  if (!paragraphs.some(turned)) return xml;
  const scan = scanBalancedXml(xml);
  let end = -1;
  const elements = scan.elements.filter((element) => {
    if (element.tagName !== "w:p" || element.start < end) return false;
    end = element.end;
    return true;
  });
  if (scan.malformed || elements.length !== paragraphs.length) return xml;
  let result = xml;
  for (let index = elements.length - 1; index >= 0; index -= 1) {
    const element = elements[index]!;
    const paragraph = paragraphs[index]!;
    if (!turned(paragraph) || element.selfClosing) continue;
    const held = directChildElements(scan, element).find((child) => child.tagName === "w:pPr");
    const align = writtenAlignment(paragraph.style!);
    const properties = withProperties(held ? xml.slice(held.start, held.end) : "", "w:pPr", new Map([
      ["w:bidi", "<w:bidi/>"],
      ["w:jc", align && `<w:jc w:val="${align}"/>`],
    ]));
    if (properties === undefined) continue;
    result = result.slice(0, held?.start ?? element.openEnd) + properties +
      result.slice(held?.end ?? element.openEnd);
  }
  return result;
}

/** Markup written from the document model, the way the schema has it. */
function tidied(xml: string, node?: DocNode): string {
  const named = xml.replace(/(<w:rFonts\b[^>]*\s)w:csTheme=/g, "$1w:cstheme=");
  return orderProperties(node ? withDirections(named, node) : named);
}

/**
 * The document writer saves the paragraphs and tables of a story and nothing
 * that stands around them. This puts back the content controls, custom XML
 * elements and range marks the file had there, and brings the markup of the
 * blocks that were written afresh in order.
 */
export function storyBlocks(model: DocModel, base?: OoxmlPackage) {
  const { metadata } = model;
  const document = metadata.sourcePartNames?.document ?? "word/document.xml";
  const stories = new Map<string, DocNode[]>([[document, model.nodes]]);
  for (const section of [metadata, ...(metadata.sections ?? [])]) {
    for (const part of [...section.headerSections, ...section.footerSections]) {
      if (!stories.has(part.partName)) stories.set(part.partName, part.nodes);
    }
  }
  // The page colour stands before the body, and is not written either.
  const background = /<w:background\b(?:[^>]*\/>|[\s\S]*?<\/w:background>)/
    .exec(base?.parts.get(document)?.content.split("<w:body", 1)[0] ?? "")?.[0];
  const active = new Map<string, { nodes: DocNode[]; source?: ReturnType<typeof readStory> }>();
  for (const [name, nodes] of stories) {
    const content = base?.parts.get(name)?.content;
    const read = content && (/<w:(?:sdt|customXml|altChunk)\b|"_GoBack"/.test(content) ||
      /<w:(?:bookmark|commentRange|moveFromRange|moveToRange|perm)(?:Start|End)\b/.test(content))
      ? readStory(content)
      : undefined;
    const source = read && (read.between.length > 0 || read.wrappers.length > 0) &&
      numbersMatch(nodes, read.blocks) ? read : undefined;
    if (source || nodes.some(isRebuilt) || (background && name === document)) active.set(name, { nodes, source });
  }
  const deletedComments = new Set(metadata.commentEdits?.deletedIds);

  function restore(xml: string, name = document): string {
    const story = active.get(name);
    if (!story) return xml;
    if (background && name === document && !xml.includes("<w:background")) {
      xml = xml.replace("<w:body", () => `${background}<w:body`);
    }
    const { nodes, source } = story;
    const saved = storyRoot(xml);
    if (!saved) return xml;
    const children = directChildElements(saved.scan, saved.root);
    const blocks = children.filter(isBlock);
    if (blocks.length !== nodes.length) return nodes.some(isRebuilt) ? tidied(xml) : xml;
    const kept = new Set(children.filter((child) => BETWEEN.test(child.tagName))
      .map((child) => xml.slice(child.start, child.end)));
    const around = source && placed(
      nodes,
      { ...source, between: source.between.filter((item) => !kept.has(item.xml)) },
      deletedComments,
      saved.declared,
      (first, last) => textOf(xml.slice(blocks[first]!.start, blocks[last]!.end))
    );
    let result = "";
    let cursor = 0;
    blocks.forEach((block, index) => {
      result += xml.slice(cursor, block.start) + (around?.get(index) ?? "");
      const written = xml.slice(block.start, block.end);
      result += isRebuilt(nodes[index]!) ? tidied(written, nodes[index]) : written;
      cursor = block.end;
    });
    return result + (around?.get(blocks.length) ?? "") + xml.slice(cursor);
  }
  return { active: active.size > 0, restore };
}
