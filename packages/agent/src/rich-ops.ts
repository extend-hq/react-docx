import {
  decodeXmlText,
  type DocModel,
  type DocNode,
  type HeadingLevel,
  type ParagraphNode,
  type ParagraphStyle,
  type TableNode,
  type TextRunNode,
  type TextStyle,
} from "@extend-ai/react-docx-doc-model";
import { formatNewTable } from "./table-ops";
import { changeLayout, textStyle } from "./format";
import { indexDocxBlocks } from "./blocks";
import {
  allocateIds, blockId, invalid, requireBodyBlock, shiftSections, withBody,
  type DocxApplyOpsOptions, type OpDefinition, type Step,
} from "./op-core";

type Anchor = { before?: string; after?: string; ids?: string[] };
export type Op =
  | ({ op: "insertHtml"; rich: { html: string } } & Anchor)
  | ({ op: "insertOoxml"; rich: { ooxml: string } } & Anchor);

function properties(key: "html" | "ooxml") {
  return {
    rich: {
      type: "object",
      properties: { [key]: { type: "string" } },
      additionalProperties: false,
    },
  };
}

export const definitions: Record<Op["op"], OpDefinition> = {
  insertHtml: {
    fields: ["before", "after", "rich"], properties: properties("html"), tracking: "native", label: "Insert HTML",
    help: "Insert rich.html before or after a block, or append. Use p, div, h1–h6, simple ul/ol lists or rectangular tables with inline text, br, strong, em, u, s, sub, sup, mark and span. Styles support text-align and margin-top/bottom in pt on blocks, color, background-color in #RRGGBB, font-family and font-size in pt. No links or embedded content.",
  },
  insertOoxml: {
    fields: ["before", "after", "rich"], properties: properties("ooxml"), tracking: "native", label: "Insert Word markup",
    help: "Insert rich.ooxml before or after a block, or append. Use w:p, w:r, w:t, w:br, w:tab, w:pPr (pStyle, jc, spacing, ind, keepNext, keepLines, pageBreakBefore, widowControl), w:rPr (b, i, u, strike, caps, smallCaps, rFonts, sz, color, highlight, vertAlign), or rectangular w:tbl/tr/tc with paragraphs. No relationships or other markup.",
  },
};

export function parse(value: Record<string, unknown>): Op {
  const before = blockId(value, "before", false);
  const after = blockId(value, "after", false);
  if (before && after) throw invalid('Give either "before" or "after".');
  const { ids, rich } = value;
  const anchor = { before, after, ...(ids ? { ids: ids as string[] } : {}) };
  const key = value.op === "insertHtml" ? "html" : "ooxml";
  if (!rich || typeof rich !== "object" || Array.isArray(rich) || Object.keys(rich).length !== 1)
    throw invalid(`Supply only rich.${key} for this edit.`);
  const source = (rich as Record<string, unknown>)[key];
  if (!Object.hasOwn(rich, key) || typeof source !== "string" || !source.trim() || source.length > 500_000)
    throw invalid(`Supply rich.${key} with 1 to 500000 characters.`);
  return key === "html"
    ? { op: "insertHtml", rich: { html: source }, ...anchor }
    : { op: "insertOoxml", rich: { ooxml: source }, ...anchor };
}

interface Element {
  tag: string;
  attrs: Record<string, string>;
  children: (Element | string)[];
}

const WORD_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const BAD_CHAR = /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u;

function decode(raw: string, html: boolean): string {
  if (html) raw = raw.replaceAll("&nbsp;", "\u00a0");
  if (/&(?!(?:#x[\da-fA-F]+|#\d+|amp|lt|gt|quot|apos);)/.test(raw))
    throw invalid("Unknown character entity. Escape literal ampersands as &amp;.");
  for (const m of raw.matchAll(/&#(x[\da-fA-F]+|\d+);/g)) {
    const n = Number(m[1].startsWith("x") ? "0" + m[1] : m[1]);
    if (!n || n > 0x10ffff || (n >= 0xd800 && n <= 0xdfff))
      throw invalid("Invalid character reference.");
  }
  const result = decodeXmlText(raw);
  if (BAD_CHAR.test(result)) throw invalid("Invalid character in rich text.");
  return result;
}

// Parse a bounded fragment without a browser, network access, or XML expansion.
// Only the properties converted to model values below reach the document.
function fragment(input: string, html: boolean): Element {
  const root: Element = { tag: "", attrs: {}, children: [] };
  const stack = [root];
  const tag = /<(\/?)([a-zA-Z][\w:-]*)/y;
  const attr = /[ \t\r\n]+([\w:-]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"<]*)"|'([^'<]*)')/y;
  const end = /[ \t\r\n]*(\/?)>/y;
  const name = (s: string) => html ? s.toLowerCase() : s;
  let count = 0;
  for (let at = 0; at < input.length; ) {
    const parent = stack[stack.length - 1];
    if (input[at] !== "<") {
      const next = input.indexOf("<", at);
      const raw = input.slice(at, next < 0 ? input.length : next);
      if (!html && raw.includes("]]>")) throw invalid("Invalid XML text.");
      parent.children.push(decode(raw, html));
      at += raw.length;
      continue;
    }
    tag.lastIndex = at;
    const match = tag.exec(input);
    if (!match) throw invalid("Only elements and escaped text can be inserted.");
    const key = name(match[2]);
    at = tag.lastIndex;
    const attrs: Record<string, string> = Object.create(null);
    if (!match[1]) {
      while (true) {
        attr.lastIndex = at;
        const a = attr.exec(input);
        if (!a) break;
        const k = name(a[1]);
        if (Object.hasOwn(attrs, k)) throw invalid("Duplicate attribute.");
        attrs[k] = decode(a[2] ?? a[3], html);
        at = attr.lastIndex;
      }
      if (!html && attrs["xmlns:w"] === WORD_NAMESPACE) delete attrs["xmlns:w"];
    }
    end.lastIndex = at;
    const close = end.exec(input);
    if (!close) throw invalid("Malformed tag. Use quoted attribute values.");
    at = end.lastIndex;
    if (match[1]) {
      if (close[1] || key !== parent.tag) throw invalid("Mismatched closing tag.");
      stack.pop();
      continue;
    }
    if (++count > 10_000 || stack.length > 32)
      throw invalid("Too many elements or nesting levels in rich text.");
    const el = { tag: key, attrs, children: [] };
    parent.children.push(el);
    if (!close[1] && !(html && key === "br")) stack.push(el);
  }
  if (stack.length !== 1) throw invalid("Unclosed tag in rich text.");
  return root;
}

function attributes(el: Element, ...allowed: string[]) {
  if (Object.keys(el.attrs).some((key) => !allowed.includes(key)))
    throw invalid(`Unsupported attribute on <${el.tag.slice(0, 64)}>.`);
  return el.attrs;
}

function elements(el: Element): Element[] {
  const result: Element[] = [];
  for (const child of el.children) {
    if (typeof child !== "string") result.push(child);
    else if (/[^ \t\r\n]/.test(child)) throw invalid("Unexpected text outside a text element.");
  }
  return result;
}

function unsupported(el: Element): never {
  throw invalid(`Unsupported rich content <${el.tag.slice(0, 64)}> at this position.`);
}

function align(value: string) {
  if (value === "center" || value === "right" || value === "left" || value === "justify")
    return value;
  throw invalid("Invalid paragraph alignment.");
}

function styledParagraph(model: DocModel, styleId: string): ParagraphStyle {
  const definition = model.metadata.paragraphStyles.find((s) => s.id === styleId);
  const level = /^Heading([1-9])$/.exec(styleId);
  if (!definition && !level && styleId !== "Normal") throw invalid("Unknown paragraph style.");
  return {
    styleId,
    styleName: definition?.name ?? (level ? "Heading " + level[1] : styleId),
    headingLevel: definition?.headingLevel ?? (level ? Number(level[1]) as HeadingLevel : undefined),
  };
}

function paragraph(style: ParagraphStyle, runs: TextRunNode[]): ParagraphNode {
  return {
    type: "paragraph",
    ...(Object.keys(style).length ? { style } : {}),
    children: runs.length ? runs : [{ type: "text", text: "" }],
  };
}

function fontFamily(name: string) {
  if (!/^[\p{L}\p{N}][\p{L}\p{N} ._-]{0,127}$/u.test(name))
    throw invalid("Use a single font family name.");
  return name;
}

function htmlFormatting(el: Element): TextStyle {
  attributes(el, "style");
  const style = css(el.attrs.style);
  switch (el.tag) {
    case "b": case "strong": style.bold = true; break;
    case "i": case "em": style.italic = true; break;
    case "u": style.underline = true; break;
    case "s": case "strike": case "del": style.strike = true; break;
    case "sub": style.verticalAlign = "subscript"; break;
    case "sup": style.verticalAlign = "superscript"; break;
    case "mark": style.highlight = "yellow"; break;
    case "span": break;
    default: unsupported(el);
  }
  return style;
}

function css(input?: string, paragraphStyle?: ParagraphStyle): TextStyle {
  const style: TextStyle = {};
  for (const part of input?.split(";") ?? []) {
    if (!part.trim()) continue;
    const [property, raw, extra] = part.split(":").map((v) => v.trim());
    const key = property.toLowerCase();
    const value = raw?.toLowerCase();
    if (!value || extra !== undefined) throw invalid("Invalid inline style.");
    if (key === "color" && /^#[\da-f]{6}$/.test(value)) style.color = value;
    else if (key === "text-align" && paragraphStyle) paragraphStyle.align = align(value);
    else if (paragraphStyle && (key === "margin-top" || key === "margin-bottom")) {
      if (!/^(?:0|\d+(?:\.\d+)?pt)$/.test(value)) throw invalid("Use nonnegative point values for paragraph margins.");
      const size = Math.round(Number.parseFloat(value) * 20);
      if (size > 31680) throw invalid("Paragraph margin is too large.");
      const spacing = paragraphStyle.spacing ??= {};
      if (key === "margin-top") {
        spacing.beforeTwips = size;
        spacing.beforeAutoSpacing = false;
      } else {
        spacing.afterTwips = size;
        spacing.afterAutoSpacing = false;
      }
    } else if (key === "font-family") style.fontFamily = fontFamily(raw);
    else if (key === "background-color" && /^#[\da-f]{6}$/.test(value))
      (paragraphStyle ?? style).backgroundColor = value;
    else if (key === "font-weight" && (value === "bold" || value === "700")) style.bold = true;
    else if (key === "font-style" && value === "italic") style.italic = true;
    else if (key === "text-decoration" && value === "underline") style.underline = true;
    else if (key === "text-decoration" && value === "line-through") style.strike = true;
    else if (key === "font-size" && /^\d+(?:\.5)?pt$/.test(value)) {
      const fontSizePt = Number(value.slice(0, -2));
      textStyle.parse({ fontSizePt }, invalid);
      style.fontSizePt = fontSizePt;
    } else throw invalid("Unsupported inline style.");
  }
  return style;
}

function htmlParagraph(model: DocModel, el: Element, headerCell = false): ParagraphNode {
  const style: ParagraphStyle = /^h[1-6]$/.test(el.tag) ? styledParagraph(model, "Heading" + el.tag[1]) : {};
  const attrs = attributes(el, "align", "style");
  if (attrs.align !== undefined) style.align = align(attrs.align);
  const runs: TextRunNode[] = [];
  let lineStart = true;
  let pending: TextStyle | undefined;
  function add(text: string, format: TextStyle) {
    const last = runs.at(-1);
    if (last && last.style === format) last.text += text;
    else runs.push({ type: "text", text, style: format });
  }
  function visit(parent: Element, format: TextStyle) {
    for (const child of parent.children) {
      if (typeof child === "string") {
        const value = child.replace(/[ \t\r\n]+/g, " ");
        const body = value.replace(/^ | $/g, "");
        if (!lineStart && value.startsWith(" ")) pending ??= format;
        if (body) {
          if (pending) add(" ", pending);
          add(body, format);
          lineStart = false;
          pending = undefined;
        }
        if (!lineStart && value.endsWith(" ")) pending ??= format;
      } else if (child.tag === "br") {
        attributes(child);
        add("\n", format);
        lineStart = true;
        pending = undefined;
      } else {
        visit(child, { ...format, ...htmlFormatting(child) });
      }
    }
  }
  const inherited = model.metadata.paragraphStyles.find((s) => s.id === style.styleId)?.runStyle;
  const initial = inherited ?? (headerCell || style.headingLevel ? { bold: true } : {});
  visit(el, { ...initial, ...css(attrs.style, style) });
  return paragraph(style, runs);
}

function table(rows: ParagraphNode[][][]): TableNode {
  const columns = rows[0]?.length;
  if (!columns || columns > 63 || rows.some((r) => r.length !== columns || r.some((c) => !c.length)))
    throw invalid("Use a rectangular table with 1–63 cells per row and paragraphs in every cell.");
  return {
    type: "table",
    style: { layout: "autofit", columnWidthsTwips: Array(columns).fill(Math.floor(8640 / columns)) },
    rows: rows.map((row) => ({
      type: "table-row",
      cells: row.map((nodes) => ({ type: "table-cell", nodes })),
    })),
  };
}

function htmlTable(model: DocModel, el: Element) {
  attributes(el);
  const rows = elements(el).flatMap((row) => {
    if (row.tag === "thead" || row.tag === "tbody" || row.tag === "tfoot") {
      attributes(row);
      return elements(row);
    }
    return [row];
  });
  const result = table(rows.map((row) => {
    if (row.tag !== "tr") unsupported(row);
    attributes(row);
    return elements(row).map((cell) => {
      if (cell.tag !== "td" && cell.tag !== "th") unsupported(cell);
      if (cell.children.some((c) => typeof c !== "string" && c.tag === "p")) {
        attributes(cell);
        return elements(cell).map((p) => {
          if (p.tag !== "p") unsupported(p);
          return htmlParagraph(model, p, cell.tag === "th");
        });
      }
      return [htmlParagraph(model, cell, cell.tag === "th")];
    });
  }));
  return formatNewTable(result, undefined, model, {});
}

function htmlBlocks(model: DocModel, root: Element) {
  const nodes: DocNode[] = [];
  let lists = 0;
  const inline: Element = { tag: "", attrs: {}, children: [] };
  function flush() {
    if (inline.children.some((c) => typeof c !== "string" || /[^ \t\r\n]/.test(c)))
      nodes.push(htmlParagraph(model, inline));
    inline.children = [];
  }
  for (const el of root.children) {
    if (typeof el === "string" || !/^(?:p|div|h[1-6]|ol|ul|table)$/.test(el.tag)) {
      inline.children.push(el);
      continue;
    }
    flush();
    if (el.tag === "table") {
      nodes.push(htmlTable(model, el));
    } else if (el.tag === "ol" || el.tag === "ul") {
      if (++lists > 128) throw invalid("Insert at most 128 separate lists at a time.");
      attributes(el);
      const items = elements(el);
      if (!items.length) throw invalid("Supply at least one list item.");
      const layout = changeLayout(model, {}, { list: el.tag === "ol" ? "decimal" : "bullet" }, true);
      model = layout.model;
      for (const item of items) {
        if (item.tag !== "li") unsupported(item);
        const p = htmlParagraph(model, item);
        p.style = { ...p.style, ...layout.style };
        nodes.push(p);
      }
    } else {
      nodes.push(htmlParagraph(model, el));
    }
  }
  flush();
  return { model, nodes };
}

function wordProperties(el: Element) {
  attributes(el);
  const seen = new Set<string>();
  const children = elements(el);
  for (const prop of children) {
    if (seen.has(prop.tag) || elements(prop).length) unsupported(prop);
    seen.add(prop.tag);
  }
  return children;
}

function wordValue(el: Element, fallback?: string) {
  const value = attributes(el, "w:val")["w:val"] ?? fallback;
  if (!value) throw invalid(`Missing w:val on <${el.tag.slice(0, 64)}>.`);
  return value;
}

function enabled(el: Element) {
  if (!["1", "true", "on"].includes(wordValue(el, "1")))
    throw invalid("Only enabled formatting flags are supported.");
  return true;
}

function wordRunStyle(el: Element, inherited?: TextStyle): TextStyle {
  const style = { ...inherited };
  for (const prop of wordProperties(el)) {
    switch (prop.tag) {
      case "w:b": style.bold = enabled(prop); break;
      case "w:i": style.italic = enabled(prop); break;
      case "w:strike": style.strike = enabled(prop); break;
      case "w:caps": style.allCaps = enabled(prop); break;
      case "w:smallCaps": style.smallCaps = enabled(prop); break;
      case "w:rFonts": {
        const attrs = attributes(prop, "w:ascii", "w:hAnsi", "w:eastAsia", "w:cs");
        if (!Object.keys(attrs).length) unsupported(prop);
        if (attrs["w:ascii"] !== undefined) style.fontFamilyAscii = fontFamily(attrs["w:ascii"]);
        if (attrs["w:hAnsi"] !== undefined) style.fontFamilyHAnsi = fontFamily(attrs["w:hAnsi"]);
        if (attrs["w:eastAsia"] !== undefined) style.fontFamilyEastAsia = fontFamily(attrs["w:eastAsia"]);
        if (attrs["w:cs"] !== undefined) style.fontFamilyCs = fontFamily(attrs["w:cs"]);
        style.fontFamily = style.fontFamilyAscii ?? style.fontFamilyHAnsi ?? style.fontFamilyEastAsia ?? style.fontFamilyCs;
        style.sourceFontFamily = style.fontFamily;
        break;
      }
      case "w:u":
        if (wordValue(prop, "single") !== "single") unsupported(prop);
        style.underline = true;
        break;
      case "w:sz": {
        const size = wordValue(prop);
        if (!/^\d+$/.test(size)) unsupported(prop);
        const fontSizePt = Number(size) / 2;
        textStyle.parse({ fontSizePt }, invalid);
        style.fontSizePt = fontSizePt;
        break;
      }
      case "w:color": {
        const color = "#" + wordValue(prop);
        textStyle.parse({ color }, invalid);
        style.color = color;
        break;
      }
      case "w:highlight": {
        const highlight = wordValue(prop);
        if (highlight === "none") unsupported(prop);
        textStyle.parse({ highlight }, invalid);
        style.highlight = highlight;
        break;
      }
      case "w:vertAlign": {
        const value = wordValue(prop);
        if (value !== "superscript" && value !== "subscript") unsupported(prop);
        style.verticalAlign = value;
        break;
      }
      default: unsupported(prop);
    }
  }
  return style;
}

function wordParagraphStyle(model: DocModel, el: Element): ParagraphStyle {
  let style: ParagraphStyle = {};
  for (const prop of wordProperties(el)) {
    switch (prop.tag) {
      case "w:pStyle":
        style = { ...style, ...styledParagraph(model, wordValue(prop)) };
        break;
      case "w:jc": {
        const value = wordValue(prop);
        style.align = value === "both" ? "justify" : align(value);
        break;
      }
      case "w:spacing": {
        const attrs = attributes(prop, "w:before", "w:after", "w:line", "w:lineRule");
        const rule = attrs["w:lineRule"];
        if (rule !== undefined && (attrs["w:line"] === undefined ||
            (rule !== "auto" && rule !== "atLeast" && rule !== "exact"))) unsupported(prop);
        style.spacing = {
          beforeTwips: twips(attrs["w:before"]),
          afterTwips: twips(attrs["w:after"]),
          lineTwips: twips(attrs["w:line"]),
          lineRule: rule,
        };
        break;
      }
      case "w:ind": {
        const attrs = attributes(prop, "w:left", "w:right", "w:firstLine", "w:hanging");
        if (attrs["w:firstLine"] !== undefined && attrs["w:hanging"] !== undefined) unsupported(prop);
        style.indent = {
          leftTwips: twips(attrs["w:left"], true),
          rightTwips: twips(attrs["w:right"], true),
          firstLineTwips: twips(attrs["w:firstLine"]),
          hangingTwips: twips(attrs["w:hanging"]),
        };
        break;
      }
      case "w:keepNext": style.keepNext = enabled(prop); break;
      case "w:keepLines": style.keepLines = enabled(prop); break;
      case "w:pageBreakBefore": style.pageBreakBefore = enabled(prop); break;
      case "w:widowControl": style.widowControl = enabled(prop); break;
      default: unsupported(prop);
    }
  }
  return style;
}

function twips(value: string | undefined, signed = false) {
  if (value === undefined) return undefined;
  if (!/^-?\d+$/.test(value) || Number(value) > 31680 || Number(value) < (signed ? -31680 : 0))
    throw invalid("Invalid spacing or indentation.");
  return Number(value);
}

function wordParagraph(model: DocModel, el: Element): ParagraphNode {
  if (el.tag !== "w:p") unsupported(el);
  attributes(el);
  const children = elements(el);
  const style: ParagraphStyle = children[0]?.tag === "w:pPr" ? wordParagraphStyle(model, children.shift()!) : {};
  const inherited = model.metadata.paragraphStyles.find((s) => s.id === style.styleId)?.runStyle;
  const runs = children.map((r): TextRunNode => {
    if (r.tag !== "w:r") unsupported(r);
    attributes(r);
    const parts = elements(r);
    const format = parts[0]?.tag === "w:rPr" ? wordRunStyle(parts.shift()!, inherited) : inherited;
    const text = parts.map((part) => {
      if (part.tag === "w:t") {
        const space = attributes(part, "xml:space")["xml:space"];
        if (space !== undefined && space !== "preserve" && space !== "default") unsupported(part);
        if (part.children.some((item) => typeof item !== "string")) unsupported(part);
        return part.children.join("").replace(/\r\n?/g, "\n");
      }
      attributes(part);
      if (part.children.length) unsupported(part);
      if (part.tag === "w:tab") return "\t";
      if (part.tag === "w:br" || part.tag === "w:cr") return "\n";
      unsupported(part);
    }).join("");
    return { type: "text", text, ...(format ? { style: format } : {}) };
  });
  return paragraph(style, runs);
}

function wordTable(model: DocModel, block: Element): TableNode {
  attributes(block);
  const rows = elements(block);
  let auto = false;
  if (rows[0]?.tag === "w:tblPr") {
    for (const prop of wordProperties(rows.shift()!)) {
      if (prop.tag !== "w:tblW") unsupported(prop);
      const attrs = attributes(prop, "w:type", "w:w");
      if (attrs["w:type"] !== "auto" || (attrs["w:w"] ?? "0") !== "0") unsupported(prop);
      auto = true;
    }
  }
  let widths: number[] | undefined;
  if (rows[0]?.tag === "w:tblGrid") {
    const grid = rows.shift()!;
    attributes(grid);
    widths = elements(grid).map((col) => {
      if (col.tag !== "w:gridCol" || elements(col).length) unsupported(col);
      const width = twips(attributes(col, "w:w")["w:w"]);
      if (!width) unsupported(col);
      return width;
    });
  }
  const result = table(rows.map((row) => {
    if (row.tag !== "w:tr") unsupported(row);
    attributes(row);
    return elements(row).map((cell, column) => {
      if (cell.tag !== "w:tc") unsupported(cell);
      attributes(cell);
      const children = elements(cell);
      if (children[0]?.tag === "w:tcPr") {
        for (const prop of wordProperties(children.shift()!)) {
          if (prop.tag !== "w:tcW") unsupported(prop);
          const attrs = attributes(prop, "w:type", "w:w");
          if (attrs["w:type"] !== "dxa" || !widths || twips(attrs["w:w"]) !== widths[column])
            unsupported(prop);
        }
      }
      return children.map((p) => wordParagraph(model, p));
    });
  }));
  if (auto) result.style!.preferredWidth = { type: "auto" };
  if (widths) {
    if (widths.length !== result.rows[0].cells.length) throw invalid("Table grid and cell counts must match.");
    result.style!.columnWidthsTwips = widths;
    for (const row of result.rows) row.cells.forEach((cell, i) => {
      cell.style = { widthTwips: widths![i] };
    });
  }
  return result;
}

function wordBlocks(model: DocModel, root: Element): DocNode[] {
  let blocks = elements(root);
  for (const wrapper of ["w:document", "w:body"]) {
    if (blocks.length === 1 && blocks[0].tag === wrapper) {
      attributes(blocks[0]);
      blocks = elements(blocks[0]);
    }
  }
  return blocks.map((block) =>
    block.tag === "w:tbl" ? wordTable(model, block) : wordParagraph(model, block)
  );
}

export function apply(model: DocModel, op: Op, _options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const ref = op.before ?? op.after;
  const position = ref
    ? requireBodyBlock(index, ref, "Use a body block for rich insertion.").bodyIndex + (op.after ? 1 : 0)
    : model.nodes.length;
  const inserted = op.op === "insertHtml"
    ? htmlBlocks(model, fragment(op.rich.html, true))
    : { model, nodes: wordBlocks(model, fragment(op.rich.ooxml, false)) };
  const { nodes } = inserted;
  if (!nodes.length) throw invalid("Supply at least one paragraph or table.");
  const blocks: DocNode[] = [];
  for (const node of nodes) {
    blocks.push(node);
    if (node.type === "table") {
      for (const row of node.rows) for (const cell of row.cells) blocks.push(...cell.nodes);
    }
  }
  const created = allocateIds(index, blocks.length, op.ids);
  blocks.forEach((node, i) => { node.blockId = created[i]; });
  const next = [...model.nodes.slice(0, position), ...nodes, ...model.nodes.slice(position)];
  return {
    model: withBody(inserted.model, next, shiftSections(model, position, nodes.length)),
    result: { op: op.op, changed: [], created, removed: [] },
    bodyEdit: { index: position, inserted: nodes.length, removed: 0 },
  };
}
