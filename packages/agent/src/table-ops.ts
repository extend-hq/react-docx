import {
  createTableGridBorders,
  escapeXmlText,
  normalizeDocModel,
  xmlAttribute,
  type TableBorderStyle,
  type ParagraphNode,
  setXmlAttribute,
  type DocModel,
  type TableBorderSet,
  type TableBoxSpacing,
  type TableCellNode,
  type TableCellStyle,
  type TableNode,
  type TableRowStyle,
  type TableStyle,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import { prepareModelForSerialization } from "@extend-ai/react-docx-serializer";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync, wasmModelToDocumentXmlSync } from "@extend-ai/react-docx-wasm";
import { tablePhysicalGridColumnCount } from "@extend-ai/react-docx-editor-ops";
import { indexDocxBlocks } from "./blocks";
import { bindSource } from "./cell-blocks";
import {
  allocateIds,
  blockId,
  invalid,
  OpFailure,
  requireBlock,
  unchanged,
  type DocxApplyOpsOptions,
  type OpDefinition,
  type Step,
} from "./op-core";
import { openRangeKinds } from "./protect";
import { inside, xmlTree, type Tree } from "./revision-xml";
import { replaceNestedTable, shadingCells } from "./table-shading";
import type { JsonSchema } from "./tool";

type BorderSettings = { borders?: TableBorderSet & { all?: TableBorderStyle } };
interface TableLook {
  firstRow?: boolean;
  lastRow?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  bandedRows?: boolean;
  bandedColumns?: boolean;
}

export type TableSettings = BorderSettings & { look?: TableLook } & Pick<
  TableStyle,
  | "alignment"
  | "bidiVisual"
  | "layout"
  | "indentTwips"
  | "widthTwips"
  | "cellSpacingTwips"
  | "cellMarginTwips"
  | "styleId"
>;
type RowSettings = Pick<TableRowStyle, "heightTwips" | "heightRule" | "isHeader" | "cantSplit">;
type CellSettings = BorderSettings & Pick<
  TableCellStyle,
  "verticalAlign" | "textDirection" | "noWrap" | "marginTwips"
>;
type ColumnSettings = { widthTwips: number } | { columnWidthsTwips: number[] };
type Dimensions = { columns?: number; rows?: number };

type TableMetadata = { caption?: string; description?: string };
export type Op =
  | { op: "formatTable"; block: string; table: TableSettings & TableMetadata }
  | { op: "formatTableRows"; block: string; range: string; table: RowSettings }
  | { op: "formatTableColumns"; block: string; range: string; table: ColumnSettings }
  | { op: "setTableCellStyle"; block: string; range: string; table: CellSettings }
  | { op: "mergeTableCells"; block: string; range: string; ids?: string[] }
  | { op: "splitTableCell"; block: string; range: string; table?: Dimensions; ids?: string[] };

const integer = { type: "integer" };
const flag = { type: "boolean" };
const choice = (...values: string[]): JsonSchema => ({ type: "string", enum: values });
const object = (properties: Record<string, JsonSchema>, required?: string[]): JsonSchema => ({
  type: "object",
  properties,
  additionalProperties: false,
  ...(required ? { required } : {}),
});
const margins = object({ topTwips: integer, rightTwips: integer, bottomTwips: integer, leftTwips: integer });
const border = object(
  {
    type: choice(
      "none",
      "nil",
      "single",
      "double",
      "thick",
      "dotted",
      "dashed",
      "dotDash",
      "dotDotDash",
      "triple",
      "thinThickSmallGap",
      "thickThinSmallGap",
      "thinThickThinSmallGap",
      "thinThickMediumGap",
      "thickThinMediumGap",
      "thinThickThinMediumGap",
      "thinThickLargeGap",
      "thickThinLargeGap",
      "thinThickThinLargeGap",
      "threeDEmboss",
      "threeDEngrave",
      "outset",
      "inset",
      "wave",
      "doubleWave",
      "dashSmallGap",
      "dashDotStroked"
    ),
    color: { type: "string", description: "RGB #RRGGBB" },
    sizeEighthPt: { type: "integer", description: "Line weight in eighths of a point, 2–96." },
  },
  ["type"]
);
const borders = object({
  all: { ...border, description: "Set every grid line. Explicit edges override this line. Use type none to clear." },
  top: border,
  right: border,
  bottom: border,
  left: border,
  insideH: border,
  insideV: border,
  tl2br: border,
  tr2bl: border,
});
const settings = {
  formatTable: {
    styleId: { type: "string", description: "Existing table style ID from tableStyles:true, or none to clear." },
    look: object({
      firstRow: flag, lastRow: flag, firstColumn: flag, lastColumn: flag,
      bandedRows: flag, bandedColumns: flag,
    }),
    alignment: choice("left", "center", "right"),
    layout: choice("fixed", "autofit"),
    bidiVisual: flag,
    indentTwips: integer,
    widthTwips: integer,
    cellSpacingTwips: integer,
    cellMarginTwips: margins,
    borders,
  },
  formatTableRows: {
    heightTwips: integer,
    heightRule: choice("auto", "atLeast", "exact"),
    isHeader: flag,
    cantSplit: flag,
  },
  formatTableColumns: {
    widthTwips: integer,
    columnWidthsTwips: { type: "array", items: integer },
  },
  setTableCellStyle: {
    verticalAlign: choice("top", "center", "bottom"),
    textDirection: choice("lrTb", "tbRl", "btLr", "lrTbV", "tbRlV", "tbLrV"),
    noWrap: flag,
    marginTwips: margins,
    borders,
  },
  splitTableCell: { columns: integer, rows: integer },
};
export const tableSettingsSchema = object(settings.formatTable);
const existingTableSchema = object({
  ...settings.formatTable,
  caption: { type: "string" },
  description: { type: "string" },
});
const rangeFields = ["block", "range", "table"];
export const definitions: Record<Op["op"], OpDefinition> = {
  formatTable: {
    fields: ["block", "table"],
    properties: { table: existingTableSchema },
    tracking: "native",
    label: "Format table",
    help: "Edit existing table accessibility text with table.caption or table.description (empty clears). Set table.styleId, look (header, total, banded rows or columns), alignment, layout, widthTwips, indentTwips, bidiVisual, cellSpacingTwips, cellMarginTwips or borders. Use table.borders.all for the whole grid or set individual edges including insideH and insideV. 20 twips per point.",
  },
  formatTableRows: {
    fields: rangeFields,
    properties: { table: object(settings.formatTableRows) },
    tracking: "native",
    label: "Format rows",
    help: "Use a row range or all and table.heightTwips, heightRule, isHeader (repeat leading rows), or cantSplit.",
  },
  formatTableColumns: {
    fields: rangeFields,
    properties: { table: object(settings.formatTableColumns) },
    tracking: "native",
    label: "Set column widths",
    help: "Use a physical column range or all and table.widthTwips for each column or table.columnWidthsTwips in order. Sets fixed layout.",
  },
  setTableCellStyle: {
    fields: rangeFields,
    properties: { table: object(settings.setTableCellStyle) },
    tracking: "native",
    label: "Format cells",
    help: "Use a cell range and table.verticalAlign, textDirection, noWrap, marginTwips or borders. Margins use side names ending in Twips.",
  },
  mergeTableCells: {
    fields: ["block", "range"],
    label: "Merge cells",
    help: "Merge a rectangular range of unmerged cells. Keep all content in row order in the top-left cell.",
  },
  splitTableCell: {
    fields: rangeFields,
    properties: { table: object(settings.splitTableCell) },
    label: "Split cell",
    help: "Select one cell to unmerge it, or provide table.columns and/or table.rows to subdivide an ordinary cell. Content stays in the first cell.",
  },
};

function validate(value: unknown, schema: JsonSchema, name: string) {
  const error = () => invalid("Invalid table property " + name + ".");
  if (schema.type === "object") {
    if (
      !value ||
      typeof value !== "object" ||
      Array.isArray(value) ||
      !Object.keys(value).length ||
      schema.required?.some((key) => !Object.hasOwn(value, key))
    )
      throw error();
    for (const [key, val] of Object.entries(value)) {
      if (!Object.hasOwn(schema.properties!, key)) throw invalid("Unknown table property " + key + ".");
      validate(val, schema.properties![key]!, key);
    }
  } else if (schema.type === "array") {
    if (!Array.isArray(value) || !value.length || value.length > 63) throw error();
    for (const item of value) validate(item, schema.items!, "widthTwips");
  } else if (schema.type === "integer") {
    const [min, max] =
      name === "sizeEighthPt"
        ? [2, 96]
        : name === "columns" || name === "rows"
        ? [1, 63]
        : name === "indentTwips"
        ? [-31680, 31680]
        : name === "widthTwips" || name === "heightTwips"
        ? [1, 31680]
        : [0, 31680];
    if (typeof value !== "number" || !Number.isInteger(value) || value < min! || value > max!) throw error();
  } else if (
    typeof value !== schema.type ||
    (schema.enum && !schema.enum.includes(value)) ||
    (name === "styleId" && (!String(value).trim() || /[\x00-\x1f]/.test(String(value)))) ||
    (name === "color" && !/^#[0-9a-f]{6}$/i.test(String(value)))
  )
    throw error();
}

function expandBorders(settings: BorderSettings, cells: boolean) {
  if (!settings.borders) return;
  const { all, ...edges } = settings.borders;
  if (!cells && (edges.tl2br || edges.tr2bl)) throw invalid("Diagonal borders apply to cells only.");
  const grid = all ? createTableGridBorders(all) : {};
  if (cells) {
    delete grid.insideH;
    delete grid.insideV;
  }
  settings.borders = { ...grid, ...edges };
  for (const line of Object.values(settings.borders)) {
    if (line.color) line.color = line.color.toUpperCase();
  }
}

export function parseTableSettings(value: unknown): TableSettings {
  validate(value, tableSettingsSchema, "table");
  const settings = structuredClone(value) as TableSettings;
  expandBorders(settings, false);
  return settings;
}

export function parse(value: Record<string, unknown>): Op {
  const block = blockId(value, "block", true);
  const { range } = value;
  const op = value.op as Op["op"];
  if (op !== "formatTable" && (typeof range !== "string" || !range.length))
    throw invalid("Supply a one-based table range.");
  const table = value.table ?? undefined;
  if (op === "formatTable") {
    validate(table, existingTableSchema, "table");
    const settings = structuredClone(table) as TableSettings & TableMetadata;
    for (const text of [settings.caption, settings.description]) {
      if (text !== undefined && /[\x00-\x1f\ud800-\udfff\ufffe\uffff]/u.test(text))
        throw invalid("Invalid table accessibility text.");
    }
    expandBorders(settings, false);
    return { op, block, table: settings };
  }
  if (op !== "mergeTableCells" && (op !== "splitTableCell" || table !== undefined))
    validate(table, definitions[op].properties!.table!, "table");
  const parsed = {
    op,
    block,
    range,
    ...(table !== undefined && { table: structuredClone(table) }),
    ...(Array.isArray(value.ids) && { ids: value.ids.slice() }),
  } as Op;
  if (
    parsed.op === "formatTableColumns" &&
    "widthTwips" in parsed.table &&
    "columnWidthsTwips" in parsed.table
  )
    throw invalid("Give either a width or a list of widths.");
  if (parsed.op === "formatTableRows" && parsed.table.heightRule === "auto" && parsed.table.heightTwips)
    throw invalid("Automatic row height cannot have a fixed value.");
  if (parsed.op === "setTableCellStyle") expandBorders(parsed.table, true);
  return parsed;
}

type Fail = (message: string) => Error;
type Element = XmlElementRange;
interface Changes {
  [name: string]: string | Changes;
}
const order: Record<string, string[]> = {
  tblPr:
    "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange".split(
      " "
    ),
  trPr: "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange".split(
    " "
  ),
  tcPr: "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange".split(
    " "
  ),
  tblBorders: "top left start bottom right end insideH insideV".split(" "),
  tcBorders: "top left start bottom right end insideH insideV tl2br tr2bl".split(" "),
  tblCellMar: "top left start bottom right end".split(" "),
  tcMar: "top left start bottom right end".split(" "),
};
const val = (name: string, value: string | boolean | number) =>
  `<w:${name} w:val="${typeof value === "boolean" ? Number(value) : value}"/>`;
const dxa = (name: string, width: number) => `<w:${name} w:w="${width}" w:type="dxa"/>`;
function marginXml(margin: TableBoxSpacing) {
  return Object.fromEntries(
    Object.entries(margin).map(([key, width]) => {
      const side = key.slice(0, -5);
      return [side, dxa(side, width)];
    })
  );
}
function borderXml(borders: TableBorderSet) {
  return Object.fromEntries(
    Object.entries(borders).map(([key, border]) => {
      const size = border.sizeEighthPt === undefined ? "" : ` w:sz="${border.sizeEighthPt}"`;
      const color = border.color ? ` w:color="${border.color.slice(1).toUpperCase()}"` : "";
      return [key, `<w:${key} w:val="${border.type}"${size}${color}/>`];
    })
  );
}

function child(tree: Tree, parent: Element, tag: string) {
  return tree.children(parent).find((el) => el.tagName === "w:" + tag);
}

/** Change just the requested direct properties and leave inherited settings inherited. */
function propertiesXml(
  tree: Tree,
  props: Element | undefined,
  tag: string,
  updates: Changes,
  unsupported: Fail
): string {
  if (props && child(tree, props, tag + "Change"))
    throw unsupported("Review pending table formatting before changing these properties.");
  const children = props ? tree.children(props) : [];
  const rank = (name: string) => order[tag]!.indexOf(name);
  const parts: { name: string; xml: string; el?: Element }[] = children.map((el) => ({
    name: el.tagName.slice(2),
    xml: tree.raw(el),
    el,
  }));
  for (const [name, change] of Object.entries(updates)) {
    const alias = name === "left" ? "w:start" : name === "right" ? "w:end" : undefined;
    const matches = parts.filter(
      (item) => item.el?.tagName === "w:" + name || (alias && item.el?.tagName === alias)
    );
    if (matches.length > 1) throw unsupported("Cannot safely edit duplicate table properties.");
    const previous = matches[0];
    const xml =
      typeof change === "string" ? change : propertiesXml(tree, previous?.el, name, change, unsupported);
    if (previous) previous.xml = xml;
    else {
      const at = parts.findIndex((item) => rank(item.name) > rank(name));
      parts.splice(at < 0 ? parts.length : at, 0, { name, xml, el: undefined });
    }
  }
  const original = props ? tree.inner(props) : "";
  let body = "",
    cursor = 0;
  for (const part of parts) {
    if (props && part.el) {
      body += original.slice(cursor, part.el.start - props.openEnd);
      cursor = part.el.end - props.openEnd;
    }
    body += part.xml;
  }
  body += original.slice(cursor);
  return props ? inside(props, body) : `<w:${tag}>${body}</w:${tag}>`;
}

/** Resolve rows and cells before editing, preserving markup outside the selected regions. */
function source(table: TableNode, unsupported: Fail) {
  if (!table.sourceXml) return;
  const xml = table.sourceXml;
  let tree: Tree;
  try {
    tree = xmlTree(xml);
  } catch {
    throw unsupported("The table markup is malformed.");
  }
  const rows = tree.children(tree.root).filter((row) => {
    if (row.tagName !== "w:tr") return false;
    const trPr = child(tree, row, "trPr");
    return !trPr || !child(tree, trPr, "del");
  });
  const cells = rows.map((row) => tree.children(row).filter((el) => el.tagName === "w:tc"));
  if (
    tree.root.tagName !== "w:tbl" ||
    rows.length !== table.rows.length ||
    cells.some((row, i) => row.length !== table.rows[i]!.cells.length || row.some((cell) => cell.selfClosing))
  )
    throw unsupported("Cannot map the table structure to the original markup.");
  const patches: { start: number; end: number; xml: string }[] = [];
  function property(parent: Element, tag: string, changes: Changes) {
    if (!Object.keys(changes).length) return;
    const props = child(tree, parent, tag);
    const start =
      props?.start ?? (tag === "trPr" ? child(tree, parent, "tblPrEx")?.end : undefined) ?? parent.openEnd;
    patches.push({
      start,
      end: props?.end ?? start,
      xml: propertiesXml(tree, props, tag, changes, unsupported),
    });
  }
  function grid(widths: number[], insertAt?: number) {
    const grid = child(tree, tree.root, "tblGrid");
    const old = grid ? tree.children(grid) : [];
    if (old.some((el) => el.tagName !== "w:gridCol"))
      throw unsupported("Cannot safely replace a grid with pending changes or extensions.");
    const start = grid?.start ?? child(tree, tree.root, "tblPr")?.end ?? tree.root.openEnd;
    const body = widths
      .map((width, i) => {
        const extra = widths.length - old.length;
        const col =
          insertAt === undefined || i < insertAt ? old[i] : i < insertAt + extra ? undefined : old[i - extra];
        return col
          ? setXmlAttribute(col.openTag, "w:w", String(width)) +
              (col.selfClosing ? "" : tree.inner(col) + "</w:gridCol>")
          : `<w:gridCol w:w="${width}"/>`;
      })
      .join("");
    patches.push({
      start,
      end: grid?.end ?? start,
      xml: grid ? inside(grid, body) : "<w:tblGrid>" + body + "</w:tblGrid>",
    });
  }
  function content(cell: Element) {
    const props = child(tree, cell, "tcPr");
    if (props && tree.children(cell)[0] !== props)
      throw unsupported("Cannot safely move content preceding cell properties.");
    return xml.slice(props?.end ?? cell.openEnd, cell.closeStart);
  }
  function writeCell(cell: Element, changes: Changes, body: string, newCell = false) {
    if (newCell && /\sxmlns[:=]/.test(cell.openTag))
      throw unsupported("Cannot copy cell properties with local namespace bindings.");
    const properties = propertiesXml(tree, child(tree, cell, "tcPr"), "tcPr", changes, unsupported);
    return newCell ? "<w:tc>" + properties + body + "</w:tc>" : inside(cell, properties + body);
  }
  function result() {
    let cursor = 0,
      output = "";
    for (const patch of patches.sort((a, b) => a.start - b.start || a.end - b.end)) {
      if (cursor > patch.start) throw unsupported("Overlapping table edits.");
      output += xml.slice(cursor, patch.start) + patch.xml;
      cursor = patch.end;
    }
    const updated = output + xml.slice(cursor);
    for (const { sourceParagraphXml } of table.sourceTextPatches ?? []) {
      const at = updated.indexOf(sourceParagraphXml);
      if (at < 0 || at !== updated.lastIndexOf(sourceParagraphXml))
        throw unsupported("Cannot preserve a pending cell text edit after changing the grid.");
    }
    return updated;
  }
  return {
    tree,
    rows,
    cells,
    patches,
    content,
    writeCell,
    result,
    grid,
    table: (changes: Changes) => property(tree.root, "tblPr", changes),
    row: (r: number, changes: Changes) => property(rows[r]!, "trPr", changes),
    cell: (r: number, c: number, changes: Changes) => property(cells[r]![c]!, "tcPr", changes),
  };
}
type Source = ReturnType<typeof source>;

export function tableMetadata(table: TableNode): TableMetadata {
  if (!table.sourceXml || !/<w:tbl(?:Caption|Description)\b/.test(table.sourceXml)) return {};
  const tree = xmlTree(table.sourceXml);
  const props = child(tree, tree.root, "tblPr");
  if (!props) return {};
  const get = (tag: string) => xmlAttribute(child(tree, props, tag)?.openTag ?? "", "w:val");
  return { caption: get("tblCaption"), description: get("tblDescription") };
}

export function tableLook(style?: TableStyle): TableLook | undefined {
  const look = style?.sourceLook;
  if (!look) return;
  return {
    firstRow: look.firstRow, lastRow: look.lastRow,
    firstColumn: look.firstCol, lastColumn: look.lastCol,
    bandedRows: !look.noHBand, bandedColumns: !look.noVBand,
  };
}

function tableStyle(table: TableNode, settings: TableSettings, src: Source, metadata: Changes = {}): TableStyle {
  const { look, borders, ...patch } = settings;
  const style: TableStyle = { ...table.style, ...patch };
  const xml: Changes = {};
  if (patch.styleId !== undefined) {
    if (patch.styleId === "none") delete style.styleId;
    // The default grid on a newly created table would mask the named style.
    if (style.styleId && !table.sourceXml &&
        JSON.stringify(style.borders) === JSON.stringify(createTableGridBorders()))
      delete style.borders;
    xml.tblStyle = style.styleId ? val("tblStyle", escapeXmlText(style.styleId).replace(/"/g, "&quot;")) : "";
  }
  if (look) {
    const old = style.sourceLook;
    const flags = {
      firstRow: look.firstRow ?? old?.firstRow ?? false,
      lastRow: look.lastRow ?? old?.lastRow ?? false,
      firstCol: look.firstColumn ?? old?.firstCol ?? false,
      lastCol: look.lastColumn ?? old?.lastCol ?? false,
      noHBand: !(look.bandedRows ?? !old?.noHBand),
      noVBand: !(look.bandedColumns ?? !old?.noVBand),
    };
    style.sourceLook = { ...flags, rowBandSize: old?.rowBandSize ?? 1, colBandSize: old?.colBandSize ?? 1 };
    const mask = (flags.firstRow ? 0x20 : 0) | (flags.lastRow ? 0x40 : 0) |
      (flags.firstCol ? 0x80 : 0) | (flags.lastCol ? 0x100 : 0) |
      (flags.noHBand ? 0x200 : 0) | (flags.noVBand ? 0x400 : 0);
    xml.tblLook = val("tblLook", mask.toString(16).toUpperCase().padStart(4, "0"));
  }
  if (patch.widthTwips !== undefined) {
    style.preferredWidth = { type: "dxa", value: patch.widthTwips };
    xml.tblW = dxa("tblW", patch.widthTwips);
  }
  if (patch.layout) xml.tblLayout = `<w:tblLayout w:type="${patch.layout}"/>`;
  if (patch.alignment) xml.jc = val("jc", patch.alignment);
  if (patch.bidiVisual !== undefined) xml.bidiVisual = val("bidiVisual", patch.bidiVisual);
  if (patch.indentTwips !== undefined) xml.tblInd = dxa("tblInd", patch.indentTwips);
  if (patch.cellSpacingTwips !== undefined)
    xml.tblCellSpacing = dxa("tblCellSpacing", patch.cellSpacingTwips);
  if (patch.cellMarginTwips) {
    style.cellMarginTwips = { ...table.style?.cellMarginTwips, ...patch.cellMarginTwips };
    xml.tblCellMar = marginXml(patch.cellMarginTwips);
  }
  if (borders) {
    style.borders = { ...style.borders, ...borders };
    xml.tblBorders = borderXml(borders);
  }
  src?.table({ ...xml, ...metadata });
  return style;
}

export function tableStyles(model: DocModel, pkg?: DocxApplyOpsOptions["basePackage"]) {
  const part = model.metadata.sourcePartNames?.styles ?? "word/styles.xml";
  const xml = pkg?.parts.get(part)?.content;
  if (!xml) return [];
  let tree: Tree;
  try { tree = xmlTree(xml); } catch { return []; }
  return tree.children(tree.root).flatMap((style) => {
    if (style.tagName !== "w:style" || xmlAttribute(style.openTag, "w:type") !== "table") return [];
    const id = xmlAttribute(style.openTag, "w:styleId");
    const name = child(tree, style, "name");
    return id ? [{ id, name: (name && xmlAttribute(name.openTag, "w:val")) ?? id }] : [];
  });
}

/** Resolve inheritance with the same parser used on reopen, retaining all live edit identities. */
function resolveNamedStyle(table: TableNode, model: DocModel, options: DocxApplyOpsOptions): TableNode {
  const base = options.basePackage;
  const id = table.style?.styleId;
  if (id && !tableStyles(model, base).some((style) => style.id === id))
    throw invalid("Unknown table styleId. Use docx_read with tableStyles:true.");
  if (!base) return table;
  const name = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const pkg = mapsToWasmPackage(base);
  const metadata = { ...model.metadata, sections: undefined, sectionPropertiesXml: undefined };
  const content = wasmModelToDocumentXmlSync(prepareModelForSerialization({
    ...model, metadata, nodes: [table],
  }));
  pkg.parts[name] = { name, content };
  const parsed = normalizeDocModel(wasmBuildDocModelFromPackageSync(pkg) as DocModel).nodes[0];
  if (parsed?.type !== "table" || parsed.rows.length !== table.rows.length ||
      table.rows.some((row, r) => row.cells.length !== parsed.rows[r]!.cells.length))
    throw new OpFailure("unsupported_target", "Cannot map the styled table to the current grid.");
  const source = !table.sourceXml && parsed.sourceXml ? bindSource(table, parsed.sourceXml) : table;
  if (source.type !== "table") throw invalid("Expected a table.");
  return {
    ...source,
    style: parsed.style,
    rows: source.rows.map((row, r) => {
      const styled = parsed.rows[r]!;
      return {
        ...row, style: styled.style,
        cells: row.cells.map((cell, c) => ({ ...cell, style: styled.cells[c]!.style })),
      };
    }),
  };
}

export function formatNewTable(
  table: TableNode, settings: TableSettings = {}, model: DocModel, options: DocxApplyOpsOptions
): TableNode {
  const count = table.rows[0]!.cells.length;
  const width = settings.widthTwips ?? 8640;
  const widths = Array.from({ length: count }, (_, i) =>
    Math.round((i + 1) * width / count) - Math.round(i * width / count)
  );
  const base: TableNode = {
    ...table,
    style: {
      layout: "fixed",
      preferredWidth: { type: "pct", value: 100 },
      columnWidthsTwips: widths,
      ...(!settings.styleId && { borders: createTableGridBorders() }),
    },
  };
  const result: TableNode = {
    ...base, style: tableStyle(base, settings, undefined),
    rows: table.rows.map(row => ({
      ...row, cells: row.cells.map((cell, i) => ({
        ...cell,
        style: settings.widthTwips
          ? { widthTwips: widths[i] }
          : { preferredWidth: { type: "pct", value: 100 / count } },
      })),
    })),
  };
  return result.style?.styleId ? resolveNamedStyle(result, model, options) : result;
}

function cellStyle(cell: TableCellNode, patch: CellSettings): [TableCellStyle, Changes] {
  const style = { ...cell.style, ...patch };
  const xml: Changes = {};
  if (patch.verticalAlign) xml.vAlign = val("vAlign", patch.verticalAlign);
  if (patch.textDirection) xml.textDirection = val("textDirection", patch.textDirection);
  if (patch.noWrap !== undefined) xml.noWrap = val("noWrap", patch.noWrap);
  if (patch.marginTwips) {
    style.marginTwips = { ...cell.style?.marginTwips, ...patch.marginTwips };
    xml.tcMar = marginXml(patch.marginTwips);
  }
  if (patch.borders) {
    style.borders = { ...cell.style?.borders, ...patch.borders };
    xml.tcBorders = borderXml(patch.borders);
  }
  return [style, xml];
}

function rowStyle(old: TableRowStyle | undefined, patch: RowSettings): [TableRowStyle, Changes] {
  const style = { ...old, ...patch };
  const xml: Changes = {};
  if (patch.cantSplit !== undefined) xml.cantSplit = val("cantSplit", patch.cantSplit);
  if (patch.isHeader !== undefined) xml.tblHeader = val("tblHeader", patch.isHeader);
  if (patch.heightTwips || patch.heightRule) {
    const rule = patch.heightRule ?? (old?.heightRule === "exact" ? "exact" : "atLeast");
    style.heightRule = rule;
    if (rule === "auto") style.heightTwips = undefined;
    else if (!style.heightTwips) throw invalid("Supply a height in twips.");
    xml.trHeight = `<w:trHeight w:hRule="${rule}" w:val="${style.heightTwips ?? 0}"/>`;
  }
  return [style, xml];
}

export function tableAxis(range: string, letter: "r" | "c", size: number): [number, number] {
  const match = new RegExp("^" + letter + "([1-9]\\d*)(?::" + letter + "([1-9]\\d*))?$", "i").exec(range);
  if (range === "all" && size > 0) return [0, size];
  const start = Number(match?.[1]) - 1,
    end = Number(match?.[2] ?? match?.[1]);
  if (!match || start >= end || end > size)
    throw invalid("Use all or a valid " + (letter === "r" ? "row" : "column") + " range.");
  return [start, end];
}

const span = (cell: TableCellNode) => cell.style?.gridSpan ?? 1;
const startColumn = (row: TableNode["rows"][number], index: number) =>
  row.cells.slice(0, index).reduce((total, cell) => total + span(cell), 0);
const sum = (widths: number[]) => widths.reduce((total, width) => total + width, 0);
const divide = (total: number, count: number) =>
  Array.from({ length: count }, (_, i) => Math.floor(total / count) + Number(i < total % count));

/** Structural edits require a complete, consistent physical grid. */
function gridWidths(table: TableNode, src: Source, unsupported: Fail) {
  const count = tablePhysicalGridColumnCount(table);
  if (
    count < 1 ||
    count > 63 ||
    !table.rows.length ||
    table.reviewRows?.length ||
    table.rows.some(
      (row) =>
        row.style?.gridBefore ||
        row.style?.gridAfter ||
        startColumn(row, row.cells.length) !== count ||
        row.cells.some((c) => !Number.isInteger(span(c)) || span(c) < 1)
    )
  )
    throw unsupported("Use a complete table grid without skipped cells or pending row deletions.");
  if (src) {
    const { tree, rows, cells } = src;
    const grid = child(tree, tree.root, "tblGrid");
    if (grid && child(tree, grid, "tblGridChange"))
      throw unsupported("Review pending grid changes before restructuring the table.");
    if (
      rows.some((row, r) => {
        const trPr = child(tree, row, "trPr");
        return (
          (trPr && tree.children(trPr).some((el) => /^w:(ins|del|trPrChange)$/.test(el.tagName))) ||
          cells[r]!.some((tc) => {
            const props = child(tree, tc, "tcPr");
            return (
              props &&
              tree
                .children(props)
                .some((el) => /^w:(hMerge|cellIns|cellDel|cellMerge|tcPrChange)$/.test(el.tagName))
            );
          })
        );
      })
    )
      throw unsupported("Review pending row or cell changes and legacy merges before editing the grid.");
  }
  const widths = table.style?.columnWidthsTwips;
  if (widths?.length === count && widths.every((width) => Number.isInteger(width) && width > 0))
    return widths.slice();
  const row = table.rows.find(
    (row) => row.cells.length === count && row.cells.every((c) => c.style?.widthTwips)
  );
  return row ? row.cells.map((c) => c.style!.widthTwips!) : divide(table.style?.widthTwips || 8640, count);
}

function geometry(cell: TableCellNode, width: number, columns = 1, rows = 1, continuation = false) {
  const style: TableCellStyle = {
    ...cell.style,
    widthTwips: width,
    preferredWidth: { type: "dxa", value: width },
    gridSpan: columns > 1 ? columns : undefined,
    rowSpan: rows > 1 ? rows : undefined,
    vMergeContinuation: continuation || undefined,
  };
  const xml = {
    tcW: dxa("tcW", width),
    gridSpan: columns > 1 ? val("gridSpan", columns) : "",
    vMerge: continuation ? "<w:vMerge/>" : rows > 1 ? val("vMerge", "restart") : "",
  };
  return { style, xml };
}

function resize(table: TableNode, range: string, patch: ColumnSettings, src: Source, unsupported: Fail) {
  const widths = gridWidths(table, src, unsupported);
  const [start, end] = tableAxis(range, "c", widths.length);
  const next =
    "columnWidthsTwips" in patch
      ? patch.columnWidthsTwips
      : Array<number>(end - start).fill(patch.widthTwips);
  if (next.length !== end - start) throw invalid("Supply one width per selected column.");
  widths.splice(start, end - start, ...next);
  if (sum(widths) > 31680) throw invalid("The total table width exceeds 31680 twips.");
  const style = tableStyle(table, { layout: "fixed", widthTwips: sum(widths) }, src);
  style.columnWidthsTwips = widths;
  src?.grid(widths);
  const rows = table.rows.map((row, r) => {
    let position = 0;
    const cells = row.cells.map((cell, c) => {
      const width = sum(widths.slice(position, position + span(cell)));
      position += span(cell);
      src?.cell(r, c, { tcW: dxa("tcW", width) });
      const preferredWidth = { type: "dxa" as const, value: width };
      return { ...cell, style: { ...cell.style, widthTwips: width, preferredWidth } };
    });
    return { ...row, cells };
  });
  return { ...table, rows, style };
}

type NewCell = () => TableCellNode;
function merge(table: TableNode, range: string, src: Source, blank: NewCell, unsupported: Fail) {
  const widths = gridWidths(table, src, unsupported);
  const selection = shadingCells(table, range, invalid);
  if (selection.length < 2) throw invalid("Select at least two cells to merge.");
  const first = selection[0]!,
    last = selection.at(-1)!;
  const height = last.row - first.row + 1,
    width = last.column - first.column + 1;
  const start = startColumn(table.rows[first.row]!, first.column);
  if (
    selection.length !== width * height ||
    selection.some(
      ({ cell }) => span(cell) !== 1 || (cell.style?.rowSpan ?? 1) !== 1 || cell.style?.vMergeContinuation
    )
  )
    throw unsupported("Select a rectangular range of unmerged cells.");
  let body = "";
  const nodes: TableCellNode["nodes"] = [];
  for (const { row, column, cell } of selection) {
    if (src) {
      const tc = src.cells[row]![column]!;
      if (
        /\sxmlns[:=]/.test(tc.openTag + src.rows[row]!.openTag) ||
        src.tree.children(tc).some((el) => !["w:p", "w:tbl", "w:tcPr"].includes(el.tagName))
      )
        throw unsupported("Cannot move wrapped content between these cells.");
      const contents = src.content(tc);
      if (openRangeKinds(contents).length)
        throw unsupported("Cannot safely merge across a range that extends beyond its cell.");
      body += contents;
    }
    for (const node of cell.nodes) nodes.push(node);
  }
  const rows = table.rows.slice();
  for (let r = first.row; r <= last.row; r++) {
    const row = table.rows[r]!;
    if (startColumn(row, first.column) !== start || !row.cells[last.column])
      throw unsupported("Selected cells must align to the same grid columns.");
    const continuation = r !== first.row;
    const cell = row.cells[first.column]!;
    const { style, xml } = geometry(
      cell,
      sum(widths.slice(start, start + width)),
      width,
      continuation ? 1 : height,
      continuation
    );
    const cells = row.cells.slice();
    cells.splice(first.column, width, { ...cell, style, nodes: continuation ? blank().nodes : nodes });
    rows[r] = { ...row, cells };
    if (src) {
      const left = src.cells[r]![first.column]!,
        right = src.cells[r]![last.column]!;
      if (
        src.tree
          .children(src.rows[r]!)
          .some((el) => el.start >= left.start && el.end <= right.end && el.tagName !== "w:tc")
      )
        throw unsupported("Cannot merge across annotations between cells.");
      src.patches.push({
        start: left.start,
        end: right.end,
        xml: src.writeCell(left, xml, continuation ? "<w:p/>" : body),
      });
    }
  }
  return { ...table, rows };
}

/** Restore all columns and rows of an existing merge without deleting continuation content. */
function unmerge(
  table: TableNode,
  widths: number[],
  r: number,
  c: number,
  src: Source,
  blank: NewCell,
  unsupported: Fail
) {
  const rows = table.rows.slice();
  const anchor = rows[r]!.cells[c]!,
    columns = span(anchor),
    height = anchor.style?.rowSpan ?? 1;
  const start = startColumn(rows[r]!, c);
  if (r + height > rows.length) throw unsupported("The merged cell extends past the last row.");
  for (let i = r; i < r + height; i++) {
    const row = rows[i]!;
    let at = 0;
    const index = row.cells.findIndex((cell) => {
      const found = at === start;
      at += span(cell);
      return found;
    });
    const cell = row.cells[index];
    if (!cell || span(cell) !== columns || (i > r && !cell.style?.vMergeContinuation))
      throw unsupported("The merged cell has inconsistent continuation rows.");
    const tc = src?.cells[i]![index];
    let xml = "";
    const parts = widths.slice(start, start + columns).map((width, j) => {
      const shape = geometry(cell, width);
      if (src && tc) xml += src.writeCell(tc, shape.xml, j ? "<w:p/>" : src.content(tc), j > 0);
      return { ...(j ? blank() : cell), style: shape.style };
    });
    const cells = row.cells.slice();
    cells.splice(index, 1, ...parts);
    rows[i] = { ...row, cells };
    if (tc) src!.patches.push({ start: tc.start, end: tc.end, xml });
  }
  return { ...table, rows };
}

function split(
  table: TableNode,
  op: Extract<Op, { op: "splitTableCell" }>,
  src: Source,
  blank: NewCell,
  unsupported: Fail
) {
  const widths = gridWidths(table, src, unsupported);
  const selection = shadingCells(table, op.range, invalid);
  if (selection.length !== 1) throw invalid("Select one cell to split.");
  const { row: r, column: c, cell } = selection[0]!;
  if (cell.style?.vMergeContinuation) throw invalid("Select the top-left cell of the merge.");
  if (span(cell) > 1 || (cell.style?.rowSpan ?? 1) > 1) {
    if (op.table) throw invalid("Omit split dimensions to restore the merged cell's original grid.");
    return unmerge(table, widths, r, c, src, blank, unsupported);
  }
  const { columns = 1, rows: height = 1 } = op.table ?? {};
  if (columns === 1 && height === 1) throw invalid("Supply the desired number of columns or rows.");
  const row = table.rows[r]!;
  const start = startColumn(row, c);
  if (widths.length + columns > 64 || table.rows.length + height > 32768 || widths[start]! < columns)
    throw invalid("Split dimensions exceed the available grid.");
  if (
    height > 1 &&
    row.cells.some((cell) => (cell.style?.rowSpan ?? 1) > 1 || cell.style?.vMergeContinuation)
  )
    throw unsupported("Cannot subdivide a row crossed by vertical merges.");
  if (height > 1 && src && /\sxmlns[:=]/.test(src.rows[r]!.openTag))
    throw unsupported("Cannot copy row properties with local namespace bindings.");

  const rows = table.rows.slice();
  const parts = divide(widths[start]!, columns);
  if (columns > 1) {
    widths.splice(start, 1, ...parts);
    src?.grid(widths, start + 1);
    for (const [i, other] of rows.entries()) {
      if (i === r) continue;
      let at = 0;
      const cells = other.cells.map((cell, j) => {
        const left = at;
        at += span(cell);
        if (left > start || at <= start) return cell;
        const gridSpan = span(cell) + columns - 1;
        src?.cell(i, j, { gridSpan: val("gridSpan", gridSpan) });
        return { ...cell, style: { ...cell.style, gridSpan } };
      });
      rows[i] = { ...other, cells };
    }
  }
  const heights =
    height > 1 && row.style?.heightTwips && row.style.heightRule !== "auto"
      ? divide(Math.max(height, row.style.heightTwips), height)
      : undefined;
  for (let i = 0; i < height; i++) {
    let body = "";
    let position = 0;
    const cells = row.cells.flatMap((original, j) => {
      const width = sum(widths.slice(position, position + span(original)));
      position += j === c ? columns : span(original);
      if (j !== c && height === 1) return [original];
      const tc = src?.cells[r]![j];
      let xml = "";
      const cells = (j === c ? parts : [width]).map((size, k) => {
        const added = i > 0 || k > 0;
        const shape = geometry(original, size, span(original), j !== c && !i ? height : 1, j !== c && i > 0);
        if (src && tc) xml += src.writeCell(tc, shape.xml, added ? "<w:p/>" : src.content(tc), added);
        return { ...(added ? blank() : original), style: shape.style };
      });
      if (tc && !i) src!.patches.push({ start: tc.start, end: tc.end, xml });
      else body += xml;
      return cells;
    });
    const [style, changes]: [TableRowStyle | undefined, Changes | undefined] = heights
      ? rowStyle(row.style, { heightTwips: heights[i] })
      : [row.style, undefined];
    rows.splice(r + i, i === 0 ? 1 : 0, { ...row, cells, style });
    if (i === 0 && changes) src?.row(r, changes);
    if (src && i > 0) {
      const tr = src.rows[r]!,
        props = child(src.tree, tr, "trPr");
      const rowXml = changes
        ? propertiesXml(src.tree, props, "trPr", changes, unsupported)
        : props
        ? src.tree.raw(props)
        : "";
      src.patches.push({
        start: tr.end,
        end: tr.end,
        xml: "<w:tr>" + rowXml + body + "</w:tr>",
      });
    }
  }
  return { ...table, rows, style: columns > 1 ? { ...table.style, columnWidthsTwips: widths } : table.style };
}

function edit(table: TableNode, op: Op, src: Source, blank: NewCell, unsupported: Fail): TableNode {
  const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
  switch (op.op) {
    case "formatTable": {
      const { caption, description, ...settings } = op.table;
      const metadata: Changes = {};
      if (caption !== undefined || description !== undefined) {
        if (!src) throw unsupported("Save and reopen the table before changing accessibility text.");
        const prior = tableMetadata(table);
        for (const [tag, value, previous] of [
          ["tblCaption", caption, prior.caption],
          ["tblDescription", description, prior.description],
        ] as const) {
          if (value !== undefined && value !== (previous ?? ""))
            metadata[tag] = value ? val(tag, escapeXmlText(value).replaceAll('"', "&quot;")) : "";
        }
      }
      const style = tableStyle(table, settings, src, metadata);
      return !Object.keys(metadata).length && same(table.style, style) ? table : { ...table, style };
    }
    case "formatTableRows": {
      const [from, end] = tableAxis(op.range, "r", table.rows.length);
      const rows = table.rows.slice();
      let changed = false;
      for (let r = from; r < end; r++) {
        const row = rows[r]!;
        const [style, xml] = rowStyle(row.style, op.table);
        if (same(style, row.style)) continue;
        rows[r] = { ...row, style };
        src?.row(r, xml);
        changed = true;
      }
      if (op.table.isHeader !== undefined) {
        const firstBody = rows.findIndex((row) => !row.style?.isHeader);
        if (firstBody >= 0 && rows.slice(firstBody).some((row) => row.style?.isHeader))
          throw invalid("Repeating headers must be contiguous rows starting at row one.");
      }
      return changed ? { ...table, rows } : table;
    }
    case "setTableCellStyle": {
      const rows = table.rows.slice();
      let changed = false;
      for (const { row, column, cell } of shadingCells(table, op.range, invalid)) {
        const [style, xml] = cellStyle(cell, op.table);
        if (same(style, cell.style)) continue;
        const old = table.rows[row]!;
        if (rows[row] === old) rows[row] = { ...old, cells: old.cells.slice() };
        rows[row]!.cells[column] = { ...cell, style };
        src?.cell(row, column, xml);
        changed = true;
      }
      return changed ? { ...table, rows } : table;
    }
    case "formatTableColumns": {
      const next = resize(table, op.range, op.table, src, unsupported);
      return same(next.style, table.style) &&
        table.rows.every((row, r) =>
          row.cells.every((cell, c) => same(cell.style, next.rows[r]!.cells[c]!.style))
        )
        ? table
        : next;
    }
    case "mergeTableCells":
      return merge(table, op.range, src, blank, unsupported);
    case "splitTableCell":
      return split(table, op, src, blank, unsupported);
  }
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  const index = indexDocxBlocks(model);
  const entry = requireBlock(index, op.block);
  const unsupported = (message: string) => new OpFailure("unsupported_target", message, { block: entry.id });
  const table = entry.node;
  if (table.type !== "table") throw unsupported("Supply the table id, not a paragraph id.");
  if (table.style?.collapsedGridColumns?.length)
    throw unsupported("This table contains collapsed grid columns.");
  const src = source(table, unsupported);
  const paragraphs: ParagraphNode[] = [];
  const blank: NewCell = () => {
    const p: ParagraphNode = { type: "paragraph", children: [], sourceXml: "<w:p/>" };
    paragraphs.push(p);
    return { type: "table-cell", nodes: [p] };
  };
  const next = edit(table, op, src, blank, unsupported);
  const created = allocateIds(index, paragraphs.length, "ids" in op ? op.ids : undefined);
  paragraphs.forEach((paragraph, i) => {
    paragraph.blockId = created[i];
  });
  if (next === table) return unchanged(op.op, model);
  const result = { op: op.op, changed: [entry.id], created, removed: [] };
  const nodes = model.nodes.slice();
  let updated: TableNode = { ...next, sourceXml: src?.result() };
  if (op.op === "formatTable" && (op.table.styleId !== undefined || op.table.look))
    updated = resolveNamedStyle(updated, model, options);
  nodes[entry.bodyIndex] = replaceNestedTable(index, entry, updated, unsupported);
  return { model: { ...model, nodes }, result };
}
