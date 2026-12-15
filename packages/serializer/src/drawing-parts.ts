import {
  escapeXmlText,
  scanBalancedXml,
  xmlAttribute,
  type ChartData,
  type DocModel,
  type DocNode,
  type FormFieldRunNode,
  type ImageRunNode,
} from "@extend-ai/react-docx-doc-model";
import {
  createMinimalDocxPackage,
  type OoxmlPackage,
} from "@extend-ai/react-docx-ooxml-core";
import { package_to_array_buffer_wasm } from "@extend-ai/react-docx-wasm";

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
const types = "http://schemas.openxmlformats.org/package/2006/content-types";
const sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const mime = "application/vnd.openxmlformats-officedocument";
const kinds = ["column", "bar", "line", "pie", "area", "doughnut"] as const;

export interface DrawingChart {
  chartType: (typeof kinds)[number];
  title?: string;
  categories: string[];
  series: { name: string; values: number[] }[];
}

// An imported chart may have formatting, formulas and linked resources
// beyond the preview data. Only generate parts for newly authored charts.
type AuthoredChart = ChartData & { generatedChartType: DrawingChart["chartType"] };

// The native writer has a source-run path for form fields. Reuse it only in
// the export snapshot to retain authored drawings in rebuilt paragraphs.
export function drawingSourceRun(image: ImageRunNode): FormFieldRunNode | undefined {
  const id = /\/drawing\/(\d+)$/.exec(image.blockId ?? "")?.[1];
  const source = image.sourceXml;
  if (!id || !source || image.paintBounds) return;
  const { elements, malformed } = scanBalancedXml(source);
  const root = elements[0];
  const chart = (image.chartData as AuthoredChart | undefined)?.generatedChartType;
  const formula = !!image.mathMl;
  const unexpected = () => new Error("Cannot safely preserve a drawing in a rewritten paragraph.");
  if (malformed || !root || root.start !== 0 || root.end !== source.length ||
      root.tagName !== (formula ? "m:oMath" : "w:drawing") ||
      /<\?|<!|<(?:w:object|w:altChunk|w:instrText)\b/.test(source)) throw unexpected();
  if (!formula) {
    const props = elements.find(el => el.tagName === "wp:docPr");
    if (!props || xmlAttribute(props.openTag, "id") !== id) throw unexpected();
  }
  const references = elements.filter(el => /\s(?:r|o):(?:embed|link|id|relid)\s*=/.test(el.openTag));
  if (chart) {
    if (references.length !== 1 || references[0]?.tagName !== "c:chart" ||
        xmlAttribute(references[0].openTag, "r:id") !== "rIdAgentChart" + id ||
        image.chartPartName !== "word/charts/chartAgent" + id + ".xml") throw unexpected();
  } else if (references.length) throw unexpected();
  return { type: "form-field", fieldType: "text", sourceXml: formula ? source : "<w:r>" + source + "</w:r>" };
}

function validate(chart: DrawingChart) {
  if (!kinds.includes(chart?.chartType)) throw new Error("Unknown chart type.");
  if (Object.keys(chart).some(key => !["chartType", "title", "categories", "series"].includes(key)))
    throw new Error("Unknown chart property.");
  if (!Array.isArray(chart.categories) || !chart.categories.length ||
      !Array.isArray(chart.series) || !chart.series.length || chart.series.length > 255 ||
      chart.series.length * chart.categories.length > 100_000)
    throw new Error("Charts require 1–255 series and 1–100000 data points.");
  if (chart.chartType === "pie" && chart.series.length !== 1)
    throw new Error("Pie charts require one series.");
  let budget = 2_000_000;
  function label(value: string, copies = 1) {
    if (typeof value !== "string" || value.length > 32767 ||
        /[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u.test(value) ||
        (budget -= value.length * copies) < 0)
      throw new Error("Invalid or oversized chart text.");
  }
  if (chart.title !== undefined) label(chart.title);
  for (const category of chart.categories) label(category, chart.series.length);
  for (const item of chart.series) {
    if (!Array.isArray(item?.values) || item.values.length !== chart.categories.length)
      throw new Error("Provide one chart value per category in every series.");
    if (Object.keys(item).some(key => key !== "name" && key !== "values"))
      throw new Error("Unknown chart series property.");
    label(item.name);
    for (const value of item.values)
      if (!Number.isFinite(value)) throw new Error("Chart values must be finite numbers.");
  }
}

export function drawingChartData(chart: DrawingChart): ChartData {
  validate(chart);
  const result: AuthoredChart = {
    generatedChartType: chart.chartType,
    title: chart.title,
    series: chart.series.map(({ name, values }) => ({
      name,
      chartType: chart.chartType === "column" ? "bar" : chart.chartType,
      points: values.map((value, index) => ({
        index,
        value: String(value),
        categories: [{ level: 0, label: chart.categories[index] }],
      })),
    })),
  };
  return result;
}

function column(n: number) {
  let name = "";
  for (; n > 0; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + (n - 1) % 26) + name;
  return name;
}

function relationship(id: string, kind: string, target: string) {
  return `<Relationship Id="${id}" Type="${office}/${kind}" Target="${target}"/>`;
}

function override(name: string, type: string) {
  return `<Override PartName="/${name}" ContentType="${mime}.${type}"/>`;
}

function workbook({ categories, series }: DrawingChart) {
  function cell(address: string, value: string) {
    const text = escapeXmlText(value).replace(/_x[0-9a-f]{4}_/gi, (match) => "_x005F" + match);
    return `<c r="${address}" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
  }
  const header = series.map(({ name }, i) => cell(column(i + 2) + "1", name)).join("");
  const rows = categories.map((label, i) => {
    const row = i + 2;
    const values = series.map(({ values }, j) =>
      `<c r="${column(j + 2)}${row}"><v>${values[i]}</v></c>`
    ).join("");
    return `<row r="${row}">${cell("A" + row, label)}${values}</row>`;
  }).join("");
  const entries = {
    "[Content_Types].xml": `<Types xmlns="${types}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${override("xl/workbook.xml", "spreadsheetml.sheet.main+xml")}${override("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet+xml")}</Types>`,
    "_rels/.rels": `<Relationships xmlns="${rels}">${relationship("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${sheet}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${rels}">${relationship("rId1", "worksheet", "worksheets/sheet1.xml")}</Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${sheet}"><sheetData><row r="1">${header}</row>${rows}</sheetData></worksheet>`,
  };
  return package_to_array_buffer_wasm({
    parts: Object.fromEntries(Object.entries(entries).map(([name, content]) => [name, { name, content }])),
    binaryAssets: {},
  });
}

function cache(kind: "str" | "num", range: string, values: string[] | number[]) {
  const points = values.map((value, index) =>
    `<c:pt idx="${index}"><c:v>${escapeXmlText(String(value))}</c:v></c:pt>`
  ).join("");
  const format = kind === "num" ? "<c:formatCode>General</c:formatCode>" : "";
  return `<c:${kind}Ref><c:f>Data!${range}</c:f><c:${kind}Cache>${format}<c:ptCount val="${values.length}"/>${points}</c:${kind}Cache></c:${kind}Ref>`;
}

// Theme-less documents need explicit fills and strokes for visible chart marks.
const palette = ["156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E"];
function paint(index: number, area = false) {
  const alpha = area ? '<a:alpha val="65000"/>' : "";
  return `<a:solidFill><a:srgbClr val="${palette[index % palette.length]}">${alpha}</a:srgbClr></a:solidFill>`;
}

function chartXml({ chartType, categories, series, title }: DrawingChart) {
  const kind = chartType === "column" ? "bar" : chartType;
  const horizontal = chartType === "bar";
  const radial = kind === "pie" || kind === "doughnut";
  const caption = title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXmlText(title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
    : '<c:autoTitleDeleted val="1"/>';
  const grouping = kind === "bar"
    ? `<c:barDir val="${horizontal ? "bar" : "col"}"/><c:grouping val="clustered"/>`
    : radial ? '<c:varyColors val="1"/>' : '<c:grouping val="standard"/>';
  const last = categories.length + 1;
  const labels = cache("str", `$A$2:$A$${last}`, categories);
  const data = series.map(({ name, values }, i) => {
    const col = "$" + column(i + 2);
    const tx = cache("str", col + "$1", [name]);
    const val = cache("num", `${col}$2:${col}$${last}`, values);
    const style = radial
      ? values.map((_, j) => `<c:dPt><c:idx val="${j}"/><c:spPr>${paint(j)}</c:spPr></c:dPt>`).join("")
      : kind === "line"
        ? `<c:spPr><a:ln w="28575">${paint(i)}</a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:spPr>${paint(i)}</c:spPr></c:marker>`
        : `<c:spPr>${paint(i, kind === "area")}</c:spPr>`;
    const smooth = kind === "line" ? '<c:smooth val="0"/>' : "";
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${tx}</c:tx>${style}<c:cat>${labels}</c:cat><c:val>${val}</c:val>${smooth}</c:ser>`;
  }).join("");
  const ids = radial ? "" : '<c:axId val="1"/><c:axId val="2"/>';
  const scaling = '<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>';
  const ticks = '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>';
  const axes = radial ? "" :
    `<c:catAx><c:axId val="1"/>${scaling}<c:axPos val="${horizontal ? "l" : "b"}"/>${ticks}<c:crossAx val="2"/></c:catAx>` +
    `<c:valAx><c:axId val="2"/>${scaling}<c:axPos val="${horizontal ? "b" : "l"}"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>${ticks}<c:crossAx val="1"/></c:valAx>`;
  const legend = radial || series.length > 1 ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : "";
  const layout = radial
    ? '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/>' +
      `<c:x val="0.05"/><c:y val="${title ? 0.15 : 0.05}"/><c:w val="0.9"/><c:h val="${title ? 0.7 : 0.8}"/></c:manualLayout></c:layout>`
    : "";
  return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${office}">` +
    `<c:roundedCorners val="0"/><c:chart>${caption}<c:plotArea>${layout}<c:${kind}Chart>${grouping}${data}${ids}</c:${kind}Chart>${axes}</c:plotArea>${legend}</c:chart>` +
    '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>';
}

function append(xml: string, root: "Relationships" | "Types", key: string, value: string, entry: string) {
  const scan = scanBalancedXml(xml);
  const [first] = scan.elements;
  if (scan.malformed || first?.tagName !== root)
    throw new Error("Cannot safely add chart metadata.");
  const existing = scan.elements.find(el => xmlAttribute(el.openTag, key) === value);
  if (existing) {
    if (existing.openTag === entry) return xml;
    throw new Error("Chart metadata conflicts with another part.");
  }
  if (first.selfClosing)
    return xml.slice(0, first.openEnd - 2) + ">" + entry + `</${root}>` + xml.slice(first.end);
  return xml.slice(0, first.closeStart) + entry + xml.slice(first.closeStart);
}

export function withDrawingParts(model: DocModel, base?: OoxmlPackage): OoxmlPackage | undefined {
  let pkg: OoxmlPackage | undefined;
  function attach(owner: string, name: string, data: AuthoredChart) {
    const id = /^word\/charts\/chartAgent(\d{1,20})\.xml$/.exec(name)?.[1];
    if (!id || owner.split("/").some(part => !part || part === ".." || part === ".") || /[:\\]/.test(owner))
      throw new Error("Invalid chart part.");
    const chart: DrawingChart = {
      chartType: data.generatedChartType,
      title: data.title ?? undefined,
      categories: data.series[0]?.points.map(pt => pt.categories?.[0]?.label ?? "") ?? [],
      series: data.series.map(({ name, points }) => ({
        name: name ?? "", values: points.map(pt => Number(pt.value)),
      })),
    };
    validate(chart);
    if (!pkg) {
      const seed = base ?? createMinimalDocxPackage();
      pkg = { ...seed, parts: new Map(seed.parts), binaryAssets: new Map(seed.binaryAssets) };
    }
    const { parts, binaryAssets } = pkg;
    const embedded = `word/embeddings/chartAgent${id}.xlsx`;
    const chartRels = `word/charts/_rels/chartAgent${id}.xml.rels`;
    const dir = owner.slice(0, owner.lastIndexOf("/") + 1);
    const relName = dir + "_rels/" + owner.slice(dir.length) + ".rels";
    const rid = "rIdAgentChart" + id;
    const target = dir === "word/" ? name.slice(dir.length) : "/" + name;
    const content = append(parts.get(relName)?.content ?? `<Relationships xmlns="${rels}"/>`,
      "Relationships", "Id", rid, relationship(rid, "chart", target));
    parts.set(relName, { name: relName, content });
    const xml = chartXml(chart);
    const rel = `<Relationships xmlns="${rels}">${relationship("rId1", "package", "../embeddings/chartAgent" + id + ".xlsx")}</Relationships>`;
    const bytes = workbook(chart);
    const stored = binaryAssets.get(embedded);
    if ((parts.has(name) && parts.get(name)!.content !== xml) ||
        (parts.has(chartRels) && parts.get(chartRels)!.content !== rel) ||
        (stored && (stored.length !== bytes.length || !stored.every((b, i) => b === bytes[i]))) ||
        parts.has(embedded) || binaryAssets.has(name) || binaryAssets.has(chartRels))
      throw new Error("Chart part already in use.");
    parts.set(name, { name, content: xml });
    parts.set(chartRels, { name: chartRels, content: rel });
    binaryAssets.set(embedded, bytes);
    const table = parts.get("[Content_Types].xml");
    if (!table) throw new Error("Missing package content types.");
    const withChart = append(table.content, "Types", "PartName", "/" + name, override(name, "drawingml.chart+xml"));
    parts.set(table.name, { ...table, content: append(withChart, "Types", "PartName", "/" + embedded,
      override(embedded, "spreadsheetml.sheet")) });
  }

  function visit(nodes: DocNode[], owner: string) {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) for (const cell of row.cells) visit(cell.nodes, owner);
        continue;
      }
      for (const child of node.children) {
        if (child.type !== "image") continue;
        const data = child.chartData as AuthoredChart | undefined;
        if (data?.generatedChartType) attach(owner, child.chartPartName ?? "", data);
        if (child.contentNodes) visit(child.contentNodes, owner);
      }
    }
  }
  const m = model.metadata;
  visit(model.nodes, m.sourcePartNames?.document ?? "word/document.xml");
  for (const section of [m, ...(m.sections ?? [])])
    for (const story of [...section.headerSections, ...section.footerSections])
      visit(story.nodes, story.partName.replace(/^\//, ""));
  for (const name of ["footnotes", "endnotes", "comments"] as const)
    for (const note of m[name] ?? [])
      if (note.nodes) visit(note.nodes, m.sourcePartNames?.[name] ?? "word/" + name + ".xml");
  return pkg ?? base;
}
