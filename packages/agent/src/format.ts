import type {
  DocModel,
  ParagraphNode,
  ParagraphStyle,
  TextRunNode,
  TextStyle,
} from "@extend-ai/react-docx-doc-model";
import type { JsonSchema } from "./tool";

interface Field<T> {
  schema: JsonSchema;
  valid(value: unknown): value is T;
}

const flag: Field<boolean> = {
  schema: { type: "boolean" },
  valid: (v): v is boolean => typeof v === "boolean",
};

function number(min: number, max: number, step = 1): Field<number> {
  return {
    schema: {
      type: step === 1 ? "integer" : "number",
      description: `${min} to ${max}${step === 1 ? "" : `, step ${step}`}`,
    },
    valid: (v): v is number =>
      typeof v === "number" &&
      v >= min &&
      v <= max &&
      Math.abs(v / step - Math.round(v / step)) < 1e-8,
  };
}

function choices<const T extends string[]>(...values: T): Field<T[number]> {
  return {
    schema: { type: "string", enum: values },
    valid: (v): v is T[number] => typeof v === "string" && values.includes(v),
  };
}

function string(description: string, check: (v: string) => boolean): Field<string> {
  return {
    schema: { type: "string", description },
    valid: (v): v is string => typeof v === "string" && !/[\x00-\x1f]/.test(v) && check(v),
  };
}

const color = string("RGB #RRGGBB", (v) => /^#[\da-f]{6}$/i.test(v));
const text = {
  bold: flag,
  italic: flag,
  underline: flag,
  strike: flag,
  allCaps: flag,
  smallCaps: flag,
  link: string("An HTTP, HTTPS or mailto URL. Empty to unlink.", (v) => {
    if (v === "") return true;
    if (v.length > 4096 || !/^(https?:\/\/|mailto:)/i.test(v) || /\s/.test(v)) return false;
    try {
      const target = new URL(v);
      return target.protocol === "mailto:"
        ? !!target.pathname
        : !!target.hostname && !target.username && !target.password;
    } catch {
      return false;
    }
  }),
  fontFamily: string("Font name", (v) => !!v.trim() && v.length <= 128),
  fontSizePt: number(1, 1638, 0.5),
  characterSpacingTwips: number(-31680, 31680),
  color,
  highlight: choices(
    "none",
    "yellow",
    "green",
    "cyan",
    "magenta",
    "blue",
    "red",
    "darkBlue",
    "darkCyan",
    "darkGreen",
    "darkMagenta",
    "darkRed",
    "darkYellow",
    "darkGray",
    "lightGray",
    "black",
    "white"
  ),
  verticalAlign: choices("baseline", "superscript", "subscript"),
};
const layout = {
  beforePt: number(0, 1584, 0.05),
  afterPt: number(0, 1584, 0.05),
  lineSpacing: number(0.1, 10, 0.05),
  leftIndentPt: number(-1584, 1584, 0.05),
  rightIndentPt: number(-1584, 1584, 0.05),
  firstLinePt: number(-1584, 1584, 0.05),
  keepNext: flag,
  keepLines: flag,
  widowControl: flag,
  pageBreakBefore: flag,
  backgroundColor: color,
  list: choices("bullet", "decimal", "none"),
  level: number(0, 8),
};

type Fields = Record<string, Field<unknown>>;
type Patch<F extends Fields> = { [K in keyof F]?: F[K] extends Field<infer V> ? V : never };

function fields<F extends Fields>(spec: F) {
  const schema: JsonSchema = {
    type: "object",
    additionalProperties: false,
    properties: Object.fromEntries(Object.entries(spec).map(([k, v]) => [k, v.schema])),
  };
  function parse(input: unknown, invalid: (message: string) => Error): Patch<F> {
    if (
      !input ||
      typeof input !== "object" ||
      Array.isArray(input) ||
      !Object.keys(input).length
    )
      throw invalid("Supply at least one formatting property.");
    for (const [k, value] of Object.entries(input)) {
      if (!Object.hasOwn(spec, k) || !spec[k]!.valid(value))
        throw invalid(`Invalid formatting property "${k}".`);
    }
    return { ...input } as Patch<F>;
  }
  return { schema, parse };
}

export type DocxTextStyle = Patch<typeof text>;
export type DocxParagraphLayout = Patch<typeof layout>;
export const textStyle = fields(text);
export const paragraphLayout = fields(layout);

export function formatRuns(
  paragraph: ParagraphNode,
  start: number,
  end: number,
  patch: DocxTextStyle
) {
  const children: ParagraphNode["children"] = [];
  let offset = 0;
  let changed = false;
  for (const run of paragraph.children) {
    if (run.type !== "text") {
      children.push(run);
      continue;
    }
    const from = Math.max(0, start - offset);
    const to = Math.min(run.text.length, end - offset);
    offset += run.text.length;
    if (to <= from || run.noteReference || run.fieldInstruction) {
      children.push(run);
      continue;
    }
    const { verticalAlign, highlight, link, ...rest } = patch;
    const destination = link === undefined ? run.link : link || undefined;
    const style: TextStyle = { ...run.style, ...rest };
    if (verticalAlign)
      style.verticalAlign = verticalAlign === "baseline" ? undefined : verticalAlign;
    if (highlight) style.highlight = highlight === "none" ? undefined : highlight;
    if (patch.fontSizePt !== undefined && style.fontSizeCsPt !== undefined)
      style.fontSizeCsPt = patch.fontSizePt;
    if (
      destination === run.link &&
      JSON.stringify(style) === JSON.stringify(run.style ?? {})
    ) {
      children.push(run);
      continue;
    }
    changed = true;
    if (from) children.push({ ...run, text: run.text.slice(0, from) });
    children.push({ ...run, text: run.text.slice(from, to), style, link: destination });
    if (to < run.text.length) children.push({ ...run, text: run.text.slice(to) });
  }
  return changed ? children : paragraph.children;
}

export function changeLayout(
  model: DocModel,
  style: ParagraphStyle,
  patch: DocxParagraphLayout,
  restartList = false
) {
  const {
    beforePt,
    afterPt,
    lineSpacing,
    leftIndentPt,
    rightIndentPt,
    firstLinePt,
    list,
    level,
    ...flags
  } = patch;
  const next = { ...style, ...flags };
  if (beforePt !== undefined || afterPt !== undefined || lineSpacing !== undefined) {
    next.spacing = { ...style.spacing };
    if (beforePt !== undefined)
      Object.assign(next.spacing, {
        beforeTwips: Math.round(beforePt * 20),
        beforeAutoSpacing: false,
      });
    if (afterPt !== undefined)
      Object.assign(next.spacing, {
        afterTwips: Math.round(afterPt * 20),
        afterAutoSpacing: false,
      });
    if (lineSpacing !== undefined)
      Object.assign(next.spacing, {
        lineTwips: Math.round(lineSpacing * 240),
        lineRule: "auto",
      });
  }
  if (list === "none") {
    next.numbering = { numId: 0, ilvl: 0 };
    next.indent = undefined;
  } else if (list) {
    const defs = model.metadata.numberingDefinitions ?? { abstracts: [], instances: [] };
    const ilvl = level ?? 0;
    let instance = restartList ? undefined : defs.instances.find(
      (n) =>
        n.numId > 0 &&
        !n.levelOverrides?.length &&
        defs.abstracts.some(
          (a) =>
            a.abstractNumId === n.abstractNumId &&
            a.levels.some((l) => l.ilvl === ilvl && l.format === list && l.text?.trim())
        )
    );
    if (!instance) {
      const abstractNumId = defs.abstracts.reduce(
        (id, a) => Math.max(id, a.abstractNumId + 1),
        0
      );
      const numId = defs.instances.reduce((id, n) => Math.max(id, n.numId + 1), 1);
      instance = { numId, abstractNumId, generatedList: list };
      const levels = Array.from({ length: 9 }, (_, i) => ({
        ilvl: i,
        start: 1,
        format: list,
        text: list === "bullet" ? "•" : `%${i + 1}.`,
        indent: { leftTwips: (i + 1) * 720, hangingTwips: 360 },
      }));
      model = {
        ...model,
        metadata: {
          ...model.metadata,
          numberingDefinitions: {
            abstracts: [...defs.abstracts, { abstractNumId, levels }],
            instances: [...defs.instances, instance],
          },
        },
      };
    }
    next.numbering = { numId: instance.numId, ilvl };
  }
  if (
    leftIndentPt !== undefined ||
    rightIndentPt !== undefined ||
    firstLinePt !== undefined
  ) {
    next.indent = { ...next.indent };
    if (leftIndentPt !== undefined) next.indent.leftTwips = Math.round(leftIndentPt * 20);
    if (rightIndentPt !== undefined) next.indent.rightTwips = Math.round(rightIndentPt * 20);
    if (firstLinePt !== undefined) {
      next.indent.firstLineTwips = firstLinePt < 0 ? undefined : Math.round(firstLinePt * 20);
      next.indent.hangingTwips = firstLinePt < 0 ? Math.round(-firstLinePt * 20) : undefined;
    }
  }
  return { model, style: next };
}

export function formattingSummary(
  p: ParagraphNode,
  start = 0,
  end = Infinity,
  keys = Object.keys(text)
) {
  let at = 0;
  const runs = p.children.filter((r): r is TextRunNode => {
    if (r.type !== "text") return false;
    const previous = at;
    at += r.text.length;
    return previous < end && at > start;
  });
  const result: Record<string, unknown> = {};
  for (const k of keys) {
    const values = new Set(
      runs.map((r) => (k === "link" ? r.link : r.style?.[k as keyof TextStyle]))
    );
    const value = values.size > 1 ? "mixed" : [...values][0];
    if (value !== undefined) result[k] = value;
  }
  return result;
}

export function layoutSummary(model: DocModel, p: ParagraphNode): DocxParagraphLayout {
  const {
    spacing,
    indent,
    numbering,
    keepLines,
    keepNext,
    widowControl,
    pageBreakBefore,
    backgroundColor,
  } = p.style ?? {};
  const defs = model.metadata.numberingDefinitions;
  const instance = numbering && defs?.instances.find((n) => n.numId === numbering.numId);
  const def =
    instance && defs?.abstracts.find((a) => a.abstractNumId === instance.abstractNumId);
  const format = def?.levels.find((l) => l.ilvl === numbering?.ilvl)?.format;
  const points = (twips?: number) => (twips === undefined ? undefined : twips / 20);
  return {
    beforePt: points(spacing?.beforeTwips),
    afterPt: points(spacing?.afterTwips),
    lineSpacing:
      spacing?.lineTwips && (!spacing.lineRule || spacing.lineRule === "auto")
        ? spacing.lineTwips / 240
        : undefined,
    leftIndentPt: points(indent?.leftTwips),
    rightIndentPt: points(indent?.rightTwips),
    firstLinePt: indent?.hangingTwips
      ? -indent.hangingTwips / 20
      : points(indent?.firstLineTwips),
    keepLines,
    keepNext,
    widowControl,
    pageBreakBefore,
    backgroundColor,
    list: format === "bullet" || format === "decimal" ? format : undefined,
    level: numbering?.numId ? numbering.ilvl : undefined,
  };
}
