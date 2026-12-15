import {
  decodeXmlText,
  escapeXmlText,
  setXmlAttribute,
  xmlAttribute,
  type XmlElementRange as Element,
} from "@extend-ai/react-docx-doc-model";
import { invalid } from "./op-core";
import { inside, xmlTree, type Tree } from "./revision-xml";

export interface ControlConfig {
  kind: "text" | "checkbox" | "dropdown" | "date" | "richText";
  tag?: string;
  title?: string;
  checked?: boolean;
  options?: string[];
}

type ControlInfo = ControlConfig & { id?: number; value?: string; locked?: boolean };
const types = {
  text: "w:text",
  richText: "w:richText",
  date: "w:date",
  checkbox: "w14:checkbox",
  dropdown: "w:dropDownList",
};
const legacyTypes = {
  FORMTEXT: ["w:textInput", "text"],
  FORMCHECKBOX: ["w:checkBox", "checkbox"],
  FORMDROPDOWN: ["w:ddList", "dropdown"],
} as const;

function attr(value: string) {
  if (typeof value !== "string" || /[\x00-\x1f\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value))
    throw invalid("A control property contains invalid characters.");
  return escapeXmlText(value).replaceAll('"', "&quot;").replaceAll("'", "&apos;");
}

function child(tree: Tree, parent: Element, name: string) {
  return tree.children(parent).find((el) => el.tagName === name);
}

function val(el?: Element, name = "w:val") {
  return el && xmlAttribute(el.openTag, name);
}

function symbol(tree: Tree, setting: Element, checked: boolean) {
  const el = child(tree, setting, checked ? "w14:checkedState" : "w14:uncheckedState");
  const code = val(el, "w14:val") ?? val(el);
  if (code && /^[\da-f]{4,6}$/i.test(code)) {
    const point = Number.parseInt(code, 16);
    if (
      point >= 32 &&
      point <= 0x10ffff &&
      !(point >= 0xd800 && point <= 0xdfff) &&
      point !== 65534 &&
      point !== 65535
    )
      return String.fromCodePoint(point);
  }
  return checked ? "☒" : "☐";
}

function readRun(tree: Tree, run: Element) {
  return tree
    .children(run)
    .map((el) => {
      if (el.tagName === "w:t") return decodeXmlText(tree.inner(el));
      if (el.tagName === "w:tab") return "\t";
      if (el.tagName === "w:br" || el.tagName === "w:cr") return "\n";
      return "";
    })
    .join("");
}

/** A legacy field spans sibling runs. The temporary paragraph gives both forms one root. */
function parseControl(xml: string) {
  const tree = xmlTree("<w:p>" + xml + "</w:p>");
  const roots = tree.children(tree.root);
  const first = roots[0];
  if (!first) return;
  const legacy = first.tagName === "w:r";
  let props: Element | undefined;
  let setting: Element | undefined;
  let kind: ControlConfig["kind"] | undefined;
  let container: Element | undefined;
  let runs: Element[];
  let noSeparator = false;
  let resultOffset = 0;
  let locked = false;
  let deletionLocked = false;
  if (legacy) {
    const begin = child(tree, first, "w:fldChar");
    const end = child(tree, roots.at(-1)!, "w:fldChar");
    if (!begin || val(begin, "w:fldCharType") !== "begin" || val(end, "w:fldCharType") !== "end") return;
    props = child(tree, begin, "w:ffData");
    if (!props) return;
    const separator = roots.findIndex(
      (el) => val(child(tree, el, "w:fldChar"), "w:fldCharType") === "separate"
    );
    noSeparator = separator === -1;
    resultOffset = noSeparator ? roots.at(-1)!.start : roots[separator]!.end;
    const instruction = roots
      .slice(1, noSeparator ? -1 : separator)
      .flatMap(tree.children)
      .filter((el) => el.tagName === "w:instrText")
      .map((el) => decodeXmlText(tree.inner(el)))
      .join("")
      .trim()
      .split(/\s+/)[0]!
      .toUpperCase();
    if (!Object.hasOwn(legacyTypes, instruction)) return;
    const [name, fieldKind] = legacyTypes[instruction as keyof typeof legacyTypes];
    kind = fieldKind;
    setting = child(tree, props, name);
    runs = noSeparator ? [] : roots.slice(separator + 1, -1);
    locked =
      /^(0|false|off)$/i.test(val(child(tree, props, "w:enabled")) ?? "") ||
      /^(1|true|on)$/i.test(val(begin, "w:fldLock") ?? "");
  } else {
    if (first.tagName !== "w:sdt" || roots.length !== 1) return;
    props = child(tree, first, "w:sdtPr");
    container = child(tree, first, "w:sdtContent");
    if (!props || !container) return;
    for (const [key, name] of Object.entries(types)) {
      const found =
        child(tree, props, name) ?? (key === "dropdown" ? child(tree, props, "w:comboBox") : undefined);
      if (!found) continue;
      if (kind) return;
      setting = found;
      kind = key as ControlConfig["kind"];
    }
    if (
      !setting &&
      tree
        .children(props)
        .every((el) =>
          /^w:(rPr|alias|lock|placeholder|showingPlcHdr|dataBinding|temporary|id|tag)$/.test(el.tagName)
        )
    ) {
      kind = "richText";
      setting = props;
    }
    runs = tree.children(container);
    const lockElement = child(tree, props, "w:lock");
    const lock = val(lockElement);
    deletionLocked = lock === "sdtLocked";
    locked =
      !!(lockElement && lock !== "unlocked" && !deletionLocked) ||
      tree.elements.some((el) => el.tagName.endsWith(":dataBinding"));
  }
  if (!setting || !kind) return;
  const property = (name: string) => val(child(tree, props, name));
  const optionElements = tree
    .children(setting)
    .filter((el) => el.tagName === (legacy ? "w:listEntry" : "w:listItem"));
  const values = optionElements.map(
    (el) => val(el, legacy ? "w:val" : "w:value") ?? val(el, "w:displayText") ?? ""
  );
  const title = property(legacy ? "w:name" : "w:alias");
  const tag = property("w:tag");
  const id = Number(property("w:id"));
  const info: ControlInfo = { kind, value: runs.map((el) => readRun(tree, el)).join("") };
  if (Number.isInteger(id)) info.id = id;
  if (title !== undefined) info.title = title;
  if (tag !== undefined) info.tag = tag;
  if (locked || deletionLocked) info.locked = true;
  if (kind === "checkbox") {
    const checked = legacy
      ? child(tree, setting, "w:checked") ?? child(tree, setting, "w:default")
      : child(tree, setting, "w14:checked");
    info.checked = checked
      ? !/^(0|false|off)$/i.test(val(checked, "w14:val") ?? val(checked) ?? "1")
      : info.value === symbol(tree, setting, true);
    info.value = symbol(tree, setting, info.checked);
  } else if (kind === "dropdown") {
    info.options = optionElements.map((el, i) => val(el, "w:displayText") ?? values[i]!);
    if (legacy) {
      const result = val(child(tree, setting, "w:result")) ?? val(child(tree, setting, "w:default"));
      info.value = values[Number(result)] ?? (info.value || values[0]);
    } else if (!info.value) {
      const last = val(setting, "w:lastValue") ?? val(child(tree, setting, "w:lastValue"));
      info.value = info.options[values.indexOf(last ?? "")];
    }
  } else if (kind === "date" && !info.value) {
    const fullDate = val(setting, "w:fullDate") ?? val(child(tree, setting, "w:fullDate"));
    info.value = fullDate?.split("T")[0] ?? "";
  } else if (kind === "text" && legacy && !info.value) {
    info.value = val(child(tree, setting, "w:default")) ?? "";
  }
  return {
    tree,
    first,
    legacy,
    props,
    setting,
    runs,
    container,
    noSeparator,
    resultOffset,
    locked,
    deletionLocked,
    info,
    values,
  };
}
type Control = NonNullable<ReturnType<typeof parseControl>>;

export function readControl(xml: string): ControlInfo | undefined {
  try {
    return parseControl(xml)?.info;
  } catch {
    return;
  }
}

function writable(xml: string, deleting = false) {
  let control: Control | undefined;
  try {
    control = parseControl(xml);
  } catch {
    throw invalid("Malformed form or content control.");
  }
  if (!control) throw invalid("Unsupported form or content control.");
  const { tree, legacy, runs, noSeparator } = control;
  if (control.locked || (deleting && control.deletionLocked))
    throw invalid("This control is locked, disabled or bound to external data.");
  if (
    tree.elements.some((el) =>
      /^(w:(ins|del|moveFrom|moveTo|rPrChange|permStart|permEnd|bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|drawing|object|pict)|mc:AlternateContent)$/.test(
        el.tagName
      )
    )
  )
    throw invalid("This control contains protected content.");
  if (legacy) {
    const delimiters = tree.elements.filter((el) => el.tagName === "w:fldChar");
    const resultRuns = new Set(runs);
    if (
      delimiters.length !== (noSeparator ? 2 : 3) ||
      tree
        .children(tree.root)
        .some(
          (el) =>
            el.tagName !== "w:r" ||
            (!resultRuns.has(el) &&
              tree.children(el).some((part) => !["w:fldChar", "w:instrText", "w:rPr"].includes(part.tagName)))
        )
    )
      throw invalid("This legacy form contains additional content.");
  }
  for (const run of runs) {
    if (
      run.tagName !== "w:r" ||
      tree
        .children(run)
        .some(
          (el) =>
            (!["w:rPr", "w:t", "w:tab", "w:br", "w:cr"].includes(el.tagName) &&
              !(control.info.kind === "checkbox" && el.tagName === "w:sym")) ||
            (el.tagName === "w:br" && ["page", "column"].includes(val(el, "w:type") ?? ""))
        )
    )
      throw invalid("This control contains more than editable inline text.");
  }
  return control;
}

export function textXml(text: string) {
  if (typeof text !== "string" || /[\x00-\x08\x0b\x0c\x0e-\x1f\uD800-\uDFFF\uFFFE\uFFFF]/u.test(text))
    throw invalid("Invalid text for a Word run.");
  return text
    .replace(/\r\n?/g, "\n")
    .split(/([\n\t])/)
    .map((v) =>
      v === "\n"
        ? "<w:br/>"
        : v === "\t"
        ? "<w:tab/>"
        : '<w:t xml:space="preserve">' + escapeXmlText(v) + "</w:t>"
    )
    .join("");
}

/** Preserve run properties and split new text at the existing style boundaries. */
function contentXml(control: Control, value?: string) {
  const { tree, runs } = control;
  if (value === undefined) {
    if (control.container) return tree.inner(control.container);
    return tree.raw(tree.root).slice(control.resultOffset, tree.children(tree.root).at(-1)!.start);
  }
  if (!runs.length) return "<w:r>" + textXml(value) + "</w:r>";
  const placeholder = child(tree, control.props, "w:showingPlcHdr");
  const filling = placeholder && !/^(0|false|off)$/i.test(val(placeholder) ?? "1");
  let offset = 0;
  return runs
    .map((el, i) => {
      const props = child(tree, el, "w:rPr");
      let formatting = props ? tree.raw(props) : "";
      if (filling && props && val(child(tree, props, "w:rStyle")) === "PlaceholderText")
        formatting = rewrite(tree, props, { "w:rStyle": "" });
      let end = i === runs.length - 1 ? value.length : offset + readRun(tree, el).length;
      if (/[\udc00-\udfff]/.test(value.charAt(end))) end++;
      const text = value.slice(offset, end);
      offset = end;
      return inside(el, formatting + textXml(text));
    })
    .join("");
}

function rewrite(tree: Tree, parent: Element, changes: Record<string, string>) {
  const raw = tree.raw(parent);
  const pending = new Set(Object.keys(changes));
  let offset = parent.openEnd;
  let body = "";
  for (const el of tree.children(parent)) {
    if (!Object.hasOwn(changes, el.tagName)) continue;
    if (!pending.delete(el.tagName)) throw invalid("The control contains duplicate properties.");
    body += raw.slice(offset - parent.start, el.start - parent.start) + changes[el.tagName];
    offset = el.end;
  }
  body += raw.slice(offset - parent.start, parent.closeStart - parent.start);
  return inside(parent, Array.from(pending, (name) => changes[name]).join("") + body);
}

const property = (name: string, value: string) => `<${name} w:val="${attr(value)}"/>`;

function dropdown(control: Control, options: string[] | undefined, text: string | undefined) {
  const { tree, setting, info, legacy } = control;
  const labels = options ?? info.options!;
  if (
    !Array.isArray(labels) ||
    (!labels.length && (options || setting.tagName !== "w:comboBox")) ||
    labels.some((label) => typeof label !== "string" || !label.trim() || label !== label.trim()) ||
    new Set(labels).size !== labels.length
  )
    throw invalid("Supply distinct nonempty dropdown options.");
  const values = options ?? control.values;
  const selected = text ?? (info.value && labels.includes(info.value) ? info.value : labels[0]!);
  const index = labels.includes(selected) ? labels.indexOf(selected) : values.indexOf(selected);
  if (index < 0 && setting.tagName !== "w:comboBox") throw invalid("Select an available dropdown option.");
  let xml: string;
  if (legacy) {
    if (options) {
      const prior = val(child(tree, setting, "w:default"));
      const next = labels.indexOf(control.values[Number(prior)] ?? "");
      xml = inside(
        setting,
        property("w:result", String(index)) +
          (next < 0 ? "" : property("w:default", String(next))) +
          labels.map((label) => property("w:listEntry", label)).join("")
      );
    } else {
      xml = rewrite(tree, setting, { "w:result": property("w:result", String(index)) });
    }
  } else {
    const openTag = setXmlAttribute(setting.openTag, "w:lastValue", attr(values[index] ?? selected));
    const items = options
      ? labels
          .map((label) => `<w:listItem w:displayText="${attr(label)}" w:value="${attr(label)}"/>`)
          .join("")
      : tree
          .children(setting)
          .filter((el) => el.tagName !== "w:lastValue")
          .map(tree.raw)
          .join("");
    xml = inside({ ...setting, openTag }, items);
  }
  return { xml, value: labels[index] ?? selected };
}

export function editControl(xml: string, config: Partial<ControlConfig>, text: string | undefined): string {
  const control = writable(xml);
  const { tree, props, setting, info, legacy, container, noSeparator } = control;
  if (config.kind !== undefined && config.kind !== info.kind)
    throw invalid("Cannot change a control's type in place.");
  if (config.checked !== undefined && (typeof config.checked !== "boolean" || info.kind !== "checkbox"))
    throw invalid("Only checkboxes accept a boolean checked state.");
  if (config.options !== undefined && info.kind !== "dropdown")
    throw invalid("Only dropdowns accept options.");
  if (legacy && config.tag !== undefined) throw invalid("Legacy forms have no tag.");
  const changes: Record<string, string> = {};
  if (config.title !== undefined) {
    const name = legacy ? "w:name" : "w:alias";
    changes[name] = property(name, config.title);
  }
  if (config.tag !== undefined) changes["w:tag"] = property("w:tag", config.tag);
  let value = text;
  if (info.kind === "checkbox") {
    if (text !== undefined) throw invalid("Set checked to fill a checkbox.");
    if (config.checked !== undefined) {
      const checked = config.checked ? "1" : "0";
      const name = legacy ? "w:checked" : "w14:checked";
      const state = legacy ? property(name, checked) : `<w14:checked w14:val="${checked}"/>`;
      changes[setting.tagName] =
        legacy && !child(tree, setting, name)
          ? inside(setting, tree.inner(setting) + state)
          : rewrite(tree, setting, { [name]: state });
      value = symbol(tree, setting, config.checked);
    }
  } else if (info.kind === "dropdown" && (config.options !== undefined || text !== undefined)) {
    const result = dropdown(control, config.options, text);
    changes[setting.tagName] = result.xml;
    value = result.value;
  } else if (info.kind === "date" && text !== undefined) {
    const date = text && new Date(text + "T00:00:00Z");
    if (
      date &&
      (!/^\d{4}-\d{2}-\d{2}$/.test(text) ||
        date.getUTCFullYear() < 1 ||
        !Number.isFinite(date.getTime()) ||
        date.toISOString().slice(0, 10) !== text)
    )
      throw invalid("Use a calendar date in YYYY-MM-DD format.");
    const openTag = setXmlAttribute(setting.openTag, "w:fullDate", text ? text + "T00:00:00Z" : undefined);
    changes[setting.tagName] = inside(
      { ...setting, openTag },
      tree
        .children(setting)
        .filter((el) => el.tagName !== "w:fullDate")
        .map(tree.raw)
        .join("")
    );
  } else if (!legacy && info.kind === "text" && text && /[\r\n]/.test(text)) {
    changes[setting.tagName] =
      setXmlAttribute(setting.openTag, "w:multiLine", "1") + tree.raw(setting).slice(setting.openTag.length);
  } else if (legacy && text !== undefined) {
    const limit = Number(val(child(tree, setting, "w:maxLength")));
    if (limit > 0 && text.length > limit) throw invalid("The value exceeds this form's maximum length.");
    const type = val(child(tree, setting, "w:type"));
    if (type && ["currentTime", "currentDate", "calculated"].includes(type))
      throw invalid("Cannot overwrite an automatic legacy form value.");
    if (type === "number" && text && !Number.isFinite(Number(text)))
      throw invalid("This form requires a number.");
  }
  if (value !== undefined && !legacy) changes["w:showingPlcHdr"] = "";
  const properties = rewrite(tree, props, changes);
  const content = contentXml(control, value);
  if (container)
    return rewrite(tree, control.first, {
      "w:sdtPr": properties,
      "w:sdtContent": value === undefined ? tree.raw(container) : inside(container, content),
    });
  const last = tree.children(tree.root).at(-1)!;
  const wrapped = tree.raw(tree.root);
  return (
    wrapped.slice(control.first.start, props.start) +
    properties +
    wrapped.slice(props.end, control.resultOffset) +
    (noSeparator && value !== undefined ? '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' : "") +
    content +
    tree.raw(last)
  );
}

export function insertControl(config: ControlConfig, text: string | undefined, id: number, rPr: string) {
  if (!Object.hasOwn(types, config.kind)) throw invalid("Unknown control type.");
  if (!Number.isInteger(id) || id < -2147483648 || id > 2147483647) throw invalid("Invalid control id.");
  const kind = config.kind;
  if (kind === "dropdown" && !config.options) throw invalid("Supply dropdown options.");
  const setting =
    kind === "checkbox"
      ? '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>'
      : kind === "date"
      ? '<w:date><w:dateFormat w:val="yyyy-MM-dd"/></w:date>'
      : `<${types[kind]}/>`;
  const xml = `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${setting}</w:sdtPr><w:sdtContent><w:r>${rPr}<w:t/></w:r></w:sdtContent></w:sdt>`;
  return editControl(
    xml,
    kind === "checkbox" ? { ...config, checked: config.checked ?? false } : config,
    text
  );
}

export function removeControl(xml: string, keepText: boolean) {
  const control = writable(xml, true);
  if (!keepText) return "";
  return contentXml(control, control.runs.length ? undefined : control.info.value ?? "");
}
