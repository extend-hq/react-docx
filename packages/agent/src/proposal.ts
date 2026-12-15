import { tableMetadata } from "./table-ops";
import { proposalSelection, type ProposalAcceptOptions, type ProposalSnapshot } from "@extend-ai/agent-core";
import { formattingSummary, layoutSummary } from "./format";
import {
  findDocxBlock, indexDocxBlocks, storyOfBlock,
  type DocxBlockEntry, type DocxBlockIndex, type DocxStoryLocation,
} from "./blocks";
import { extraDefinitions, isExtraOp, type ExtraOp } from "./extra-ops";
import { describeFields } from "./field-ops";
import { describeLayout, getSections } from "./layout-ops";
import { sameValue } from "./diff";
import { tableAxis, type Op as TableOp } from "./table-ops";
import { tablePhysicalGridColumnCount } from "@extend-ai/react-docx-editor-ops";
import { describeReview } from "./review-ops";
import { requiresAcceptance } from "./tracking-policy";
import type { Step } from "./op-core";
import { locateQuote, paragraphText } from "./text";
import { cellBackground, shadingCells } from "./table-shading";
import type { DocModel, DocNode, ImageRunNode, TableNode } from "@extend-ai/react-docx-doc-model";
import {
  applyDocxOpsWithSteps,
  pinDocxOps,
  type DocxApplyOpsOptions,
} from "./apply";
import type {
  DocxAgentSession,
  DocxApplyOptions,
  DocxApplyResult,
  DocxBlockId,
  DocxOp,
  DocxOpError,
  DocxOpResult,
  DocxRefusalMode,
} from "./types";

export type DocxProposalResult =
  | {
      ok: true;
      /** One entry per edit that was taken up, in order. */
      results: DocxOpResult[];
      /** Edits left out under `onRefusal: "skip"`. Otherwise empty. */
      refused: DocxOpError[];
      touched: DocxBlockId[];
      rewritten: DocxBlockId[];
    }
  | { ok: false; error: DocxOpError };

export interface DocxProposalAcceptOptions extends DocxApplyOptions, ProposalAcceptOptions {
  /** Defaults to true. Set false only to replay edits without checking the reviewed content. */
  matchReview?: boolean;
}

type ReviewImage<T> = T extends { dataBase64: string } ? Omit<T, "dataBase64"> : T;
type ReviewOperation<T> = T extends { image: infer I }
  ? Omit<T, "image"> & { image: ReviewImage<I> }
  : T;

export interface DocxProposalEdit {
  /** Image bytes are omitted from display data. Replay the proposal's ops instead. */
  operation: ReviewOperation<DocxOp>;
  label: string;
  /** Text or location the edit applies to, shown without deletion styling. */
  context?: string;
  before?: string;
  after?: string;
}

export interface DocxProposalSnapshot extends ProposalSnapshot<DocxProposalEdit> {}

// Some different targets have the same visible review summary.
const reviewTargets = new WeakMap<DocxProposalEdit, unknown>();

function remember(edit: DocxProposalEdit, target: unknown) {
  reviewTargets.set(edit, target);
  return edit;
}

export function matchesReview(edit: DocxProposalEdit, reviewed: DocxProposalEdit) {
  return edit.before === reviewed.before && edit.context === reviewed.context &&
    edit.after === reviewed.after &&
    sameValue(reviewTargets.get(edit), reviewTargets.get(reviewed));
}

function summary(...pieces: Array<string | undefined | false>) {
  return pieces.filter(Boolean).join(" · ") || undefined;
}

function properties(values: object): string {
  function render(value: unknown): string {
    if (typeof value === "boolean") return value ? "on" : "off";
    if (Array.isArray(value)) return value.map(render).join(", ");
    if (value && typeof value === "object") return "(" + properties(value) + ")";
    return String(value);
  }
  return Object.entries(values)
    .filter(([, v]) => v !== undefined)
    .map(([key, value]) => key.replace(/[A-Z]/g, c => " " + c.toLowerCase()) + " " + render(value))
    .join(" · ");
}

function locationText({ story, variant, section, sections, noteId }: DocxStoryLocation) {
  const name = { header: "Header", footer: "Footer", footnote: "Footnote", endnote: "Endnote", textBox: "Text box" }[story];
  return summary(
    noteId !== undefined ? name + " " + noteId : name,
    variant === "first" ? "First page" : variant === "even" ? "Even pages" : variant && "Default",
    sections ? "Sections " + sections.join(", ") : section !== undefined && "Section " + section
  );
}

function visibleText(node: DocNode): string {
  if (node.type === "table") {
    return node.rows.map(row => row.cells.map(cell =>
      cell.nodes.map(visibleText).join("\n")
    ).join(" | ")).join("\n");
  }
  return node.children.map(child => {
    if (child.type === "image") return child.alt || child.textBoxText || "[Picture]";
    if (child.type === "text") return child.text || (child.fieldInstruction ? "{" + child.fieldInstruction + "}" : "");
    return paragraphText({ type: "paragraph", children: [child] });
  }).join("");
}

function sectionAt(model: DocModel, bodyIndex: number) {
  const sections = getSections(model);
  let at = 0;
  while (sections[at + 1]?.startNodeIndex <= bodyIndex) at++;
  return at;
}

function headerEdit(
  op: Extract<ExtraOp, { op: "setHeaderFooter" }>,
  model: DocModel, after: DocModel, bodyIndex: number
): DocxProposalEdit {
  const { type, action = "set", variant = "default", ...settings } = op.headerFooter;
  const at = sectionAt(model, bodyIndex);
  const state = (doc: DocModel) => {
    const sections = getSections(doc);
    const key = type === "header" ? "headerSections" : "footerSections";
    let part;
    for (let i = at; i >= 0 && !part; i--) {
      part = sections[i]![key].find(item => (item.referenceType ?? "default") === variant);
    }
    const xml = sections[at]!.sectionPropertiesXml;
    const options = {
      differentFirstPage: settings.differentFirstPage !== undefined || variant === "first"
        ? !!xml?.match(/<w:titlePg\b(?![^>]*w:val=["'](?:false|0|off)["'])/) : undefined,
      evenAndOddHeaders: settings.evenAndOddHeaders !== undefined || variant === "even"
        ? !!doc.metadata.compatibility?.evenAndOddHeaders : undefined,
    };
    const text = action !== "configure" && part?.nodes.map(visibleText).join("\n");
    return { part: action === "configure" ? undefined : part, options, description: summary(text, properties(options)) };
  };
  const before = state(model);
  const next = state(after);
  const verb = { set: "Set", append: "Append to", remove: "Remove", link: "Link", unlink: "Unlink", configure: "Configure" };
  return remember({
    operation: op,
    label: verb[action] + " " + type,
    context: locationText({ story: type, section: at + 1, variant }),
    before: before.description,
    after: summary(next.description, settings.align && "Align " + settings.align),
  }, before);
}

function imageText(image: ImageRunNode | undefined) {
  if (!image) return undefined;
  const { alt, widthPx, heightPx, floating, textBoxText, contentType } = image;
  const crop = image.crop ?? image.presentation?.sourceRectangle;
  return summary(alt, textBoxText, contentType, widthPx && heightPx ? widthPx + " × " + heightPx + " px" : undefined,
    crop && properties(crop), floating && properties(floating));
}

function imageDetails<T extends { dataBase64: string }>(source: T) {
  const { dataBase64: _bytes, ...rest } = source;
  return rest;
}

function selectedProperties(settings: object | undefined, keys: Set<string>) {
  return Object.fromEntries(Object.entries(settings ?? {}).filter(([key]) => keys.has(key)));
}

function tableEdit(op: TableOp, table: TableNode): DocxProposalEdit {
  const scope = "range" in op && op.range !== "all" ? op.range.toUpperCase() : "Whole table";
  const frame = table.rows.length + " × " + table.rows[0]?.cells.length + " table";
  const label = extraDefinitions[op.op].label;
  const settings = "table" in op && op.table;
  const edit = {
    operation: op, label, context: summary(scope, frame),
    after: settings ? properties(settings) : undefined,
  };
  if (op.op === "mergeTableCells" || op.op === "splitTableCell") {
    const cells = shadingCells(table, op.range, message => new Error(message));
    const before = cells.map(({ cell }) => cell.nodes.map(visibleText).join("\n")).join(" | ");
    return remember({ ...edit, before }, cells);
  }
  const keys = new Set(Object.keys(op.table));
  const values: object[] = [];
  const ids: Array<string | undefined> = [];
  if (op.op === "formatTable") {
    values.push(selectedProperties({ ...table.style, ...tableMetadata(table) }, keys));
  } else if (op.op === "formatTableRows") {
    const [first, end] = tableAxis(op.range, "r", table.rows.length);
    for (const row of table.rows.slice(first, end)) {
      ids.push(row.cells[0]?.nodes[0]?.blockId);
      values.push(selectedProperties(row.style, keys));
    }
  } else if (op.op === "formatTableColumns") {
    const [first, end] = tableAxis(op.range, "c", tablePhysicalGridColumnCount(table));
    const widths = table.style?.columnWidthsTwips ?? table.rows[0]!.cells.map(cell => cell.style?.widthTwips);
    values.push({ columnWidthsTwips: widths.slice(first, end) });
    for (const row of table.rows) {
      let position = 0;
      for (const cell of row.cells) {
        const next = position + (cell.style?.gridSpan ?? 1);
        if (position < end && next > first) ids.push(cell.nodes[0]?.blockId);
        position = next;
      }
    }
  } else {
    for (const { cell } of shadingCells(table, op.range, message => new Error(message))) {
      ids.push(cell.nodes[0]?.blockId);
      values.push(selectedProperties(cell.style, keys));
    }
  }
  const before = values.every(value => sameValue(value, values[0]))
    ? properties(values[0]!) || "Default" : "Mixed";
  return remember({ ...edit, before }, [ids, values]);
}

function describeExtra(
  op: ExtraOp, model: DocModel, after: DocModel, result: Step["result"],
  target?: DocxBlockEntry, scoped?: DocxBlockIndex
): DocxProposalEdit {
  const label = extraDefinitions[op.op].label;
  const node = target?.node;
  const paragraph = node?.type === "paragraph" ? node : undefined;
  const text = paragraph && paragraphText(paragraph);
  const context = ("find" in op && op.find) || text || undefined;
  const current = () => target && (!target.story && !target.depth
    ? after.nodes[target.bodyIndex]
    : findDocxBlock(indexDocxBlocks(after, target.story?.location.story), target.id)?.node);
  if (op.op === "review") {
    const { fingerprint, ...details } = describeReview(model, op);
    return remember({ operation: op, ...details }, fingerprint);
  }
  if (op.op === "setHeaderFooter") return headerEdit(op, model, after, target?.bodyIndex ?? 0);
  if (op.op === "applyParagraphStyle") {
    const style = selectedProperties(paragraph?.style, new Set(Object.keys(op.paragraph)));
    const definition = op.paragraph.styleId
      ? model.metadata.paragraphStyles.find(s => s.id === op.paragraph.styleId)
      : undefined;
    return remember({
      operation: op, label, context, before: properties(style) || "Default",
      after: properties(op.paragraph),
    }, [style, definition]);
  }
  if ("rich" in op) {
    const blocks = indexDocxBlocks(after, target?.story?.location.story).byId;
    const inserted = result.created.map(id => blocks.get(id)).flatMap(entry =>
      entry?.depth === (target?.depth ?? 0) ? [visibleText(entry.node)] : []
    );
    return { operation: op, label, after: inserted.join("\n\n") };
  }
  if (op.op === "insertNote") {
    return { operation: op, label: "Insert " + op.note.kind, context, after: op.text ?? "Reference " + op.note.id };
  }
  if (op.op === "deleteNote") {
    const kind = op.note.kind;
    const note = model.metadata[kind === "footnote" ? "footnotes" : "endnotes"]?.find(n => n.id === op.note.id);
    return remember({
      operation: op, label: "Remove " + kind + " " + op.note.id,
      before: note?.nodes?.map(visibleText).join("\n") ?? note?.text,
    }, [note, result.changed]);
  }
  if ("pageSetup" in op) {
    if (op.op !== "setPageSetup" && op.pageSetup.breakType !== "section") {
      const kind = op.pageSetup.breakType;
      return remember({
        operation: op, label: label.replace("break", kind + " break"), context,
        ...(op.op === "insertBreak" ? { after: properties(op.pageSetup) } : { before: properties(op.pageSetup) }),
      }, paragraph);
    }
    const at = sectionAt(model, target?.bodyIndex ?? 0);
    const sections = getSections(model);
    const all = op.op === "setPageSetup" && op.pageSetup.allSections;
    const selected = all ? sections : sections.slice(at, at + (op.op === "removeBreak" ? 2 : 1));
    if (op.op === "setPageSetup") {
      const keys = new Set(Object.keys(op.pageSetup));
      if (keys.has("paperSize") || keys.has("orientation") || keys.has("widthPt") || keys.has("heightPt"))
        keys.add("widthPt").add("heightPt").add("orientation");
      if (keys.has("pageNumberStart") || keys.has("continuePageNumbering"))
        keys.add("pageNumberStart").add("continuePageNumbering");
      if (keys.has("columns") || keys.has("columnGapPt") || keys.has("columnWidthsPt"))
        keys.add("customColumns").add("columnWidthsPt").add("columns");
      const previous = selected.map(section => selectedProperties(describeLayout(section), keys));
      const before = previous.every(value => sameValue(value, previous[0]))
        ? properties(previous[0]!) : "Mixed";
      const { allSections: _all, ...settings } = op.pageSetup;
      return remember({
        operation: op, label, context: all ? "All sections" : "Section " + (at + 1),
        before, after: properties(settings),
      }, previous);
    }
    return remember({
      operation: op, label, context: summary("Section " + (at + 1), text),
      ...(op.op === "removeBreak" ? { before: "Section break" } : { after: properties(op.pageSetup) }),
    }, selected.map(section => section.sectionPropertiesXml));
  }
  if ("image" in op || "drawing" in op) {
    const settings = "image" in op ? op.image : op.drawing;
    const index = "index" in settings ? settings.index : undefined;
    const images = paragraph?.children.filter(child => child.type === "image") ?? [];
    const old = index === undefined ? undefined : images[index - 1];
    const { blockId: _id, ...prior } = old ?? {};
    if (op.op === "moveImage") {
      const to = scoped && findDocxBlock(scoped, op.next);
      const destination = op.find ?? (to?.node.type === "paragraph" && paragraphText(to.node));
      return remember({
        operation: op, label, context: summary(text, "#" + index),
        before: imageText(old), after: summary(destination, properties(op.image)),
      }, [prior, to?.id]);
    }
    const operation = op.op === "insertImage" && "dataBase64" in op.image
      ? { ...op, image: imageDetails(op.image) }
      : op.op === "replaceImage" && "dataBase64" in op.image
        ? { ...op, image: imageDetails(op.image) }
        : op;
    const config = "image" in operation ? operation.image : operation.drawing;
    let next = op.op === "deleteImage" || op.op === "deleteDrawing" ? undefined : properties(config);
    if (op.op === "insertImage" || op.op === "replaceImage") {
      const changed = current();
      const pictures = changed?.type === "paragraph" ? changed.children.filter(child => child.type === "image") : [];
      const earlier = new Set(images.map(child => child.blockId));
      const picture = index === undefined
        ? pictures.find(child => !earlier.has(child.blockId))
        : pictures[index - 1];
      next = imageText(picture) || next || "Picture";
    }
    return remember({
      operation, label, context: summary(context, index !== undefined && "#" + index),
      before: imageText(old), after: next,
    }, prior);
  }
  if ("field" in op) {
    const fields = (p?: DocNode) => p?.type === "paragraph" ? describeFields(p) : [];
    const items = fields(paragraph);
    const next = fields(current());
    const fieldText = (values: typeof items) => values.map(({ index, kind, code, name, control, result }) =>
      summary("#" + index, code ?? name ?? kind, control && properties(control), result)
    ).join("\n") || undefined;
    return remember({
      operation: op, label, context, before: fieldText(items),
      after: fieldText(next) ?? ("keepText" in op.field && op.field.keepText ? text : undefined),
    }, items);
  }
  if (node?.type !== "table") throw new Error("Missing table for review.");
  return tableEdit(op, node);
}

export function describeEdit(
  op: DocxOp, model: DocModel, after: DocModel, result: Step["result"]
): DocxProposalEdit {
  const ref = "block" in op ? op.block : "before" in op || "after" in op ? op.before ?? op.after : undefined;
  const story = ref ? storyOfBlock(ref) : undefined;
  const index = ref && (story || isExtraOp(op)) ? indexDocxBlocks(model, story) : undefined;
  const target = ref && index ? findDocxBlock(index, ref) : undefined;
  const edit = isExtraOp(op)
    ? describeExtra(op, model, after, result, target, index)
    : describeStandard(op, model, index);
  if (target?.story) edit.context = summary(locationText(target.story.location), edit.context);
  return edit;
}

function describeStandard(
  op: Exclude<DocxOp, ExtraOp>, model: DocModel, scoped?: DocxBlockIndex
): DocxProposalEdit {
  if (op.op === "insertAtOffset") {
    return {
      operation: op,
      label: op.paragraphs
        ? "Insert paragraphs at page boundary"
        : "Insert text at page boundary",
      after: op.text ?? op.paragraphs?.map((p) => p.text).join("\n\n"),
    };
  }
  if (op.op === "replaceText") {
    return {
      operation: op,
      label: "Replace text",
      before: op.find,
      after: op.replace,
    };
  }
  if (op.op === "insertParagraphs") {
    return {
      operation: op,
      label: op.paragraphs.length === 1 ? "Insert paragraph" : "Insert paragraphs",
      after: op.paragraphs.map((p) => p.text).join("\n\n"),
    };
  }
  if (op.op === "insertTable") {
    return {
      operation: op,
      label: "Insert table",
      after: op.rows.map((row) => row.join(" | ")).join("\n"),
    };
  }
  const index = scoped ?? indexDocxBlocks(model);
  const target = findDocxBlock(index, op.block);
  const node = target?.node;
  const text = node?.type === "paragraph" ? paragraphText(node) : undefined;
  if (op.op === "splitParagraph") {
    const at = locateQuote(text ?? "", op.find, op.occurrence);
    return {
      operation: op,
      label: "Split paragraph",
      before: text,
      after: at.ok ? text?.slice(0, at.start) + "\n\n" + text?.slice(at.start) : undefined,
    };
  }
  if (op.op === "joinParagraphs") {
    const next = findDocxBlock(index, op.next)?.node;
    const second = next?.type === "paragraph" ? paragraphText(next) : "";
    return {
      operation: op,
      label: "Join paragraphs",
      before: [text, second].join("\n\n"),
      after: [text, second].join(op.text ?? ""),
    };
  }
  if (op.op === "addComment")
    return { operation: op, label: "Add comment", context: op.find ?? text, after: op.text };
  if (op.op === "formatText") {
    const range = op.find ? locateQuote(text ?? "", op.find, op.occurrence) : undefined;
    const styles =
      node?.type === "paragraph"
        ? formattingSummary(
            node,
            range?.ok ? range.start : 0,
            range?.ok ? range.end : Infinity,
            Object.keys(op.style)
          )
        : {};
    return {
      operation: op,
      label: "Format text",
      context: op.find ?? text,
      before: properties(styles) || undefined,
      after: properties(op.style),
    };
  }
  if (op.op === "formatTableCells") {
    if (node?.type !== "table") throw new Error("Missing table for shading review.");
    const cells = shadingCells(node, op.range, message => new Error(message));
    const fills = cells.map(({ row, column }) => cellBackground(node, row, column) ?? "none");
    const first = cells[0]!.cell.nodes[0];
    const sample = first?.type === "paragraph" ? paragraphText(first).trim().slice(0, 64) : "";
    const scope = op.range === "all" ? "Whole table" : op.range.toUpperCase();
    const edit = {
      operation: op,
      label: "Change cell shading",
      context: [scope, cells.length + (cells.length === 1 ? " cell" : " cells"), sample].filter(Boolean).join(" · "),
      before: new Set(fills).size === 1 ? fills[0] : "Mixed",
      after: op.backgroundColor,
    };
    return remember(edit, cells.map(({ cell, row, column }, i) =>
      [row, column, cell.nodes[0]?.blockId, fills[i]]
    ));
  }
  if (op.op === "editTable") {
    const label = {
      insertRow: "Insert row",
      deleteRow: "Delete row",
      insertColumn: "Insert column",
      deleteColumn: "Delete column",
    }[op.action];
    const rows = node?.type === "table" ? node.rows : [];
    const row = op.action.endsWith("Row");
    const cells = row
      ? rows[op.index - 1]?.cells
      : rows.flatMap((r) => r.cells.slice(op.index - 1, op.index));
    const targetText = cells
      ?.map((cell) =>
        cell.nodes.map((p) => (p.type === "paragraph" ? paragraphText(p) : "")).join("\n")
      )
      .join(" | ");
    const context = rows.length + " × " + rows[0]?.cells.length + " table";
    return {
      operation: op,
      label: label + " " + op.index,
      context,
      ...(op.action.startsWith("delete")
        ? { before: targetText }
        : { after: op.values?.join(" | ") || "Empty cells" }),
    };
  }
  if (op.op === "deleteBlock") {
    return remember({
      operation: op,
      label: node?.type === "table" ? "Delete table" : "Delete paragraph",
      before: node && visibleText(node),
    }, node);
  }
  if (op.op === "setText") {
    return {
      operation: op,
      label: "Rewrite paragraph",
      before: text,
      after: op.text,
    };
  }
  const format = (heading?: number | null, align?: string | null) =>
    [
      op.heading !== undefined && (heading ? `Heading ${heading}` : "Body text"),
      op.align !== undefined && (align ?? "Default alignment"),
    ]
      .filter(Boolean)
      .join(" · ");
  const style = node?.type === "paragraph" ? node.style : undefined;
  return {
    operation: op,
    label: "Change paragraph style",
    ...(op.layout ? { context: text } : {}),
    before: [
      format(style?.headingLevel, style?.align),
      op.layout && node?.type === "paragraph" && properties(layoutSummary(model, node)),
    ]
      .filter(Boolean)
      .join(" · "),
    after: [format(op.heading, op.align), op.layout && properties(op.layout)]
      .filter(Boolean)
      .join(" · "),
  };
}

/**
 * Edits that wait for someone to say yes. A proposal is the same ops an
 * immediate edit would use, run against a copy: the document itself does not
 * change until `accept`.
 *
 * Accepting replays the ops against the document as it is at that moment.
 * Because text is named by quoting it, edits the user made elsewhere in the
 * meantime are kept, and an edit whose quoted text has since changed fails
 * cleanly, with nothing applied, instead of landing in the wrong place.
 */
export interface DocxProposal {
  readonly status: "open" | "accepted" | "discarded";
  getSnapshot(): DocxProposalSnapshot;
  setSelected(index: number, selected: boolean): void;
  subscribe(listener: () => void): () => void;
  /** Every edit proposed so far, in a form that can be stored and replayed. */
  readonly ops: readonly DocxOp[];
  /** True when export must omit this proposal until the user accepts it. */
  readonly requiresAcceptance?: boolean;
  /** The document as it would be with the edits applied. */
  readonly preview: DocModel;
  /** Blocks the edits change, create or remove. */
  readonly touched: readonly DocxBlockId[];
  /**
   * Adds edits on top of those already proposed. All of them or none, unless
   * `onRefusal` is "skip": then an edit that cannot be made is left out of
   * the proposal and listed in the result.
   */
  add(
    ops: readonly unknown[],
    options?: { onRefusal?: DocxRefusalMode }
  ): DocxProposalResult;
  /** Brings the preview up to date after the document changed underneath. */
  refresh(): DocxProposalResult;
  /**
   * Applies the checked edits in one undo step, discarding unchecked edits.
   * An explicit selection overrides the checkboxes. A failed selection keeps
   * the proposal open without changing the document.
   */
  accept(options?: DocxProposalAcceptOptions): DocxApplyResult;
  discard(): void;
}

function closed(): DocxOpError {
  return {
    index: 0,
    code: "invalid_op",
    message: "These proposed edits have already been accepted or discarded.",
  };
}

/**
 * Works with any session. The preview is built under the session's own rules
 * about what an edit may drop, so what it shows is what accepting would do.
 */
export function createDocxProposal(session: DocxAgentSession): DocxProposal {
  const options: DocxApplyOpsOptions = {
    allowLoss: session.allowLoss,
    get basePackage() { return session.getPackage?.(); },
  };
  let status: DocxProposal["status"] = "open";
  let ops: DocxOp[] = [];
  let baseRevision = session.getRevision();
  let preview = session.getModel();
  let touched: DocxBlockId[] = [];

  const listeners = new Set<() => void>();
  const excluded = new Set<number>();
  let snapshot: DocxProposalSnapshot = {
    status,
    edits: [],
    selected: [],
    acceptedIndices: [],
  };
  const publish = (
    edits: readonly DocxProposalEdit[],
    acceptedIndices: readonly number[] = []
  ) => {
    const selected = edits.map((_, i) => i).filter((i) => !excluded.has(i));
    snapshot = { status, edits, selected, acceptedIndices };
    for (const listener of [...listeners]) {
      try {
        listener();
      } catch (error) {
        queueMicrotask(() => {
          throw error;
        });
      }
    }
  };

  /** Replays the proposal onto the session's document if that has moved on. */
  const rebase = (updateReview = false): DocxProposalResult => {
    const live = session.getModel();
    const edits: DocxProposalEdit[] = [];
    const outcome = applyDocxOpsWithSteps(live, ops, options, (...step) =>
      edits.push(describeEdit(...step))
    );
    if (!outcome.ok) {
      return {
        ok: false,
        error: {
          ...outcome.error,
          message: `The document was changed after these edits were proposed, and they no longer fit it. ${outcome.error.message}`,
        },
      };
    }
    // A background read or follow-up must never replace the user's review baseline.
    if (!updateReview) {
      const mismatch = edits.findIndex((edit, i) => !matchesReview(edit, snapshot.edits[i]!));
      if (mismatch >= 0) {
        return {
          ok: false,
          error: {
            index: mismatch,
            code: "invalid_op",
            message: "The document changed. Review or discard the pending edits before continuing.",
          },
        };
      }
    }
    baseRevision = session.getRevision();
    preview = outcome.model;
    touched = outcome.touched;
    publish(edits);
    return {
      ok: true,
      results: outcome.results,
      refused: [],
      touched: outcome.touched,
      rewritten: outcome.rewritten,
    };
  };

  return {
    getSnapshot: () => snapshot,
    setSelected(index, selected) {
      if (
        status !== "open" ||
        !Number.isInteger(index) ||
        !snapshot.edits[index]
      )
        return;
      if (selected === !excluded.has(index)) return;
      if (selected) excluded.delete(index);
      else excluded.add(index);
      publish(snapshot.edits);
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    get status() {
      return status;
    },
    get ops() {
      return ops;
    },
    get requiresAcceptance() {
      return status === "open" && requiresAcceptance(ops);
    },
    get preview() {
      return preview;
    },
    get touched() {
      return touched;
    },

    add(
      added: readonly unknown[],
      addOptions: { onRefusal?: DocxRefusalMode } = {}
    ): DocxProposalResult {
      if (status !== "open") {
        return { ok: false, error: closed() };
      }
      if (session.getRevision() !== baseRevision) {
        const rebased = rebase();
        if (!rebased.ok) {
          return rebased;
        }
      }
      const edits: DocxProposalEdit[] = [];
      const outcome = applyDocxOpsWithSteps(
        preview,
        added,
        {
          ...options,
          ...(addOptions.onRefusal === undefined
            ? {}
            : { onRefusal: addOptions.onRefusal }),
        },
        (...step) => edits.push(describeEdit(...step))
      );
      if (!outcome.ok) {
        return { ok: false, error: outcome.error };
      }
      // Only what was taken up is recorded. New blocks keep the ids the
      // preview gave them when the ops are replayed, so later ops that name
      // those blocks still find them.
      ops = [...ops, ...pinDocxOps(added, outcome.results)];
      preview = outcome.model;
      touched = [...new Set([...touched, ...outcome.touched])];
      publish([...snapshot.edits, ...edits]);
      return {
        ok: true,
        results: outcome.results,
        refused: outcome.refused,
        touched: outcome.touched,
        rewritten: outcome.rewritten,
      };
    },

    refresh(): DocxProposalResult {
      if (status !== "open") {
        return { ok: false, error: closed() };
      }
      return rebase();
    },

    accept(applyOptions: DocxProposalAcceptOptions = {}): DocxApplyResult {
      if (status !== "open") {
        return { ok: false, revision: session.getRevision(), error: closed() };
      }
      const { only, matchReview = true, ...rest } = applyOptions;
      const selection = proposalSelection(snapshot, only);
      if (!selection.ok) {
        return {
          ok: false,
          revision: session.getRevision(),
          error: { ...selection.error, code: "invalid_op" },
        };
      }
      const selected = selection.indices;
      const kept = selected.map((i) => ops[i]!);
      if (
        matchReview &&
        (baseRevision !== session.getRevision() || kept.length !== ops.length)
      ) {
        const actual: DocxProposalEdit[] = [];
        const checked = applyDocxOpsWithSteps(
          session.getModel(),
          kept,
          options,
          (...step) => actual.push(describeEdit(...step))
        );
        const revision = session.getRevision();
        if (!checked.ok) return { ok: false, revision, error: checked.error };
        const mismatch = actual.findIndex(
          (item, i) => !matchesReview(item, snapshot.edits[selected[i]!]!)
        );
        if (mismatch >= 0) {
          const rebased = baseRevision !== revision && rebase(true).ok;
          return {
            ok: false,
            revision,
            error: {
              index: selected[mismatch]!,
              code: "invalid_op",
              message: rebased
                ? "The document changed. Review the updated edits before accepting."
                : "This selection depends on another edit. Include the earlier change or reject the proposal.",
            },
          };
        }
      }
      const result = session.apply(kept, rest);
      if (result.ok) {
        status = "accepted";
        preview = session.getModel();
        publish(
          snapshot.edits,
          result.results.map((r) => selected[r.index]!)
        );
      }
      return result;
    },

    discard(): void {
      if (status === "open") {
        status = "discarded";
        publish(snapshot.edits);
      }
    },
  };
}
