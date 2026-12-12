import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { textStyle, paragraphLayout } from "./format";
import { OP_NAMES, applyDocxOps, type DocxApplyOpsOptions } from "./apply";
import { paragraphText } from "./text";
import { findDocxBlock, indexDocxBlocks, shortDocxBlockId } from "./blocks";
import { createDocxProposal, type DocxProposal } from "./proposal";
import { findInDocx, readDocx, renderDocxBlocks } from "./read";
import {
  errorResult,
  textResult,
  type AgentTool,
  type AgentToolResult,
  type JsonSchema,
} from "./tool";
import type {
  DocxPageLayout,
  DocxPageResolver,
  DocxAgentSession,
  DocxBlockId,
  DocxLossPolicy,
  DocxOpError,
  DocxOpResult,
} from "./types";

type ToolOperation = (typeof OP_NAMES)[number];

const operationFields: Record<ToolOperation, string[]> = {
  replaceText: ["block", "find", "occurrence", "replace"],
  setText: ["block", "text"],
  formatText: ["block", "find", "occurrence", "style"],
  setParagraphStyle: ["block", "heading", "align", "layout"],
  insertParagraphs: ["after", "before", "paragraphs"],
  deleteBlock: ["block"],
  insertTable: ["after", "before", "rows"],
  editTable: ["block", "action", "index", "values"],
  addComment: ["block", "find", "occurrence", "text"],
  splitParagraph: ["block", "find", "occurrence"],
  joinParagraphs: ["block", "next", "text"],
};

export interface DocxToolsOptions {
  /** Only advertise and execute these edits. An empty list disables writing. */
  operations?: readonly ToolOperation[];
  /** Used when creating document comments. */
  commentAuthor?: string;
  /**
   * What the edit tool does. "apply" changes the document at once. "propose"
   * collects the edits for the user to accept or discard. "off" leaves the
   * edit tool out, for an assistant that only reads. Default "apply".
   */
  edits?: "apply" | "propose" | "off";
  /** Characters of document text one read returns. Default 24000. */
  readLimit?: number;
  /** Supplies current physical page boundaries for a custom layout engine. */
  getPage?: DocxPageResolver;
  /** Called when edits are proposed, and again each time more are added. */
  onProposal?: (proposal: DocxProposal) => void;
}

export interface DocxTools {
  tools: AgentTool[];
  /** Guidance for the model. Put it in the system prompt. */
  instructions: string;
  /** In "propose" mode: the edits waiting for the user's decision, if any. */
  getProposal(): DocxProposal | undefined;
  /**
   * What the user is looking at right now, written for the model: the text
   * they have selected, or where their cursor is, and which blocks are on
   * screen. Send it along with the user's message, so that "this" and "here"
   * mean something. Undefined when no viewer is attached.
   */
  getContext(): string | undefined;
}

const SHOWN_BLOCKS = 20;
const SHOWN_BLOCK_CHARS = 400;

const READ_SCHEMA: JsonSchema = {
  type: "object",
  properties: {
    from: {
      type: "string",
      description:
        "A block id or the continuation cursor from a previous read. Leave out to start at the beginning.",
    },
    formatting: {
      type: "boolean",
      description:
        "Include paragraph and text formatting tags. Mixed means a property varies within the paragraph.",
    },
    outline: {
      type: "boolean",
      description:
        "Return only the headings, as a table of contents. Use this first on a long document.",
    },
  },
  additionalProperties: false,
};

const FIND_SCHEMA: JsonSchema = {
  type: "object",
  properties: {
    query: { type: "string", description: "The text to look for." },
    caseSensitive: {
      type: "boolean",
      description: "Match upper and lower case exactly. Default false.",
    },
  },
  required: ["query"],
  additionalProperties: false,
};

// One flat object for every kind of edit, with the fields each kind needs
// spelled out in the descriptions. A union of schemas would say the same
// thing more strictly, but not every model API accepts unions, and the edits
// are checked again when they run.
const EDIT_SCHEMA: JsonSchema = {
  type: "object",
  properties: {
    ops: {
      type: "array",
      description: "The edits, applied in order.",
      items: {
        type: "object",
        properties: {
          op: {
            type: "string",
            enum: [...OP_NAMES],
          },
          block: { type: "string", description: "Id of the block to change." },
          next: { type: "string", description: "Id of the following paragraph to join." },
          style: textStyle.schema,
          layout: paragraphLayout.schema,
          rows: { type: "array", items: { type: "array", items: { type: "string" } } },
          action: {
            type: "string",
            enum: ["insertRow", "deleteRow", "insertColumn", "deleteColumn"],
          },
          index: { type: "integer", description: "One-based row or column position." },
          values: { type: "array", items: { type: "string" } },
          find: {
            type: "string",
            description: "Exact text to replace, format or comment on.",
          },
          replace: {
            type: "string",
            description: "replaceText: what to put in its place. Empty to delete the text.",
          },
          occurrence: {
            type: "integer",
            description: "Which match to target, counting from 1 when the quote repeats.",
          },
          text: {
            type: "string",
            description:
              "New paragraph text, comment text or separator between joined paragraphs.",
          },
          after: {
            type: "string",
            description: "Id of the block to insert after.",
          },
          before: {
            type: "string",
            description: "Id of the block to insert before. Omit both to append.",
          },
          paragraphs: {
            type: "array",
            description: "insertParagraphs: the paragraphs to add, in order.",
            items: {
              type: "object",
              // Models write fields in the order they are listed here. With
              // the style first, an app that shows a paragraph while its text
              // is still arriving can show it in the right style from the
              // start.
              properties: {
                heading: {
                  type: "integer",
                  description:
                    "1 to 9 to make the paragraph a heading. Leave out, or give 0, for body text.",
                },
                align: {
                  type: "string",
                  enum: ["left", "center", "right", "justify"],
                },
                text: { type: "string" },
              },
              required: ["text"],
              additionalProperties: false,
            },
          },
          heading: {
            type: "integer",
            description:
              "setParagraphStyle: 1 to 9 to make the paragraph a heading, 0 to make it body text.",
          },
          align: {
            type: "string",
            enum: ["left", "center", "right", "justify"],
            description: "setParagraphStyle: the paragraph's alignment.",
          },
        },
        required: ["op"],
        additionalProperties: false,
      },
    },
  },
  required: ["ops"],
  additionalProperties: false,
};

const READ_DESCRIPTION = `Read the body of the open Word document. Returns its blocks in order, one per line, as "[id tags] text". A block is a paragraph or a table. Tags mark headings (h1 to h9), list items, tables (as rows x columns), blocks that hold images, empty paragraphs, and locked blocks. A table is followed by the paragraphs in its cells, each with its own id and written as "r2c1 [id tags] text" for row 2, column 1; an empty cell holds an empty paragraph. A line with no [id] continues the paragraph above it: that paragraph has a line break in it.

Everything after the "] " is the block's exact text, which is what an edit has to quote. Ids are labels, not positions: copy them as they are, never work one out, and expect them to stay the same when blocks are added or removed around them.

A long document comes back in parts. A long paragraph can span several reads with the same block id. Copy the continuation cursor to read on; when it does not, you have read to the end. Headers, footers, footnotes and comments are not part of the body and are not shown.

A block tagged "locked:" holds something that changing the block here would destroy, and the tag says what: a bookmark, a comment, a tracked change, a field, a content control, a page or section break. Any edit to a locked block's text or style is refused, wherever in the block it is.`;

const FIND_DESCRIPTION = `Find text in the body of the open Word document (the same text docx_read shows; not headers, footers, footnotes or comments). Returns each match with the id of its block, the matched text exactly as the document has it, which occurrence in that block it is, and a little of the text around it. Text is shown the way a JSON string is written, so a tab reads \\t. Matching ignores case unless caseSensitive is set, and treats curly and straight quotes alike. Use it to locate what you need in a long document instead of reading all of it.`;

const EDIT_DESCRIPTION = `Change the open Word document. Takes a list of edits and applies them in order, each to the document as the edits before it left it. Each edit stands on its own: one that cannot be made is refused and the others are still applied. The result says which edits were refused and why, shows how every changed block reads now, and gives the ids of new blocks, which work like any other id, and where they are.

The edits:
- replaceText {block, find, replace, occurrence?}: replace quoted text inside one paragraph. "find" must be copied from the document and match exactly once in that block; if it repeats, quote more of the text around it or pass "occurrence". Upper and lower case must match; curly or straight quotes, tabs and non-breaking spaces need not. This is the edit to prefer: text you do not quote keeps its formatting, and the new text is formatted like the text it replaces. Quote only the words that change, with one edit for each change: a quote that runs across bold text, a link or other formatting can spread that formatting to the new text.
- setText {block, text}: replace a paragraph's whole text, in one formatting. For empty paragraphs, empty table cells and complete rewrites.
- insertParagraphs {after | before, paragraphs}: add paragraphs next to a block, or at the end of the document when neither is given. A new paragraph is formatted like the block named in "after" or "before", as if the user had pressed Enter there: same style, list and indent. A heading, a short line set out as one in bold or larger type, or a table does not pass its look on: next to one, a new paragraph is formatted like the body text on its other side, or as normal text. With "heading" it gets that heading style. Give one entry per paragraph; a line break inside "text" stays inside that paragraph.
- deleteBlock {block}: remove a paragraph or a whole table, with everything in it.
- setParagraphStyle {block, heading?, align?, layout?}: set heading (1 to 9, 0 for body), alignment, spacing, indents, list or pagination. lineSpacing is a multiple, firstLinePt is negative for a hanging indent, list level starts at 0.
- formatText {block, find?, occurrence?, style}: format quoted text, or the whole paragraph if find is omitted. Supply only the properties to change. False clears a flag. Set highlight to "none" to clear text highlighting, including mixed colors.
- insertTable {before? | after?, rows}: insert a table of text cells. Every row must have the same number of columns.
- editTable {block, action, index, values?}: use the table id and a one-based position. Insert before that position or append at count + 1. Supply one string per new cell or omit values. Requires an unmerged rectangular table.
- splitParagraph {block, find, occurrence?}: split immediately before the quoted text, preserving the two parts.
- joinParagraphs {block, next, text?}: join adjacent body paragraphs by id, keeping the first paragraph style. Use text for a separator if needed.
- addComment {block, find?, occurrence?, text}: comment on quoted text or an entire unannotated body paragraph with simple text runs.

Use the paragraph id to edit text and formatting inside table cells. Leave locked content intact. Only body content is available.`;

const INSTRUCTIONS = `You can read and edit the Word document the user has open, with the docx_read, docx_find and docx_edit tools.

- Read before you edit. Block ids and quoted text must come from a read or find result in this conversation: never guess them. On a long document, read the outline first, then the parts you need.
- For formatting requests, use docx_read with formatting enabled to identify affected blocks and verify the applied changes.
- Make the smallest edit that does the job. To change a few words, quote those words with replaceText instead of rewriting the paragraph: text you leave alone keeps its formatting and links.
- Copy quoted text exactly as the document has it.
- Send the edits you have ready in one docx_edit call. Each is applied or refused on its own, so read the result: it lists any that were refused, with the reason. Do not send again the ones that were applied.
- Do not send text or style edits for a block tagged "locked:". Finish the rest, then tell the user which blocks you left unchanged and what is in the way (the tag says). They can deal with it in Word first (accept or reject a tracked change, for instance), or tell you they accept losing it. Only then may you delete the block and add it again with the new text: never do that unasked.
- When an edit is refused because its quoted text was not found, the reason shows the block's current text. Quote from that and send that one edit again.
- You see and change only the body of the document. You can add a comment when enabled. Headers, footers, notes and existing comment threads are outside the body.
- Afterwards, say briefly what you changed. Never describe a change you did not make.`;

const VIEW_INSTRUCTIONS = `

A message from the user may come with a note on what they have selected and which blocks are on their screen. When they say "this", "here" or "the selection", that is what they mean.`;

const PROPOSE_INSTRUCTIONS = `

Your edits are proposals. The user sees them and decides whether to keep them, so say what you proposed, not that it is done. Reading the document shows it with your proposals in place.`;

const READ_ONLY_INSTRUCTIONS = `You can read the Word document the user has open, with the docx_read and docx_find tools. On a long document, read the outline first, then the parts you need. You cannot change the document: if the user asks for a change, say what you would change and where.`;

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * Models often send `null` for a field they mean to leave out, and an API in
 * strict mode makes them. Here `null` always means "not given".
 */
function withoutNulls(value: unknown): unknown {
  if (Array.isArray(value)) {
    return value.map(withoutNulls);
  }
  if (!isRecord(value)) {
    return value;
  }
  return Object.fromEntries(
    Object.entries(value)
      .filter(([, entry]) => entry !== null)
      .map(([key, entry]) => [key, withoutNulls(entry)])
  );
}

/**
 * The edit tool spells "body text" as heading 0. To setParagraphStyle that is
 * `heading: null`; for a new paragraph it is no heading at all.
 */
function toOp(value: unknown): unknown {
  const op = withoutNulls(value);
  if (!isRecord(op)) {
    return op;
  }
  if (op.op === "setParagraphStyle" && op.heading === 0) {
    return { ...op, heading: null };
  }
  if ((op.op === "insertParagraphs" || op.op === "insertAtOffset") && Array.isArray(op.paragraphs)) {
    return {
      ...op,
      paragraphs: op.paragraphs.map((paragraph: unknown) => {
        if (!isRecord(paragraph) || paragraph.heading !== 0) {
          return paragraph;
        }
        const { heading: _bodyText, ...rest } = paragraph;
        return rest;
      }),
    };
  }
  return op;
}

function clip(line: string): string {
  return line.length > SHOWN_BLOCK_CHARS
    ? `${line.slice(0, SHOWN_BLOCK_CHARS)}…`
    : line;
}

function shortIds(model: DocModel): (id: DocxBlockId) => DocxBlockId {
  const index = indexDocxBlocks(model);
  return (id) => shortDocxBlockId(index, id);
}

/** How a report on a batch of edits words what happened. */
interface ReportWords {
  /** The verb for an edit that went through. */
  done: string;
  note: string;
  reads: string;
  added: string;
  deleted: string;
}

const APPLIED: ReportWords = {
  done: "Applied",
  note: "",
  reads: "These blocks now read:",
  added: "Added",
  deleted: "Deleted",
};

const PROPOSED: ReportWords = {
  done: "Proposed",
  note: " Nothing has changed yet: the user decides whether to keep them.",
  reads: "With them, these blocks would read:",
  added: "Would be added",
  deleted: "Would delete",
};

/**
 * Reports a batch: what was done, what was refused and why, and how the
 * changed blocks read now. `policy` is the loss the edits were allowed to
 * cause, so that a block shown afterwards is marked locked by the same rules.
 */
function editReport(
  words: ReportWords,
  count: number,
  before: DocModel,
  after: DocModel,
  results: DocxOpResult[],
  refused: DocxOpError[],
  policy: DocxApplyOpsOptions,
  data: Record<string, unknown>
): AgentToolResult {
  const toShortBefore = shortIds(before);
  const toShortAfter = shortIds(after);
  const refusals = refused.map((error) => ({
    ...error,
    ...(error.block === undefined
      ? {}
      : { block: toShortBefore(error.block) }),
  }));
  const refusalLines = refusals.map((error) =>
    count === 1 ? error.message : `- Edit ${error.index + 1}: ${error.message}`
  );
  if (results.length === 0) {
    return errorResult(
      count === 1
        ? `The edit was refused, so nothing changed. ${refusalLines[0]}`
        : [
            `All ${count} edits were refused, so nothing changed:`,
            ...refusalLines,
          ].join("\n"),
      { refused: refusals }
    );
  }

  // What each edit did, in the order the edits were sent. A block is shown
  // once, as it reads at the end; new blocks come with where they landed.
  const index = indexDocxBlocks(after);
  const seen = new Set<DocxBlockId>();
  const shown: string[] = [];
  let room = SHOWN_BLOCKS;
  let hidden = 0;
  const show = (ids: readonly DocxBlockId[], header?: string): void => {
    const fresh = ids.filter((id) => !seen.has(id) && index.byId.has(id));
    fresh.forEach((id) => seen.add(id));
    const visible = fresh.slice(0, room);
    hidden += fresh.length - visible.length;
    room -= visible.length;
    if (visible.length === 0) {
      return;
    }
    if (header !== undefined) {
      shown.push(header);
    }
    shown.push(...renderDocxBlocks(after, visible, policy).map(clip));
  };
  const placeOf = (created: readonly DocxBlockId[]): string => {
    const first = created
      .map((id) => index.byId.get(id))
      .find((entry) => entry !== undefined);
    const previous =
      first && first.bodyIndex > 0
        ? after.nodes[first.bodyIndex - 1]?.blockId
        : undefined;
    return previous
      ? `after ${toShortAfter(previous)}`
      : "at the start of the document";
  };
  for (const result of results) {
    show(result.changed);
    show(result.created, `${words.added} ${placeOf(result.created)}:`);
    for (const id of result.removed) {
      if (room > 0) {
        shown.push(`${words.deleted} ${toShortBefore(id)}.`);
        room -= 1;
      } else {
        hidden += 1;
      }
    }
  }
  if (hidden > 0) {
    shown.push(`…and ${hidden} more block${hidden === 1 ? "" : "s"}.`);
  }

  const lines: string[] = [];
  const nothing = "the document already reads that way.";
  if (shown.length === 0) {
    lines.push(
      ...(refused.length === 0
        ? [`Nothing changed: ${nothing}`]
        : [
            `${refused.length} of ${count} edits ${refused.length === 1 ? "was" : "were"} refused:`,
            ...refusalLines,
            `The rest changed nothing: ${nothing}`,
          ])
    );
  } else {
    // Every edit is accounted for: made (its blocks are shown), refused, or
    // made without anything to change.
    const idle = results
      .filter(
        (result) =>
          result.changed.length +
            result.created.length +
            result.removed.length ===
          0
      )
      .map((result) => String(result.index + 1));
    const notes = [
      ...refusalLines,
      ...(idle.length === 0
        ? []
        : [
            `${
              idle.length === 1
                ? `Edit ${idle[0]}`
                : `Edits ${idle.slice(0, -1).join(", ")} and ${idle[idle.length - 1]}`
            } changed nothing: ${nothing}`,
          ]),
    ];
    const head =
      refused.length === 0
        ? `${words.done} ${count} edit${count === 1 ? "" : "s"}.${words.note}`
        : `${words.done} ${results.length} of ${count} edits.${words.note} ${
            refused.length === 1
              ? "One was refused and is not in the document:"
              : `${refused.length} were refused and are not in the document:`
          }`;
    lines.push(
      ...(notes.length === 0
        ? [`${head} ${words.reads}`]
        : [head, ...notes, words.reads])
    );
  }

  // For the app, not the model: what the call came to, block by block, by
  // the ids the session, the store and a review use.
  const net = new Map<DocxBlockId, "changed" | "created" | "removed">();
  for (const result of results) {
    for (const id of result.changed) {
      if (!net.has(id)) {
        net.set(id, "changed");
      }
    }
    for (const id of result.created) {
      net.set(id, "created");
    }
    for (const id of result.removed) {
      const madeHere = net.get(id) === "created";
      net.delete(id);
      if (!madeHere) {
        net.set(id, "removed");
      }
    }
  }
  return textResult([...lines, ...shown].join("\n"), {
    ...data,
    touched: [...net].map(([block, change]) => ({ block, change })),
    results: results.map((result) => ({
      index: result.index,
      op: result.op,
      changed: result.changed.map(toShortAfter),
      created: result.created.map(toShortAfter),
      removed: result.removed.map(toShortBefore),
    })),
    refused: refusals,
  });
}

/**
 * The edits in a `docx_edit` input, ready to apply, or the result that turns
 * the input away.
 */
function editOps(
  input: unknown,
  options: Pick<DocxToolsOptions, "operations" | "commentAuthor">,
  page = false
): unknown[] | AgentToolResult {
  if (!isRecord(input) || !Array.isArray(input.ops)) {
    return errorResult('The input must be an object with an "ops" list.');
  }
  if (input.ops.length === 0) {
    return errorResult('"ops" is empty, so there is nothing to change.');
  }
  const ops = input.ops.map(toOp);
  for (const op of ops) {
    if (!isRecord(op)) continue;
    if (op.op === "insertAtOffset" && !page)
      return errorResult("Use docx_insert_at_page for page insertion.");
    if (
      options.operations &&
      !options.operations.includes((page ? "insertParagraphs" : op.op) as ToolOperation)
    )
      return errorResult(
        "This operation is disabled. Choose an operation from the tool schema."
      );
    if (op.op === "addComment") op.author = options.commentAuthor ?? "Assistant";
  }
  return ops;
}

function lossPolicy(options: DocxLossPolicy): DocxApplyOpsOptions {
  return options.allowLoss === undefined ? {} : { allowLoss: options.allowLoss };
}

export interface DocxEditOutcome {
  /** The document with the edits in it: the model passed in if none was made. */
  model: DocModel;
  /** What `docx_edit` tells the model about the call. */
  result: AgentToolResult;
}

/**
 * Works out what a `docx_edit` call does to a document, on no store: the
 * edited model and the result, as the edit tool of `createDocxTools` would
 * make and report them with edits applied directly. Nothing is changed and no
 * one is told: committing the model is up to the caller, and so is knowing
 * that the document may be edited at all. As no store is involved, the result
 * carries no `revision`.
 *
 * For an app that works an edit out on the side. One that shows an edit while
 * its input is still streaming in, say, can work out the real edit on the
 * document as it would be without the preview, then go from the preview to
 * that outcome in one step.
 */
export function runDocxEdit(
  model: DocModel,
  input: unknown,
  options: DocxLossPolicy & Pick<DocxToolsOptions,"operations"|"commentAuthor"> = {}
): DocxEditOutcome {
  const ops = editOps(input, options);
  if (!Array.isArray(ops)) {
    return { model, result: ops };
  }
  const policy = lossPolicy(options);
  const outcome = applyDocxOps(model, ops, { ...policy, onRefusal: "skip" });
  if (!outcome.ok) {
    return {
      model,
      result: errorResult(outcome.error.message, { refused: [outcome.error] }),
    };
  }
  return {
    model: outcome.model,
    result: editReport(
      APPLIED,
      ops.length,
      model,
      outcome.model,
      outcome.results,
      outcome.refused,
      policy,
      { applied: outcome.touched.length > 0 }
    ),
  };
}

export function createDocxTools(
  session: DocxAgentSession,
  options: DocxToolsOptions = {}
): DocxTools {
  return createTurnTools(session, options);
}

export function createTurnTools(
  session: DocxAgentSession,
  options: DocxToolsOptions,
  previous?: DocxProposal
): DocxTools {
  const operations = OP_NAMES.filter(
    (name) => !options.operations || options.operations.includes(name)
  );
  const mode = !operations.length ? "off" : options.edits ?? "apply";
  const canInsertAtPage = operations.includes("insertParagraphs");
  const schema = structuredClone(EDIT_SCHEMA);
  const fields = schema.properties!.ops!.items!.properties!;
  fields.op!.enum = [...operations];
  const enabled = new Set(["op", ...operations.flatMap((name) => operationFields[name])]);
  for (const key of Object.keys(fields)) if (!enabled.has(key)) delete fields[key];
  // Reads mark a block locked under the same rules the session edits by.
  const policy = lossPolicy(session);
  let proposal = mode === "propose" ? previous : undefined;
  let previewRevision: number | undefined;

  const openProposal = (): DocxProposal | undefined =>
    proposal?.status === "open" ? proposal : undefined;

  /** What the model should be shown: the document with its own proposals in. */
  const visibleModel = (): DocModel | AgentToolResult => {
    const open = openProposal();
    if (!open) return session.getModel();
    if (previewRevision === session.getRevision()) return open.preview;
    const refreshed = open.refresh();
    if (!refreshed.ok) return errorResult(refreshed.error.message);
    previewRevision = session.getRevision();
    return open.preview;
  };

  const resolvePage = options.getPage ?? session.view?.getPage;
  type PageRange = DocxPageLayout["ranges"][number];
  const observedPages = new Map<number, { revision: number; top?: PageRange; end?: PageRange }>();
  function getPage(page: unknown, model: DocModel) {
    if (typeof page !== "number" || !Number.isSafeInteger(page) || page < 1) throw new RangeError("Page must be a whole number starting at 1.");
    if (!resolvePage) throw new RangeError("Page layout is unavailable. Attach a viewer or provide getPage.");
    const layout = resolvePage(page, model);
    if (page > layout.totalPages) throw new RangeError(`The document has ${layout.totalPages} pages.`);
    return layout;
  }

  const read: AgentTool = {
    name: "docx_read",
    title: "Read document",
    description: READ_DESCRIPTION,
    inputSchema: resolvePage ? { ...READ_SCHEMA, properties: { ...READ_SCHEMA.properties,
      page: { type: "integer", description: "Physical page number in the current layout, starting at 1. Repeat page when continuing with from." },
    } } : READ_SCHEMA,
    annotations: { readOnlyHint: true, idempotentHint: true },
    async execute(input) {
      const args = withoutNulls(input ?? {});
      if (!isRecord(args)) {
        return errorResult("The input must be an object.");
      }
      if (args.from !== undefined && typeof args.from !== "string") {
        return errorResult('"from" must be a block id.');
      }
      const model = visibleModel();
      if ("content" in model) return model;
      let result;
      let layout: DocxPageLayout | undefined;
      try {
        if (args.page != null) layout = getPage(args.page, model);
        result = readDocx(model, {
          ...policy,
          outline: args.outline === true,
          formatting: args.formatting === true,
          ...(args.from === undefined ? {} : { from: args.from }),
          ...(options.readLimit === undefined
            ? {}
            : { maxChars: options.readLimit }),
        }, layout?.ranges);
        if (layout) observedPages.set(args.page as number, {
          revision: session.getRevision(), top: layout.ranges[0], end: layout.ranges.at(-1),
        });
      } catch (error) {
        if (error instanceof RangeError) {
          return errorResult(
            `${error.message} Read from the beginning to get current ids.`
          );
        }
        throw error;
      }
      const lines: string[] = [];
      if (layout) lines.push(`Page ${args.page} of ${layout.totalPages}${args.outline === true ? " (headings)" : ""}.`);
      if (!layout && args.outline === true) {
        lines.push(
          result.blocks.length > 0
            ? `The document has ${result.total} paragraphs and tables. Its headings:`
            : `The document has ${result.total} paragraphs and tables, and no headings. Read it without "outline".`
        );
      }
      if (result.text) {
        lines.push(result.text);
      }
      if (result.next !== undefined) {
        lines.push(
          layout ? `This page continues. Read on with page: ${args.page}, from: ${JSON.stringify(result.next)}.` :
          `The document continues. Read on with from: ${JSON.stringify(result.next)}.`
        );
      }
      return textResult(lines.join("\n"), {
        ...(layout ? { page: args.page, totalPages: layout.totalPages } : {}),
        blocks: result.blocks,
        total: result.total,
        ...(result.next === undefined ? {} : { next: result.next }),
      });
    },
  };

  const find: AgentTool = {
    name: "docx_find",
    title: "Find in document",
    description: FIND_DESCRIPTION,
    inputSchema: FIND_SCHEMA,
    annotations: { readOnlyHint: true, idempotentHint: true },
    async execute(input) {
      const args = withoutNulls(input ?? {});
      if (!isRecord(args) || typeof args.query !== "string" || !args.query) {
        return errorResult('"query" must be the text to look for.');
      }
      const model = visibleModel();
      if ("content" in model) return model;
      const result = findInDocx(model, args.query, {
        caseSensitive: args.caseSensitive === true,
      });
      if (result.total === 0) {
        return textResult(
          `No match for ${JSON.stringify(args.query)}. Try a shorter or differently worded query.`,
          { matches: [], total: 0 }
        );
      }
      const lines = result.matches.map(
        (match) =>
          `[${match.block}] occurrence ${match.occurrence}: ${JSON.stringify(match.text)} in ${JSON.stringify(match.context)}`
      );
      if (result.total > result.matches.length) {
        lines.push(
          `…and ${result.total - result.matches.length} more matches. Narrow the query to see them.`
        );
      }
      return textResult(lines.join("\n"), { ...result });
    },
  };

  const edit: AgentTool = {
    name: "docx_edit",
    title: mode === "propose" ? "Propose edits" : "Edit document",
    description: EDIT_DESCRIPTION.split("\n")
      .filter(
        (line) =>
          !line.startsWith("- ") ||
          operations.some((name) => line.startsWith("- " + name + " "))
      )
      .join("\n"),
    inputSchema: schema,
    annotations: { readOnlyHint: false, destructiveHint: true },
    execute: (input, context) => executeEdits(input, context),
  };
  async function executeEdits(
    input: unknown,
    context?: Parameters<AgentTool["execute"]>[1],
    page = false
  ) {
    const ops = editOps(input, options, page);
    if (!Array.isArray(ops)) {
      return ops;
    }

    if (mode === "propose") {
      const open = openProposal() ?? createDocxProposal(session);
      const before = open.preview;
      const added = open.add(ops, { onRefusal: "skip" });
      if (!added.ok) {
        return errorResult(added.error.message, { refused: [added.error] });
      }
      if (added.results.length > 0) {
        proposal = open;
        previewRevision = session.getRevision();
        options.onProposal?.(open);
      }
      return editReport(
        PROPOSED,
        ops.length,
        before,
        open.preview,
        added.results,
        added.refused,
        policy,
        { proposed: added.touched.length > 0 }
      );
    }

    const before = session.getModel();
    const applied = session.apply(ops as never, {
      origin: "agent",
      onRefusal: "skip",
      ...(context?.turnId === undefined ? {} : { group: context.turnId }),
    });
    if (!applied.ok) {
      // Nothing in the batch was looked at: the document cannot be edited.
      return errorResult(applied.error.message, { refused: [applied.error] });
    }
    return editReport(
      APPLIED,
      ops.length,
      before,
      session.getModel(),
      applied.results,
      applied.refused,
      policy,
      { applied: applied.touched.length > 0, revision: applied.revision }
    );
  }

  const insertAtPage: AgentTool = {
    name: "docx_insert_at_page",
    title: "Insert at page boundary",
    description: "Insert at the first or last body text position of a physical page in the current layout. Supply text for inline insertion or paragraphs for standalone paragraphs. Content may reflow after insertion. Read the page before editing.",
    annotations: edit.annotations,
    inputSchema: {
      type: "object", additionalProperties: false, required: ["page", "edge"],
      properties: {
        page: { type: "integer", description: "Physical page number, starting at 1." },
        edge: { type: "string", enum: ["top", "end"] },
        text: { type: "string", description: "Text to insert inline, including any spaces." },
        paragraphs: EDIT_SCHEMA.properties!.ops!.items!.properties!.paragraphs!,
      },
    },
    async execute(input, context) {
      const args = withoutNulls(input);
      if (!isRecord(args) || (args.edge !== "top" && args.edge !== "end")) return errorResult("Supply a page and an edge of top or end.");
      if ((args.text !== undefined) === (args.paragraphs !== undefined)) return errorResult("Supply either text or paragraphs.");
      const model = visibleModel();
      if ("content" in model) return model;
      try {
        const layout = getPage(args.page, model);
        const observed = observedPages.get(args.page as number);
        const edge = args.edge === "top" ? 0 : -1;
        const position = layout.ranges.at(edge);
        if (!position) return errorResult("This page has no body text position for insertion.");
        const offset = args.edge === "top" ? position.start : position.end;
        const previous = observed?.[args.edge];
        if (observed && (observed.revision !== session.getRevision() || previous?.block !== position.block ||
            (args.edge === "top" ? previous.start : previous.end) !== offset)) {
          return errorResult("The page boundary has moved. Read the page again before inserting.");
        }
        const index = indexDocxBlocks(model);
        const entry = findDocxBlock(index, position.block);
        if (entry?.node.type !== "paragraph") return errorResult("The page no longer contains this paragraph.");
        if (args.paragraphs && (args.edge === "top" ? offset === 0 : offset === paragraphText(entry.node).length)) {
          const owner = model.nodes[entry.bodyIndex]!;
          const members = entry.cellPath ? index.entries.filter(member => member.bodyIndex === entry.bodyIndex && member.node.type === "paragraph") : undefined;
          if (members ? members.at(edge)?.id === entry.id : args.edge === "end" && offset === 0) {
            const anchor = args.edge === "top" ? { before: owner.blockId } : { after: owner.blockId };
            return edit.execute({ ops: [{ op: "insertParagraphs", ...anchor, paragraphs: args.paragraphs }] }, context);
          }
        }
        const op = { op: "insertAtOffset", block: entry.id, offset, expectedText: paragraphText(entry.node),
          ...(args.paragraphs === undefined ? { text: args.text } : { paragraphs: args.paragraphs }) };
        return executeEdits({ ops: [op] }, context, true);
      } catch (error) {
        if (error instanceof RangeError) return errorResult(error.message);
        throw error;
      }
    },
  };

  const getContext = (): string | undefined => {
    const context = session.view?.getContext();
    if (!context) {
      return undefined;
    }
    const toShort = shortIds(session.getModel());
    const lines: string[] = [];
    const selection = context.selection ?? [];
    const quoted = selection.filter((target) => target.find !== undefined);
    if (quoted.length > 0) {
      lines.push(
        quoted.length === 1
          ? "The user has selected this text:"
          : `The user has selected text in ${quoted.length} blocks:`
      );
      for (const target of quoted.slice(0, SHOWN_BLOCKS)) {
        lines.push(
          `[${toShort(target.block)}] ${JSON.stringify(clip(target.find!))}${
            target.occurrence === undefined
              ? ""
              : ` (occurrence ${target.occurrence} in the block)`
          }`
        );
      }
      if (quoted.length > SHOWN_BLOCKS) {
        lines.push(`…and ${quoted.length - SHOWN_BLOCKS} more blocks.`);
      }
    } else if (selection.length > 0) {
      lines.push(
        `The user's cursor is in block ${toShort(selection[0]!.block)}.`
      );
    }
    const visible = context.visibleBlocks;
    if (visible.length > 0) {
      lines.push(
        visible.length === 1
          ? `On the user's screen: block ${toShort(visible[0]!)}.`
          : `On the user's screen: blocks ${toShort(visible[0]!)} to ${toShort(visible[visible.length - 1]!)}.`
      );
    }
    return lines.length > 0 ? lines.join("\n") : undefined;
  };

  const guidance = operations.includes("replaceText")
    ? INSTRUCTIONS
    : INSTRUCTIONS.split("\n")
        .filter((line) => !line.includes("replaceText"))
        .join("\n");
  const base =
    mode === "off"
      ? READ_ONLY_INSTRUCTIONS
      : mode === "propose"
      ? guidance + PROPOSE_INSTRUCTIONS
      : guidance;
  return {
    tools: mode === "off" ? [read, find] : resolvePage && canInsertAtPage ? [read, find, edit, insertAtPage] : [read, find, edit],
    instructions: base + (session.view ? VIEW_INSTRUCTIONS : "") + (resolvePage
      ? "\nFor a page number, pass its one-based number as page to docx_read." +
        (mode === "off" || !canInsertAtPage ? "" : " For insertion at a page boundary use docx_insert_at_page with that page and edge top or end.")
      : "\nPhysical page boundaries are unavailable. Ask for quoted text or a heading when a request depends on a page number."),
    getProposal: openProposal,
    getContext,
  };
}
