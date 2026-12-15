import {
  extractDocumentReviewSync,
  escapeXmlText,
  setXmlAttribute,
  normalizeDocModel,
  withRevisionLinks,
  scanBalancedXml,
  xmlAttribute,
  type DocModel,
  type DocNode,
  type DocumentCommentDefinition,
  type DocumentRevision,
  type ParagraphNode,
  type TableRowNode,
  type XmlElementRange,
} from "@extend-ai/react-docx-doc-model";
import { createMinimalDocxPackage } from "@extend-ai/react-docx-ooxml-core";
import { currentParagraphXml, provenanceOf } from "@extend-ai/react-docx-editor-ops";
import { mapsToWasmPackage, wasmBuildDocModelFromPackageSync } from "@extend-ai/react-docx-wasm";
import { restoreAuthoredDrawings } from "./drawing-preview";
import { diffDocxBlocks } from "./diff";
import { protectedKindsInParagraph, withoutAllowed } from "./protect";
import { paragraphText } from "./text";
import { decideStories } from "./review-stories";
import { indexDocxBlocks, type DocxBlockEntry } from "./blocks";
import {
  invalid,
  materializeParagraph,
  OpFailure,
  type DocxApplyOpsOptions,
  type OpDefinition,
  type Step,
} from "./op-core";
import { inside, visibleRuns, xmlTree } from "./revision-xml";

export type Decision =
  | { action: "accept" | "reject"; revisionId: string }
  | { action: "acceptAll" | "rejectAll" };
type CommentAction = { action: "resolve" | "reopen" | "edit" | "reply" | "delete"; commentId: number };
export type Op = { op: "review"; review: Decision | CommentAction; text?: string; author?: string; date?: string };

const labels = {
  accept: "Accept tracked change",
  reject: "Reject tracked change",
  acceptAll: "Accept all tracked changes",
  rejectAll: "Reject all tracked changes",
  resolve: "Resolve comment thread",
  reopen: "Reopen comment thread",
  edit: "Edit comment",
  reply: "Reply to comment",
  delete: "Delete comment and replies",
};

export const definitions: Record<Op["op"], OpDefinition> = {
  review: {
    label: "Review document",
    fields: ["review", "text", "author", "date"],
    help: "{review:{action,revisionId?|commentId?},text?} Accept or reject a tracked change by revisionId (accept, reject), or use acceptAll or rejectAll. For a numeric commentId use resolve, reopen, delete (including replies), edit or reply. Supply top-level text for edit or reply.",
    properties: {
      review: {
        type: "object",
        properties: {
          action: { type: "string", enum: Object.keys(labels) },
          revisionId: { type: "string" },
          commentId: { type: "integer" },
        },
        required: ["action"],
        additionalProperties: false,
      },
    },
  },
};

function nonempty(value: unknown, field: string) {
  if (
    typeof value !== "string" ||
    !value.trim() ||
    /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value)
  )
    throw invalid(`Provide nonempty valid text for ${field}.`);
  return value.replace(/\r\n?/g, "\n");
}

export function commentDate(value: unknown): { date?: string } {
  if (value === undefined) return {};
  if (typeof value !== "string" || !Number.isFinite(Date.parse(value)))
    throw invalid("Provide a valid comment timestamp.");
  return { date: new Date(value).toISOString() };
}

export function parse(value: Record<string, unknown>): Op {
  if (!value.review || typeof value.review !== "object" || Array.isArray(value.review))
    throw invalid("Supply a review action.");
  const { action, commentId, revisionId, ...other } = value.review as Record<string, unknown>;
  if (Object.keys(other).some((k) => other[k] != null)) throw invalid("Unexpected review option.");
  if (value.text != null && action !== "edit" && action !== "reply")
    throw invalid("Only edit and reply use comment text.");
  switch (action) {
    case "accept":
    case "reject":
      if (commentId != null || typeof revisionId !== "string" || !revisionId)
        throw invalid("Supply the revisionId from a tracked changes read.");
      return { op: "review", review: { action, revisionId } };
    case "acceptAll":
    case "rejectAll":
      if (commentId != null || revisionId != null)
        throw invalid("Bulk review actions do not take an id.");
      return { op: "review", review: { action } };
    case "resolve":
    case "reopen":
    case "edit":
    case "reply":
    case "delete":
      if (
        revisionId != null ||
        typeof commentId !== "number" ||
        !Number.isSafeInteger(commentId) ||
        commentId < 0
      )
        throw invalid("Supply the numeric commentId from a comment read.");
      return {
        op: "review",
        review: { action, commentId },
        ...(action === "edit" || action === "reply" ? { text: nonempty(value.text, "text") } : {}),
        ...(action === "reply" ? { author: nonempty(value.author ?? "Assistant", "author"), ...commentDate(value.date) } : {}),
      };
    default:
      throw invalid("Unknown review action.");
  }
}

function unsupported(message: string): never {
  throw new OpFailure("unsupported_target", message);
}

function selectedRevisions(model: DocModel, review: Decision) {
  const { revisions } = extractDocumentReviewSync(model);
  if (!("revisionId" in review)) return revisions;
  const selected = revisions.filter((r) => r.id === review.revisionId);
  if (selected.length !== 1) unsupported("Cannot identify the tracked change. Read revisions again.");
  const change = selected[0]!;
  if (change.kind !== "move_from" && change.kind !== "move_to") return selected;
  const pair = revisions.filter(
    (r) =>
      r.moveName === change.moveName &&
      r.sourceRefs[0]?.partName === change.sourceRefs[0]?.partName &&
      (r.kind === "move_from" || r.kind === "move_to")
  );
  if (
    !change.moveName ||
    pair.length !== 2 ||
    pair[0]!.kind === pair[1]!.kind ||
    pair.some((r) => r.scope !== "text")
  )
    unsupported("Cannot identify both ends of the move.");
  return pair;
}

function thread(model: DocModel, id: number) {
  const comments = model.metadata.comments ?? [];
  const byId = new Map(comments.map((c) => [c.id, c]));
  const comment = byId.get(id);
  if (!comment || byId.size !== comments.length)
    unsupported("Cannot identify the comment. Read comments again.");
  const seen = new Set<number>();
  let root = comment;
  while (root.parentId != null) {
    const parent = byId.get(root.parentId);
    if (!parent || seen.has(parent.id)) unsupported("The comment thread has invalid parent links.");
    seen.add(root.id);
    root = parent;
  }
  const children = new Map<number, number[]>();
  for (const c of comments) {
    if (c.parentId == null) continue;
    const siblings = children.get(c.parentId) ?? [];
    siblings.push(c.id);
    children.set(c.parentId, siblings);
  }
  const descendants = (id: number) => {
    const ids = new Set([id]);
    for (const parent of ids) for (const child of children.get(parent) ?? []) ids.add(child);
    return ids;
  };
  return { comments, comment, root, members: descendants(root.id), subtree: descendants(id) };
}

export function describeReview(model: DocModel, op: Op) {
  const { review } = op;
  const label = labels[review.action];
  if ("commentId" in review) {
    const { comments, members } = thread(model, review.commentId);
    const context = comments
      .filter((c) => members.has(c.id))
      .map((c) => `#${c.id} ${c.author ?? ""}${c.resolved ? " (resolved)" : ""} · ${c.text}`)
      .join("\n");
    const fingerprint = comments.filter((c) => members.has(c.id));
    return { label, context, after: op.text, fingerprint };
  }
  const revisions = selectedRevisions(model, review);
  return {
    label,
    fingerprint: revisions,
    context: revisions
      .map((r) =>
        [r.scope, r.kind, r.author, r.text || JSON.stringify(r.properties)].filter(Boolean).join(" · ")
      )
      .join("\n"),
  };
}

function assertEditableComment(comment: DocumentCommentDefinition) {
  if (!comment.sourceXml) return;
  const xml = comment.sourceXml;
  const tree = xmlTree(xml);
  const safe =
    tree.root.tagName === "w:comment" &&
    !/<w:(?:ins|del|rPrChange|pPrChange|sectPr|moveFrom|moveTo)\b/.test(xml) &&
    tree
      .children(tree.root)
      .every(
        (p) =>
          p.tagName === "w:p" &&
          tree
            .children(p)
            .every(
              (run) =>
                run.tagName === "w:pPr" ||
                run.tagName === "w:proofErr" ||
                (run.tagName === "w:r" &&
                  tree
                    .children(run)
                    .every((el) => /^w:(?:rPr|t|br|cr|tab|annotationRef)$/.test(el.tagName)))
            )
      );
  if (!safe) unsupported("This comment contains rich content. Reply instead of replacing its text.");
}

function paragraphId(comments: DocumentCommentDefinition[], id: number) {
  const used = new Set<string>();
  for (const c of comments) {
    if (c.extendedParagraphId) used.add(c.extendedParagraphId.toUpperCase());
    for (const match of c.sourceXml?.matchAll(/\bw14:paraId\s*=\s*["']([\da-f]{8})["']/gi) ?? [])
      used.add(match[1]!.toUpperCase());
  }
  let candidate = 0x60000000 + (id & 0x0fffffff);
  while (used.has(candidate.toString(16).toUpperCase())) candidate++;
  return candidate.toString(16).toUpperCase();
}

function nextCommentId(model: DocModel) {
  const comments = model.metadata.comments ?? [];
  const deleted = model.metadata.commentEdits?.deletedIds ?? [];
  const id =
    Math.max(
      comments.reduce((max, c) => Math.max(max, c.id), -1),
      deleted.reduce((max, id) => Math.max(max, id), -1)
    ) + 1;
  if (id > 0x7fffffff) unsupported("No available comment id.");
  return id;
}

function insertCommentBoundary(xml: string, offset: number, id: number, start: boolean) {
  const tree = xmlTree(xml);
  const { runs, text } = visibleRuns(tree);
  const run = runs.find((r) =>
    start ? r.start <= offset && r.end > offset : r.start < offset && r.end >= offset
  );
  if (!run || /[\uDC00-\uDFFF]/.test(text.charAt(offset)))
    unsupported("Cannot place the comment at this text boundary.");
  const marker = start
    ? `<w:commentRangeStart w:id="${id}"/>`
    : `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
  const el = run.el;
  if (offset === run.start || offset === run.end) {
    const at = start ? el.start : el.end;
    return xml.slice(0, at) + marker + xml.slice(at);
  }
  const part = run.parts[0];
  if (
    !part ||
    run.parts.length !== 1 ||
    part.el.tagName !== "w:t" ||
    (run.properties && tree.raw(run.properties).includes("<w:rPrChange"))
  )
    unsupported("This comment boundary would split a field or a complex run.");
  const props = run.properties ? tree.raw(run.properties) : "";
  const open = setXmlAttribute(part.el.openTag, "xml:space", "preserve");
  const segment = (value: string) => inside(el, props + open + escapeXmlText(value) + "</w:t>");
  const at = offset - run.start;
  return (
    xml.slice(0, el.start) +
    segment(part.text.slice(0, at)) +
    marker +
    segment(part.text.slice(at)) +
    xml.slice(el.end)
  );
}

export function addAnchoredComment(
  model: DocModel,
  entry: DocxBlockEntry,
  { start, end }: { start: number; end: number },
  text: string,
  author: string,
  date?: string
): Step {
  const p = entry.node;
  if (
    entry.depth ||
    p.type !== "paragraph" ||
    end <= start ||
    p.commentRanges?.length ||
    p.children.some((child) => child.type !== "text" || child.fieldInstruction || child.noteReference)
  )
    unsupported("Select a nonempty text range for a comment.");
  const id = nextCommentId(model);
  const comments = model.metadata.comments ?? [];
  const comment = {
    id,
    author: nonempty(author, "author"),
    ...commentDate(date),
    text: nonempty(text, "text"),
    isNew: true,
    extendedParagraphId: paragraphId(comments, id),
    resolved: false,
    sourceResolved: false,
  };
  const xml = sourceOf(model, p);
  let sourceXml: string;
  try {
    if (visibleRuns(xmlTree(xml)).text !== paragraphText(p))
      unsupported("The paragraph source no longer matches its text.");
    sourceXml = insertCommentBoundary(insertCommentBoundary(xml, end, id, false), start, id, true);
  } catch (error) {
    if (error instanceof OpFailure) throw error;
    unsupported("Cannot identify safe text boundaries for this comment.");
  }
  let pos = 0;
  const children = p.children.flatMap((run) => {
    if (run.type !== "text") unsupported("A non-text run cannot be split for this comment.");
    const left = pos;
    pos += run.text.length;
    const cuts = [left, ...[start, end].filter((offset) => offset > left && offset < pos), pos];
    return cuts.slice(1).map((to, i) => ({ ...run, text: run.text.slice(cuts[i]! - left, to - left) }));
  });
  const nodes = model.nodes.slice();
  nodes[entry.bodyIndex] = {
    ...p,
    sourceXml,
    children,
    sourceTextPatch: undefined,
    sourceRunProvenance: provenanceOf(children),
  };
  const next = { ...model, nodes, metadata: { ...model.metadata, comments: [...comments, comment] } };
  const created = extractDocumentReviewSync(next).comments.find((c) => c.id === id);
  if (!created?.targets.some((t) => t.nodeId === entry.id && t.start === start && t.end === end))
    unsupported("Cannot preserve the requested comment range in this paragraph.");
  return { model: next, result: { op: "addComment", changed: [entry.id], created: [], removed: [] } };
}

function stripMarkers(xml: string, ids: Set<number>) {
  if (!xml.includes("<w:comment")) return xml;
  const scan = scanBalancedXml(xml);
  if (scan.malformed) unsupported("The comment anchor has malformed markup.");
  let start = 0,
    output = "";
  for (const el of scan.elements) {
    if (!/^w:comment(?:Reference|RangeStart|RangeEnd)$/.test(el.tagName)) continue;
    const id = xmlAttribute(el.openTag, "w:id");
    if (id === undefined || !ids.has(Number(id))) continue;
    output += xml.slice(start, el.start);
    start = el.end;
  }
  return output + xml.slice(start);
}

function removeAnchors(node: DocNode, ids: Set<number>): DocNode {
  const sourceXml = node.sourceXml && stripMarkers(node.sourceXml, ids);
  if (node.type === "paragraph") {
    const commentRanges = node.commentRanges?.filter((c) => !ids.has(c.commentId));
    if (sourceXml === node.sourceXml && commentRanges?.length === node.commentRanges?.length) return node;
    return { ...node, sourceXml, commentRanges };
  }
  if (sourceXml && sourceXml === node.sourceXml) return node;
  const rows = node.rows.map((row) => ({
    ...row,
    cells: row.cells.map((cell) => ({
      ...cell,
      nodes: cell.nodes.map((child) => removeAnchors(child, ids)),
    })),
  }));
  const sourceTextPatches = node.sourceTextPatches?.map((patch) => ({
    sourceParagraphXml: stripMarkers(patch.sourceParagraphXml, ids),
    paragraph: removeAnchors(patch.paragraph, ids) as ParagraphNode,
  }));
  return { ...node, sourceXml, rows, sourceTextPatches };
}

function commentOp(model: DocModel, review: CommentAction, op: Op): Step {
  const { comments, root, comment, members, subtree } = thread(model, review.commentId);
  const { action } = review;
  const prior = model.metadata.commentEdits ?? { deletedIds: [], editedIds: [] };
  let edits = model.metadata.commentEdits;
  let next = comments;
  let nodes = model.nodes;
  if (action === "delete") {
    nodes = model.nodes.map((n) => removeAnchors(n, subtree));
    next = comments.filter((c) => !subtree.has(c.id));
    edits = {
      deletedIds: [...new Set([...prior.deletedIds, ...subtree])],
      editedIds: prior.editedIds.filter((id) => !subtree.has(id)),
    };
  } else if (action === "edit") {
    if (comment.text !== op.text) {
      assertEditableComment(comment);
      next = comments.map((c) => (c === comment ? { ...c, text: op.text!, nodes: undefined } : c));
      edits = { ...prior, editedIds: [...new Set([...prior.editedIds, comment.id])] };
    }
  } else {
    const resolved = action === "resolve";
    next = comments.map((c) => {
      if (!(resolved ? c === root : members.has(c.id)) || !!c.resolved === resolved) return c;
      return { ...c, resolved, resolutionDirty: c.sourceResolved !== resolved };
    });
    if (action === "reply") {
      const id = nextCommentId(model);
      if (!root.extendedParagraphId) {
        const extendedParagraphId = paragraphId(next, root.id);
        next = next.map((c) => (c.id === root.id ? { ...c, extendedParagraphId } : c));
      }
      next.push({
        id,
        parentId: root.id,
        author: op.author,
        ...commentDate(op.date),
        text: op.text!,
        isNew: true,
        extendedParagraphId: paragraphId(next, id),
        resolved: false,
        sourceResolved: false,
      });
    }
  }
  if (next.length === comments.length && next.every((c, i) => c === comments[i]))
    return { model, result: { op: "review", changed: [], created: [], removed: [] } };
  const anchors = extractDocumentReviewSync(model).comments.filter((c) => members.has(c.id));
  const changed = [
    ...new Set(
      anchors.flatMap((c) => [
        ...c.targets.map((t) => t.nodeId),
        ...(c.reference ? [c.reference.nodeId] : []),
      ])
    ),
  ];
  return {
    model: { ...model, nodes, metadata: { ...model.metadata, comments: next, commentEdits: edits } },
    result: { op: "review", changed, created: [], removed: [] },
  };
}

type Element = XmlElementRange;
const properties = new Set([
  "w:rPrChange",
  "w:pPrChange",
  "w:tblPrChange",
  "w:tblGridChange",
  "w:trPrChange",
  "w:tcPrChange",
]);
const marks = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:cellIns", "w:cellDel"]);

function sourceOf(model: DocModel, node: DocNode): string {
  if (node.type === "paragraph") return currentParagraphXml(node) ?? materializeParagraph(model, node);
  let xml = node.sourceXml;
  if (!xml) unsupported("The tracked table is missing its original markup.");
  for (const { sourceParagraphXml, paragraph } of node.sourceTextPatches ?? []) {
    const at = xml.indexOf(sourceParagraphXml);
    if (at < 0 || xml.lastIndexOf(sourceParagraphXml) !== at)
      unsupported("Cannot safely map pending table edits.");
    xml = xml.slice(0, at) + sourceOf(model, paragraph) + xml.slice(at + sourceParagraphXml.length);
  }
  return xml;
}

function matchRevision(el: Element, parent: Element | undefined, target: DocumentRevision) {
  if (!target.sourceId || xmlAttribute(el.openTag, "w:id") !== target.sourceId) return false;
  if (target.kind === "formatting") return properties.has(el.tagName);
  if (target.kind === "move_from" || target.kind === "move_to")
    return el.tagName === (target.kind === "move_from" ? "w:moveFrom" : "w:moveTo");
  const insertion = target.kind === "insertion";
  if (target.scope === "table_cell") return el.tagName === (insertion ? "w:cellIns" : "w:cellDel");
  if (target.scope === "table_row" && parent?.tagName !== "w:trPr") return false;
  if (target.scope === "paragraph_mark" && parent?.tagName !== "w:rPr") return false;
  if (target.scope === "text" && (parent?.tagName === "w:trPr" || parent?.tagName === "w:rPr"))
    return false;
  return el.tagName === (insertion ? "w:ins" : "w:del");
}

interface RevisionBlock {
  source: DocNode;
  xml?: string;
  join?: boolean;
  remove?: boolean;
}

function reviseBlock(
  model: DocModel,
  source: DocNode,
  targets: DocumentRevision[] | undefined,
  accept: boolean,
  options: DocxApplyOpsOptions
): RevisionBlock {
  const xml = sourceOf(model, source);
  const tree = xmlTree(xml);
  if (
    source.type === "paragraph" &&
    source.children.every((run) => run.type === "text" && !run.noteReference && !run.fieldInstruction) &&
    visibleRuns(tree).text !== paragraphText(source)
  )
    unsupported("The paragraph text no longer matches its tracked source.");
  const byStart = new Map(tree.elements.map((e) => [e.start, e]));
  const parent = (el: Element) => byStart.get(el.parentStart!);
  const selected = new Set(
    tree.elements.filter((el) =>
      targets
        ? targets.some((target) => matchRevision(el, parent(el), target))
        : properties.has(el.tagName) ||
          marks.has(el.tagName) ||
          /^w:move(?:From|To)Range(?:Start|End)$/.test(el.tagName)
    )
  );
  if (targets && selected.size !== targets.length)
    unsupported("The tracked change has ambiguous or missing source markup.");
  if (!selected.size) return { source };

  const discard = new Set<Element>();
  const previous = new Map<Element, Element>();
  const unwrap = new Set<Element>();
  const drop = new Set<Element>();
  let join = false;
  for (const el of selected) {
    const holder = parent(el);
    if (!holder) unsupported("Cannot identify the revision container.");
    if (targets && (el.tagName === "w:moveFrom" || el.tagName === "w:moveTo")) {
      const siblings = tree.children(holder);
      const start = siblings.find(
        (item) =>
          item.tagName === el.tagName + "RangeStart" &&
          item.end <= el.start &&
          xmlAttribute(item.openTag, "w:name") === targets[0]!.moveName
      );
      const id = start && xmlAttribute(start.openTag, "w:id");
      const end =
        id &&
        siblings.find(
          (item) =>
            item.tagName === el.tagName + "RangeEnd" &&
            item.start >= el.end &&
            xmlAttribute(item.openTag, "w:id") === id
        );
      if (!start || !end) unsupported("The move extends beyond its paragraph.");
      drop.add(start);
      drop.add(end);
    }
    if (properties.has(el.tagName)) {
      if (!accept) {
        const saved = tree.children(el);
        if (saved.length !== 1 || saved[0]!.tagName !== holder.tagName || previous.has(holder))
          unsupported("The original formatting is unavailable.");
        previous.set(holder, saved[0]!);
      }
      drop.add(el);
      continue;
    }
    if (!marks.has(el.tagName)) {
      drop.add(el);
      continue;
    }
    const keep =
      accept === (el.tagName === "w:ins" || el.tagName === "w:cellIns" || el.tagName === "w:moveTo");
    const container = parent(holder);
    if (holder.tagName === "w:rPr" && container?.tagName === "w:pPr") {
      if (!keep) {
        if (parent(container) !== tree.root || tree.root.tagName !== "w:p")
          unsupported("Cannot join paragraphs inside a tracked table.");
        join = true;
      }
      drop.add(el);
    } else if (holder.tagName === "w:trPr" || holder.tagName === "w:tcPr") {
      if (!container || !["w:tr", "w:tc"].includes(container.tagName))
        unsupported("Invalid table revision.");
      if (!keep) {
        const row = container.tagName === "w:tr" ? container : parent(container);
        if (!row || parent(row) !== tree.root) unsupported("Cannot safely remove a nested table member.");
        discard.add(container);
      }
      drop.add(el);
    } else if (
      !["w:p", "w:hyperlink", "w:sdtContent", "w:customXml", "w:smartTag", "w:ins", "w:del"].includes(
        holder.tagName
      )
    ) {
      unsupported("This revision is not a run, paragraph break or table member.");
    } else if (keep) unwrap.add(el);
    else discard.add(el);
  }
  for (const el of discard) {
    const content = tree.inner(el);
    const nestedChange =
      targets &&
      tree.elements.some((child) => {
        if (child.start <= el.start || child.end > el.end || selected.has(child)) return false;
        if (properties.has(child.tagName) || /^w:move/.test(child.tagName)) return true;
        if (!marks.has(child.tagName)) return false;
        // Row and cell revisions may include the same author's marks on their text.
        return (
          !["w:tr", "w:tc"].includes(el.tagName) ||
          child.tagName !== (accept ? "w:del" : "w:ins") ||
          xmlAttribute(child.openTag, "w:author") !== targets[0]!.author
        );
      });
    const lost = protectedKindsInParagraph({
      type: "paragraph",
      children: [],
      sourceXml: content,
    }).filter((kind) => kind !== "trackedChange" || nestedChange);
    const blocked = withoutAllowed(lost, options.allowLoss);
    if (blocked.length)
      throw new OpFailure(
        "protected_content",
        "Resolving the revision would drop other protected content.",
        { block: source.blockId, protected: blocked }
      );
    if (/<w:(?:footnoteReference|endnoteReference)\b/.test(content))
      unsupported("Resolving this revision would remove a note reference.");
  }

  function render(el: Element, restore = false, depth = 0): string {
    if (depth > 256) unsupported("The tracked markup is nested too deeply.");
    if (discard.has(el) || drop.has(el)) return "";
    if (restore && (el.tagName === "w:delText" || el.tagName === "w:delInstrText")) {
      const name = el.tagName === "w:delText" ? "w:t" : "w:instrText";
      const opening = el.openTag.replace(el.tagName, name);
      return el.selfClosing ? opening : opening + tree.inner(el) + `</${name}>`;
    }
    if (el.selfClosing && !unwrap.has(el)) return tree.raw(el);
    const saved = previous.get(el);
    if (saved) {
      // A previous paragraph style omits the end mark and section boundary.
      const retained = tree
        .children(el)
        .filter(
          (c) =>
            (el.tagName === "w:pPr" && (c.tagName === "w:rPr" || c.tagName === "w:sectPr")) ||
            marks.has(c.tagName)
        );
      if (retained.some((c) => tree.children(saved).some((old) => old.tagName === c.tagName)))
        unsupported("Cannot combine overlapping formatting changes.");
      return inside(el, tree.inner(saved) + retained.map((c) => render(c, restore, depth + 1)).join(""));
    }
    const restoreDeleted =
      restore || (unwrap.has(el) && (el.tagName === "w:del" || el.tagName === "w:moveFrom"));
    let result = "",
      at = el.openEnd;
    for (const child of tree.children(el)) {
      result += xml.slice(at, child.start) + render(child, restoreDeleted, depth + 1);
      at = child.end;
    }
    result += xml.slice(at, el.closeStart);
    return unwrap.has(el) ? result : el.openTag + result + xml.slice(el.closeStart, el.end);
  }

  if (
    source.type === "table" &&
    [...discard].some((el) => el.tagName === "w:tr" || el.tagName === "w:tc")
  ) {
    const rows: TableRowNode[] = [];
    const hidden = new Map(source.reviewRows?.map((r) => [r.sourceIndex, r.row]));
    let visible = 0;
    const rowElements = tree.children(tree.root).filter((el) => el.tagName === "w:tr");
    if (rowElements.length !== source.rows.length + hidden.size)
      unsupported("Cannot map wrapped table rows safely.");
    for (const [index, row] of rowElements.entries()) {
      const old = hidden.get(index) ?? source.rows[visible++];
      if (!old) unsupported("Cannot locate the tracked row.");
      if (discard.has(row)) continue;
      const cells = tree.children(row).filter((el) => el.tagName === "w:tc");
      if (cells.length !== old.cells.length)
        unsupported("Cannot map table cells to their original content.");
      const kept = old.cells.filter((_, i) => !discard.has(cells[i]!));
      if (!kept.length) unsupported("The change would leave a row without cells.");
      rows.push({ ...old, cells: kept });
    }
    if (!rows.length) return { source, remove: true };
    source = { ...source, rows, reviewRows: [] };
  }
  return { source, xml: render(tree.root), join };
}

function mergeBlocks(model: DocModel, left: RevisionBlock, right?: RevisionBlock) {
  const a = xmlTree(left.xml!);
  const content = (tree: typeof a) =>
    tree
      .children(tree.root)
      .filter((el) => el.tagName !== "w:pPr")
      .map(tree.raw)
      .join("");
  const before = content(a);
  if (/<w:(?:sectPr|pPrChange|rPrChange)\b/.test(a.raw(a.root)) && !before)
    unsupported("A paragraph join would remove a tracked property or section boundary.");
  if (!right || right.source.type !== "paragraph") {
    if (before)
      unsupported("The last paragraph mark cannot be merged across a table or document boundary.");
    left.remove = true;
    return;
  }
  const b = xmlTree(right.xml ?? sourceOf(model, right.source));
  const after = content(b);
  if (!before) {
    left.remove = true;
    return;
  }
  if (/<w:sectPr\b/.test(a.raw(a.root)) || /<w:sectPr\b/.test(b.raw(b.root)))
    unsupported("A paragraph join would remove a section boundary.");
  const props = a.children(a.root).find((el) => el.tagName === "w:pPr");
  if (
    b
      .children(b.root)
      .some((el) => el.tagName === "w:pPr" && /<w:(?:ins|del|pPrChange|rPrChange)\b/.test(b.raw(el)))
  )
    unsupported("A paragraph join would remove a separate tracked change.");
  left.xml = inside(a.root, (props ? a.raw(props) : "") + before + after);
  right.remove = true;
}

function allRows(node: Extract<DocNode, { type: "table" }>) {
  const rows = node.rows.slice();
  for (const hidden of node.reviewRows ?? []) rows.splice(hidden.sourceIndex, 0, hidden.row);
  return rows;
}

function restoreIds(node: DocNode, source: DocNode, id: string) {
  if (node.type !== source.type) unsupported("The edited block could not be recovered.");
  node.blockId = source.blockId ?? id;
  if (node.type === "paragraph" && source.type === "paragraph") restoreAuthoredDrawings(node, source);
  if (node.type !== "table" || source.type !== "table") return;
  const old = allRows(source);
  const rows = allRows(node);
  if (rows.length !== old.length) unsupported("Cannot safely preserve table row identities.");
  for (const [r, row] of rows.entries()) {
    if (old[r]!.cells.length !== row.cells.length)
      unsupported("Cannot safely preserve table cell identities.");
    for (const [c, cell] of row.cells.entries()) {
      const previous = old[r]!.cells[c]!;
      if (previous.nodes.length !== cell.nodes.length)
        unsupported("Cannot safely preserve table content.");
      cell.nodes.forEach((child, i) =>
        restoreIds(child, previous.nodes[i]!, `${node.blockId}/restored/${r}/${c}/${i}`)
      );
    }
  }
}

export function decideBody(model: DocModel, review: Decision, options: DocxApplyOpsOptions): Step {
  const selected = selectedRevisions(model, review);
  const single = "revisionId" in review;
  const accept = review.action === "accept" || review.action === "acceptAll";
  if (selected.some((r) => r.scope === "section" || r.kind === "cell_merge"))
    unsupported("Cannot safely resolve a section or merged-cell revision.");
  const targets = new Map<number, DocumentRevision[]>();
  if (single) {
    const index = indexDocxBlocks(model);
    for (const change of selected) {
      const ref = change.sourceRefs[0]?.nodeId;
      if (!ref) unsupported("The tracked block is no longer available.");
      const at =
        index.byId.get(ref)?.bodyIndex ??
        model.nodes.findIndex((n) => n.blockId && ref.startsWith(n.blockId + "/"));
      if (at < 0) unsupported("The tracked block is no longer available.");
      targets.set(at, [...(targets.get(at) ?? []), change]);
    }
  }
  const blocks: RevisionBlock[] = model.nodes.map((source, i) => {
    if (
      single
        ? !targets.has(i)
        : !source.sourceXml?.match(
            /<w:(?:ins|del|moveFrom|moveTo|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd|rPrChange|pPrChange|tblPrChange|tblGridChange|trPrChange|tcPrChange|cellIns|cellDel)\b/
          )
    )
      return { source };
    return reviseBlock(model, source, targets.get(i), accept, options);
  });
  let next: RevisionBlock | undefined;
  for (let i = blocks.length - 1; i >= 0; i--) {
    const block = blocks[i]!;
    if (block.join) mergeBlocks(model, block, next);
    if (!block.remove) next = block;
  }
  // Retain an editable end mark if the last section loses all its content.
  const lastStart = model.metadata.sections?.at(-1)?.startNodeIndex ?? 0;
  const last = blocks.at(-1);
  if (last?.remove && blocks.slice(lastStart).every((b) => b.remove)) {
    if (last.source.type !== "paragraph")
      unsupported("Add a paragraph after the last table before removing it.");
    last.remove = false;
  }
  const kept = blocks.filter((b) => !b.remove);
  const changed = kept.filter((b) => b.xml);
  if (!changed.length && kept.length === blocks.length) {
    if (selected.length) unsupported("The revision is outside the editable body.");
    return { model, result: { op: "review", changed: [], created: [], removed: [] } };
  }
  const name = (options.basePackage && model.metadata.sourcePartNames?.document) ?? "word/document.xml";
  const base = withRevisionLinks(options.basePackage, name, model.metadata.revisionLinks);
  const pkg = mapsToWasmPackage(base ?? createMinimalDocxPackage());
  const open =
    model.metadata.documentOpenTag ??
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
  pkg.parts[name] = {
    name,
    content: open + "<w:body>" + changed.map((b) => b.xml).join("") + "</w:body></w:document>",
  };
  const parsed = changed.length
    ? normalizeDocModel(wasmBuildDocModelFromPackageSync(pkg) as DocModel).nodes
    : [];
  if (parsed.length !== changed.length) unsupported("Cannot recover all edited blocks.");
  const changedIds = new Set<string>();
  let cursor = 0;
  const nodes = kept.map((block) => {
    if (!block.xml) return block.source;
    const node = parsed[cursor++]!;
    restoreIds(node, block.source, block.source.blockId!);
    if (node.blockId) changedIds.add(node.blockId);
    return node;
  });
  let offset = 0;
  const positions = blocks.map((block) => (block.remove ? offset : offset++));
  const sections =
    kept.length === blocks.length
      ? model.metadata.sections
      : model.metadata.sections?.map((s) => ({
          ...s,
          startNodeIndex: positions[s.startNodeIndex] ?? nodes.length,
        }));
  const result = { ...model, nodes, metadata: { ...model.metadata, sections } };
  const remaining = extractDocumentReviewSync(result).revisions;
  if (single ? remaining.some((r) => selected.some((s) => r.id === s.id)) : remaining.length)
    unsupported("The selected revisions could not all be resolved safely.");
  const diff = diffDocxBlocks(model, result);
  for (const id of diff.changed) changedIds.add(id);
  return {
    model: result,
    result: { op: "review", ...diff, changed: [...changedIds] },
    bodyEdits: blocks.flatMap((b, i) =>
      b.remove ? [{ index: positions[i]!, removed: 1, inserted: 0 }] : []
    ),
  };
}

export function apply(model: DocModel, op: Op, options: DocxApplyOpsOptions): Step {
  try {
    return "commentId" in op.review
      ? commentOp(model, op.review, op)
      : decideStories(model, op.review, options, decideBody);
  } catch (error) {
    if (error instanceof OpFailure) throw error;
    unsupported("Cannot safely apply this review action to the current markup.");
  }
}
