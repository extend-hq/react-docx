import { extractDocumentReview, type DocModel } from "@extend-ai/react-docx-doc-model";
import { initWasm } from "@extend-ai/react-docx-wasm";
import { indexDocxBlocks, shortDocxBlockId } from "./blocks";
import { documentRevisions } from "./review-stories";
import { paragraphText } from "./text";
import { errorResult, textResult } from "./tool";

function prefix(text: string, limit: number) {
  if (limit >= text.length) return text;
  const splitPair = /[\uDC00-\uDFFF]/.test(text.charAt(limit));
  return text.slice(0, splitPair ? limit === 1 ? 2 : limit - 1 : limit);
}

type ReviewItem = { text?: string };

function pageReview<T extends ReviewItem>(
  kind: "comment" | "revision",
  items: T[],
  from: string | undefined,
  limit: number | undefined,
  budget: number,
  describe: (item: T) => { quote?: string; [field: string]: unknown }
) {
  const cursor = from === undefined ? undefined : /^(comment|revision):(\d+):(\d+)$/.exec(from);
  if (from !== undefined && cursor?.[1] !== kind)
    return errorResult(`Use the continuation cursor from a ${kind} read.`);
  if (!Number.isSafeInteger(budget) || budget < 1) return errorResult("The read limit must be a positive integer.");
  const start = Number(cursor?.[2] ?? 0);
  const offset = Number(cursor?.[3] ?? 0);
  const firstText = items[start]?.text ?? "";
  if (cursor && (!items[start] || offset > firstText.length ||
      /[\uDC00-\uDFFF]/.test(firstText.charAt(offset)))) {
    return errorResult(`The ${kind} cursor is stale. Read ${kind}s from the beginning.`);
  }
  const entries = [];
  const lines: string[] = [];
  let next: string | undefined;
  let used = 0;
  for (let i = start; i < items.length; i++) {
    if (entries.length === limit) {
      next = `${kind}:${i}:0`;
      break;
    }
    const item = items[i]!;
    const description = describe(item);
    const position = i === start ? offset : 0;
    const text = item.text ?? "";
    const remaining = text.slice(position);
    const space = budget - used - (description.quote?.length ?? 0);
    if (entries.length && remaining.length > space) {
      next = `${kind}:${i}:0`;
      break;
    }
    const entry = { ...description, text: prefix(remaining, Math.max(1, space)) };
    const end = position + entry.text.length;
    entries.push(entry);
    const line = JSON.stringify(entry);
    lines.push(line);
    used += line.length + 1;
    if (end < text.length) {
      next = `${kind}:${i}:${end}`;
      break;
    }
  }
  if (next) lines.push(`Continue with ${kind}s: true, from: ${JSON.stringify(next)}.`);
  return textResult(lines.join("\n") || `No ${kind}s.`, {
    [kind + "s"]: entries, total: items.length, ...(next ? { next } : {}),
  });
}

export async function readComments(model: DocModel, from?: string, limit?: number, budget = 24000) {
  const { comments } = await extractDocumentReview(model);
  const index = indexDocxBlocks(model);
  const byId = new Map(comments.map(comment => [comment.id, comment]));
  return pageReview("comment", comments, from, limit, budget, comment => {
    const parent = comment.parentId == null ? undefined : byId.get(comment.parentId);
    const anchor = comment.targets.length ? comment : parent ?? comment;
    const target = anchor.targets[0] ?? anchor.reference;
    const node = target && index.byId.get(target.nodeId)?.node;
    const block = target && node ? shortDocxBlockId(index, target.nodeId) : undefined;
    const quote = node?.type === "paragraph" && target?.start != null && target.end != null
      ? paragraphText(node).slice(target.start, target.end) : undefined;
    const excerpt = quote && prefix(quote, Math.min(240, Math.floor(budget / 3)));
    return {
      id: comment.id, parentId: comment.parentId ?? undefined,
      ...(comment.date && { date: prefix(comment.date, 64) }),
      resolved: !!(comment.resolved || parent?.resolved),
      author: comment.author ? prefix(comment.author, 128) : undefined, block, quote: excerpt,
      ...(anchor.targets.length > 1 || quote !== excerpt ? { partialAnchor: true } : {}),
    };
  });
}

export async function readRevisions(model: DocModel, from?: string, limit?: number, budget = 24000) {
  await initWasm();
  const index = indexDocxBlocks(model, "all");
  const revisions = documentRevisions(model, index);
  return pageReview("revision", revisions, from, limit, budget, revision => {
    const ref = revision.sourceRefs[0];
    const entry = ref && index.byId.get(ref.nodeId);
    return {
      id: revision.id, kind: revision.kind, scope: revision.scope,
      ...(entry && { block: shortDocxBlockId(index, entry.id) }),
      ...(entry?.story?.location ?? (ref && { story: ref.story })),
      ...(revision.author && { author: prefix(revision.author, 128) }),
      ...(revision.date && { date: prefix(revision.date, 64) }),
    };
  });
}
