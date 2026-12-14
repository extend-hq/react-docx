import { extractDocumentReview, type DocModel } from "@extend-ai/react-docx-doc-model";
import { indexDocxBlocks, shortDocxBlockId } from "./blocks";
import { paragraphText } from "./text";
import { errorResult, textResult } from "./tool";

function prefix(text: string, limit: number) {
  if (limit >= text.length) return text;
  const splitPair = /[\uDC00-\uDFFF]/.test(text.charAt(limit));
  return text.slice(0, splitPair ? limit === 1 ? 2 : limit - 1 : limit);
}

export async function readComments(model: DocModel, from?: string, limit?: number, budget = 24000) {
  const cursor = from === undefined ? undefined : /^comment:(\d+):(\d+)$/.exec(from);
  if (from !== undefined && !cursor) return errorResult("Use the continuation cursor from a comment read.");
  if (!Number.isSafeInteger(budget) || budget < 1) return errorResult("The read limit must be a positive integer.");
  const { comments } = await extractDocumentReview(model);
  const start = Number(cursor?.[1] ?? 0);
  const offset = Number(cursor?.[2] ?? 0);
  if (cursor && (!comments[start] || offset > comments[start]!.text.length ||
      /[\uDC00-\uDFFF]/.test(comments[start]!.text.charAt(offset)))) {
    return errorResult("The comment cursor is stale. Read comments from the beginning.");
  }
  const index = indexDocxBlocks(model);
  const byId = new Map(comments.map(comment => [comment.id, comment]));
  const entries = [];
  const lines: string[] = [];
  let next: string | undefined;
  let used = 0;
  for (let i = start; i < comments.length; i++) {
    const comment = comments[i]!;
    if (entries.length === limit) {
      next = `comment:${i}:0`;
      break;
    }
    const parent = comment.parentId == null ? undefined : byId.get(comment.parentId);
    const anchor = comment.targets.length ? comment : parent ?? comment;
    const target = anchor.targets[0] ?? anchor.reference;
    const node = target && index.byId.get(target.nodeId)?.node;
    const block = target && node ? shortDocxBlockId(index, target.nodeId) : undefined;
    const quote = node?.type === "paragraph" && target?.start != null && target.end != null
      ? paragraphText(node).slice(target.start, target.end) : undefined;
    const excerpt = quote && prefix(quote, Math.min(240, Math.floor(budget / 3)));
    const position = i === start ? offset : 0;
    const remaining = comment.text.slice(position);
    const space = budget - used - (excerpt?.length ?? 0);
    if (entries.length && remaining.length > space) {
      next = `comment:${i}:0`;
      break;
    }
    const entry = {
      id: comment.id, parentId: comment.parentId ?? undefined,
      resolved: !!(comment.resolved || parent?.resolved),
      author: comment.author ? prefix(comment.author, 128) : undefined, block,
      quote: excerpt, text: prefix(remaining, Math.max(1, space)),
      ...(anchor.targets.length > 1 || quote !== excerpt ? { partialAnchor: true } : {}),
    };
    const end = position + entry.text.length;
    entries.push(entry);
    const line = JSON.stringify(entry);
    lines.push(line);
    used += line.length + 1;
    if (end < comment.text.length) {
      next = `comment:${i}:${end}`;
      break;
    }
  }
  if (next) lines.push(`Continue with comments: true, from: ${JSON.stringify(next)}.`);
  return textResult(lines.join("\n") || "No comments.", {
    comments: entries, total: comments.length, ...(next ? { next } : {}),
  });
}
