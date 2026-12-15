import { storyOfBlock } from "./blocks";
import { extraDefinitions, isExtraOp } from "./extra-ops";
import type { DocxOp } from "./types";

/** A pending edit must either round-trip as native review markup or wait for approval. */
export function requiresAcceptance(ops: readonly DocxOp[]): boolean {
  return ops.some(op => {
    if (op.op === "insertBreak" || op.op === "removeBreak") return op.pageSetup.breakType === "section";
    if (isExtraOp(op) && extraDefinitions[op.op].tracking !== "native") return true;
    return op.op === "formatText" && !!op.style.link && !!storyOfBlock(op.block);
  });
}
