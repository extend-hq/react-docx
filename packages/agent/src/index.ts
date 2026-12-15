export * from "./types";
export * from "./tool";
export { decodeImageInput } from "./image-input";
export type { DocxStory } from "./stories";
export * from "./store";
export { createDocxAgentRevisions, type DocxAgentRevisions, type DocxRevisionAuthor } from "./revisions";
export {
  applyDocxOps,
  pinDocxOps,
  textEditBlockers,
  type DocxApplyOpsOptions,
  type DocxApplyOpsResult,
  type DocxBodyEdit,
} from "./apply";
export {
  findDocxBlock,
  indexDocxBlocks,
  isStaleDocxBlockId,
  shortDocxBlockId,
  type DocxBlockEntry,
  type DocxBlockIndex,
} from "./blocks";
export {
  diffDocxBlocks,
  revertDocxBlocks,
  type DocxBlockDiff,
} from "./diff";
export {
  findInDocx,
  readDocx,
  renderDocxBlocks,
  type DocxBlockView,
  type DocxFindMatch,
  type DocxFindOptions,
  type DocxFindResult,
  type DocxReadOptions,
  type DocxReadResult,
} from "./read";
export { createDocxSession, type DocxSessionOptions } from "./session";
export {
  createDocxReview,
  type DocxReview,
  type DocxReviewItem,
} from "./review";
export {
  createDocxProposal,
  type DocxProposal,
  type DocxProposalResult,
  type DocxProposalEdit,
  type DocxProposalAcceptOptions,
  type DocxProposalSnapshot,
} from "./proposal";
export {
  createDocxTools,
  runDocxEdit,
  type DocxEditOutcome,
  type DocxTools,
  type DocxToolsOptions,
} from "./tools";
export { locateQuote, paragraphText } from "./text";
export { createDocxTextCopy } from "./text-copy";
export { createDocxAgent, resolveDocxInsertionConflict, type DocxAgent, type DocxAgentOptions, type DocxAgentStream } from "./extension";
export { streamingTextPrefix, type DocxStreamText, type DocxToolStreamEvent, type LiveEditWriting } from "./live-edit";
