import type { DocxBlockId } from "@extend-ai/react-docx-agent";
import { editedBlocks, type AgentChatState } from "./chat";

/**
 * Where "Follow the assistant" takes the document.
 *
 * While the model writes paragraphs into the document, that is the paragraph
 * being written. An edit that arrives whole is gone to once, when it lands: to
 * the first block it changed or added. Edits arrive whole when they are not
 * new paragraphs (a replacement, a heading level), when the provider does not
 * send a call's input as it is written, and when edits are not shown while
 * they are written.
 *
 * An edit that was followed while it was written is not gone to again when it
 * is done: that would take the page back to its first paragraph. Nor is one
 * that was already there when the follower began, such as the last turn's
 * when the panel is opened again.
 */
export interface EditFollower {
  /**
   * The block the document should show now, if any. To be asked after every
   * change to the conversation, whether or not the answer is acted on, so that
   * it knows what has been and gone. Showing a block that is showing moves
   * nothing, so the block being written comes back each time.
   */
  next(state: AgentChatState): DocxBlockId | undefined;
}

export function createEditFollower(): EditFollower {
  /** The edit calls that have been gone to, or that need no going to. */
  const settled = new Set<string>();
  let begun = false;

  return {
    next(state) {
      // Before the finished calls are looked at: a call can be seen being
      // written and done in the same breath.
      for (const entry of state.writing) {
        settled.add(entry.toolCallId);
      }

      let landed: DocxBlockId | undefined;
      // Only the last message can be the turn that is running.
      const last = state.messages.at(-1);
      for (const part of last?.role === "assistant" ? last.parts : []) {
        if (part.type !== "tool" || settled.has(part.id)) {
          continue;
        }
        const blocks = editedBlocks(part);
        if (!blocks) {
          continue;
        }
        settled.add(part.id);
        // The latest edit wins. One that left nothing to show, having only
        // removed blocks, does not take the page anywhere.
        if (begun && blocks[0]) {
          landed = blocks[0];
        }
      }
      begun = true;

      return state.writing.at(-1)?.blocks.at(-1) ?? landed;
    },
  };
}
