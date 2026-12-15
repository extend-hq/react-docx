import * as React from "react";
import type { DocxDocumentStore } from "@extend-ai/react-docx/agent";
import { createAgentChat, type AgentChat, type AgentChatState } from "./chat";
import { loadHarness } from "./harness";
import { harnessInfo, modelLabel } from "./settings";

interface HeldChat {
  chat: AgentChat;
  /** Which run of this module made it. */
  run: number;
}

interface Kept {
  chats: WeakMap<DocxDocumentStore, HeldChat>;
  /** How many times this module has run on this page. */
  runs: number;
}

/**
 * One conversation per open editor. It belongs to the editor's document store
 * and not to the panel, so closing the panel neither loses what was said nor
 * stops a turn that is still running.
 *
 * The dev server runs this module again whenever it, or anything it imports,
 * is saved. A map made afresh each time would empty the panel on every save,
 * and leave a turn that was running at work on the document with nothing on
 * screen to show it or to stop it. So the map is handed from one run of the
 * module to the next. A page that is not being hot-updated runs the module
 * once, and none of this comes into play.
 */
const kept: Kept = (import.meta.hot?.data.kept as Kept | undefined) ?? {
  chats: new WeakMap(),
  runs: 0,
};
kept.runs += 1;
const thisRun = kept.runs;
if (import.meta.hot) {
  import.meta.hot.data.kept = kept;
}

/** Nothing has been said in it and nothing is running. */
function isUnused(chat: AgentChat): boolean {
  const state = chat.getState();
  return !state.running && !state.reference && !state.images?.length && state.messages.length === 0;
}

export function agentChatFor(store: DocxDocumentStore): AgentChat {
  let held = kept.chats.get(store);
  // A conversation carried over from before a save still runs the code it was
  // made with. While it is in use that is the price of keeping it. Once it is
  // empty, as it is before the first message and after "New conversation",
  // there is nothing to keep, and a new one picks up what was saved.
  if (held && held.run < thisRun && isUnused(held.chat)) {
    held.chat.dispose();
    held = undefined;
  }
  if (!held) {
    held = {
      chat: createAgentChat({
        store,
        loadHarness,
        describe: (config) =>
          `${modelLabel(config.provider, config.model)} with the ${harnessInfo(config.harness).label}`,
      }),
      run: thisRun,
    };
    kept.chats.set(store, held);
  }
  return held.chat;
}

export function useAgentChatState(chat: AgentChat): AgentChatState {
  return React.useSyncExternalStore(chat.subscribe, chat.getState);
}
