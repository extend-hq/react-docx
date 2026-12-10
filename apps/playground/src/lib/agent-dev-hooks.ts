import * as React from "react";
import {
  callAgentTool,
  createDocxSession,
  createDocxTools,
  type AgentToolResult,
  type DocxAgentSession,
  type DocxChangeEvent,
  type DocxTools,
} from "@extend-ai/react-docx-agent";
import type { DocxEditorController } from "@extend-ai/react-docx";
// The document store is not part of the published package yet, so it comes
// straight from the viewer's source rather than from "@extend-ai/react-docx".
import { getDocxEditorStore } from "../../../../packages/react-viewer/src/editor";
import type { DocxDocumentStore } from "../../../../packages/react-viewer/src/editor-store";

export interface PlaygroundDocxAgentHooks {
  store: DocxDocumentStore;
  session: DocxAgentSession;
  /** The tools and instructions a model would be given. */
  agent: DocxTools;
  /** Runs one tool call the way a model's call would be run. */
  call(name: string, input: unknown, turnId?: string): Promise<AgentToolResult>;
  /** Every change to the document since the page loaded, oldest first. */
  changes: Array<Pick<DocxChangeEvent, "revision" | "origin" | "label" | "touched">>;
}

declare global {
  interface Window {
    __DOCX_AGENT__?: PlaygroundDocxAgentHooks;
  }
}

/**
 * In development, puts an agent session for the open document on `window`, so
 * the editor can be driven with the same tool calls a model would make:
 *
 *   await __DOCX_AGENT__.call("docx_read", {})
 *   await __DOCX_AGENT__.call("docx_edit", { ops: [...] }, "turn-1")
 */
export function useDocxAgentDevHooks(editor: DocxEditorController): void {
  const store = getDocxEditorStore(editor);

  React.useEffect(() => {
    if (!import.meta.env.DEV || typeof window === "undefined") {
      return;
    }
    const session = createDocxSession(store);
    const agent = createDocxTools(session);
    const changes: PlaygroundDocxAgentHooks["changes"] = [];
    const stopListening = session.subscribe((event) => {
      changes.push({
        revision: event.revision,
        origin: event.origin,
        label: event.label,
        touched: event.touched,
      });
    });
    const hooks: PlaygroundDocxAgentHooks = {
      store,
      session,
      agent,
      changes,
      call: (name, input, turnId) =>
        callAgentTool(agent.tools, name, input, turnId ? { turnId } : undefined),
    };
    window.__DOCX_AGENT__ = hooks;

    return () => {
      stopListening();
      if (window.__DOCX_AGENT__ === hooks) {
        delete window.__DOCX_AGENT__;
      }
    };
  }, [store]);
}
