import type { AgentTool, AgentToolResult } from "@extend-ai/react-docx/agent";
import {
  AgentHarnessError,
  type AgentConversation,
  type AgentTurnRequest,
  type AgentTurnResult,
} from "../types";
import {
  ToolCallEvents,
  TurnUsage,
  abortError,
  busyError,
  errorText,
  harnessError,
  isRecord,
  kindForStatus,
  runParsedToolCall,
  parseToolInput,
  notRunResult,
  STOPPED_FIRST,
  throwIfAborted,
  unreadableInputResult,
} from "./shared";

export class FrameworkTurn {
  readonly events: ToolCallEvents;
  readonly usage: TurnUsage;
  private pending: Promise<unknown> = Promise.resolve();
  private calls = new Map<string, Promise<AgentToolResult>>();

  constructor(readonly request: AgentTurnRequest) {
    this.events = new ToolCallEvents(request);
    this.usage = new TurnUsage(request);
  }

  execute(
    tool: AgentTool,
    input: unknown,
    id: string = crypto.randomUUID()
  ): Promise<AgentToolResult> {
    const existing = this.calls.get(id);
    if (existing) return existing;
    this.events.start(id, tool.name);
    const result = this.pending.then(() => {
      if (!this.events.textOf(id)) this.events.delta(id, JSON.stringify(input ?? {}));
      if (this.request.signal.aborted) {
        this.events.abandon(id);
        return notRunResult(tool.name, STOPPED_FIRST);
      }
      const raw = this.events.textOf(id);
      const parsed = parseToolInput(tool, raw);
      if (!parsed.ok) {
        this.events.abandon(id);
        return unreadableInputResult(tool.name, raw, parsed.problem);
      }
      return runParsedToolCall(this.request, this.events, id, tool.name, parsed.input);
    });
    this.calls.set(id, result);
    this.pending = result.catch(() => undefined);
    return result;
  }

  async finish() {
    await this.pending;
    this.events.abandonAll();
  }
}

export function frameworkConversation(
  send: (turn: FrameworkTurn) => Promise<AgentTurnResult>,
  reset: () => void
): AgentConversation {
  let running = false;
  return {
    reset,
    async send(request) {
      if (running) throw busyError();
      running = true;
      const turn = new FrameworkTurn(request);
      try {
        throwIfAborted(request.signal);
        return await send(turn);
      } catch (error) {
        if (request.signal.aborted) throw abortError(request.signal);
        if (error instanceof AgentHarnessError) throw error;
        const status =
          isRecord(error) && typeof error.status === "number" ? error.status : undefined;
        const network = error instanceof TypeError || (error instanceof Error && error.cause instanceof TypeError);
        const kind = status ? kindForStatus(status) : network ? "network" : "provider";
        throw harnessError(request.config.provider, kind, errorText(error), { status, cause: error });
      } finally {
        await turn.finish();
        running = false;
      }
    },
  };
}
