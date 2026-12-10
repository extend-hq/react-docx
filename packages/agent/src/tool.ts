/**
 * The harness-neutral tool shape: MCP's tool definition plus the function that
 * runs it. Nothing in this file depends on the document format or on an AI
 * SDK, so the spreadsheet and presentation libraries can use it unchanged.
 */

export interface JsonSchema {
  type?: string | string[];
  description?: string;
  properties?: Record<string, JsonSchema>;
  required?: string[];
  items?: JsonSchema;
  enum?: unknown[];
  const?: unknown;
  anyOf?: JsonSchema[];
  additionalProperties?: boolean;
}

export interface AgentToolAnnotations {
  readOnlyHint?: boolean;
  destructiveHint?: boolean;
  idempotentHint?: boolean;
}

export interface AgentToolCallContext {
  /**
   * Identifies the assistant turn a call belongs to. Edits made under one turn
   * id collapse into a single undo step, however many calls the model split
   * them across.
   */
  turnId?: string;
  /**
   * The id the model's API gave this call: a Messages API `tool_use` block's
   * id, or the AI SDK's `toolCallId`. The tools here do not need it. It is for
   * code that wraps them and has already seen the call, for example while its
   * input was streaming in, and must know which call has now arrived.
   */
  toolCallId?: string;
}

/** MCP's `CallToolResult`: text for the model, plus the same facts as data. */
export interface AgentToolResult {
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
  isError?: boolean;
}

export interface AgentTool {
  name: string;
  title?: string;
  description: string;
  inputSchema: JsonSchema;
  annotations?: AgentToolAnnotations;
  execute(
    input: unknown,
    context?: AgentToolCallContext
  ): Promise<AgentToolResult>;
}

export function textResult(
  text: string,
  structuredContent?: Record<string, unknown>
): AgentToolResult {
  return {
    content: [{ type: "text", text }],
    ...(structuredContent ? { structuredContent } : {}),
  };
}

export function errorResult(
  text: string,
  structuredContent?: Record<string, unknown>
): AgentToolResult {
  return { ...textResult(text, structuredContent), isError: true };
}

/** The answer to MCP's `tools/list`: the definitions, without the functions. */
export function listAgentTools(tools: readonly AgentTool[]): {
  tools: Array<Omit<AgentTool, "execute">>;
} {
  return {
    tools: tools.map(({ execute: _execute, ...definition }) => definition),
  };
}

/**
 * The answer to MCP's `tools/call`. Always resolves: an unknown tool and a tool
 * that throws both come back as an error result the model can read, so a
 * failure here cannot take the caller's loop down with it.
 */
export async function callAgentTool(
  tools: readonly AgentTool[],
  name: string,
  input: unknown,
  context?: AgentToolCallContext
): Promise<AgentToolResult> {
  const tool = tools.find((candidate) => candidate.name === name);
  if (!tool) {
    return errorResult(
      `There is no tool named ${JSON.stringify(name)}. The tools are: ${tools.map((candidate) => candidate.name).join(", ")}.`
    );
  }
  try {
    return await tool.execute(input, context);
  } catch (error) {
    return errorResult(
      `${name} failed: ${error instanceof Error ? error.message : String(error)}`
    );
  }
}
