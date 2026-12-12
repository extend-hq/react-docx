/**
 * What the harnesses have in common and no provider SDK decides: the text of
 * the user message, how a tool call's input is read and checked before the
 * tool runs, the order of the tool events, and how a failure is described.
 */

import { callAgentTool, errorResult } from "@extend-ai/react-docx/agent";
import type {
  AgentTool,
  AgentToolResult,
  JsonSchema,
} from "@extend-ai/react-docx/agent";

import { AgentHarnessError } from "../types";
import type {
  AgentErrorKind,
  AgentModelConfig,
  AgentOpenAIApi,
  AgentProviderId,
  AgentToolCall,
  AgentTurnRequest,
} from "../types";

export const DEFAULT_MAX_STEPS = 24;

/** Sent in place of a key to a server at a custom address that needs none. */
const KEYLESS_PLACEHOLDER = "not-needed";

const PROVIDER_NAMES: Record<AgentProviderId, string> = {
  anthropic: "Anthropic",
  openai: "OpenAI",
  google: "Google",
};

export function providerName(provider: AgentProviderId): string {
  return PROVIDER_NAMES[provider];
}

export function maxStepsOf(request: Pick<AgentTurnRequest, "maxSteps">): number {
  const { maxSteps } = request;
  return typeof maxSteps === "number" && Number.isFinite(maxSteps) && maxSteps >= 1
    ? Math.floor(maxSteps)
    : DEFAULT_MAX_STEPS;
}

/** The user message of a turn: what the user is looking at, then what they typed. */
export function userText(
  request: Pick<AgentTurnRequest, "prompt" | "context">
): string {
  return request.context
    ? `${request.context}\n\n${request.prompt}`
    : request.prompt;
}

/** A tool result as the model reads it. */
export function toolResultText(result: AgentToolResult): string {
  return result.content.map((part) => part.text).join("\n");
}

/**
 * The key to send. A blank key is refused here, with a message the panel can
 * show, instead of being sent off to fail differently in each SDK. A server at
 * a custom address (a local model, a proxy that adds the key itself) may need
 * no key at all, so there a placeholder goes out in its place.
 */
export function apiKeyOf(config: AgentModelConfig): string {
  const key = config.apiKey.trim();
  if (key) {
    return key;
  }
  if (baseURLOf(config)) {
    return KEYLESS_PLACEHOLDER;
  }
  throw new AgentHarnessError(
    "auth",
    `Add your ${providerName(config.provider)} API key first.`
  );
}

/**
 * The custom API address, without a slash at its end, or nothing when the
 * provider's own address is to be used.
 */
export function baseURLOf(config: AgentModelConfig): string | undefined {
  const baseURL = config.baseURL?.trim().replace(/\/+$/, "");
  return baseURL ? baseURL : undefined;
}

/**
 * A custom Anthropic address in the form one of its two clients wants.
 *
 * The panel keeps one address per provider, and the user can change harness
 * without typing it again. But the two clients do not agree on what the
 * address of an Anthropic server is: Anthropic's SDK takes the server's root
 * and adds `/v1/messages` to it, where the AI SDK's provider takes the
 * address with `/v1` already on it and adds `/messages`. So an address is
 * accepted with or without `/v1`, and each harness gets the form its client
 * needs.
 */
export function anthropicBaseURLOf(
  config: AgentModelConfig,
  form: "root" | "with-version"
): string | undefined {
  const baseURL = baseURLOf(config);
  if (baseURL === undefined) {
    return undefined;
  }
  const root = baseURL.replace(/\/v1$/, "").replace(/\/+$/, "");
  return form === "root" ? root : `${root}/v1`;
}

/**
 * Which of OpenAI's two APIs a conversation speaks: the one the settings
 * name, and where they name none, the one the address calls for. OpenAI's own
 * address gets the Responses API, which supports tools alongside reasoning.
 * A custom address gets Chat Completions, which is what
 * compatible servers and gateways implement.
 */
export function openaiApiOf(config: AgentModelConfig): AgentOpenAIApi {
  if (config.openaiApi === "responses" || config.openaiApi === "chat") {
    return config.openaiApi;
  }
  return baseURLOf(config) === undefined ? "responses" : "chat";
}

export function googleThinkingConfig(model: string, low: "low" | "LOW") {
  if (!/^gemini-/.test(model) || /^gemini-(?:1\.|2\.0)/.test(model)) return;
  if (/^gemini-[34][.-]/.test(model) && !model.includes("image")) {
    return { includeThoughts: true, thinkingLevel: low };
  }
  if (/^gemini-2\.5-(?:pro|flash|flash-lite)$/.test(model)) {
    return { includeThoughts: true, thinkingBudget: 512 };
  }
  return { includeThoughts: true };
}

/** One conversation answers one message at a time. */
export function busyError(): AgentHarnessError {
  return new AgentHarnessError(
    "other",
    "This conversation is still answering the last message."
  );
}

// --- Aborting ---

/** What `send` rejects with once its signal has aborted. */
export function abortError(signal: AbortSignal): unknown {
  const reason: unknown = signal.reason;
  if (reason instanceof Error) {
    return reason;
  }
  return new DOMException("The turn was stopped.", "AbortError");
}

export function throwIfAborted(signal: AbortSignal): void {
  if (signal.aborted) {
    throw abortError(signal);
  }
}

// --- Failures ---

export function kindForStatus(status: number): AgentErrorKind {
  if (status === 401 || status === 403) {
    return "auth";
  }
  if (status === 429) {
    return "rate-limit";
  }
  if (status === 408) {
    return "network";
  }
  if (status >= 500) {
    return "provider";
  }
  if (status >= 400) {
    return "bad-request";
  }
  return "other";
}

const MAX_DETAIL_LENGTH = 400;

function shortened(detail: string): string {
  const text = detail.replace(/\s+/g, " ").trim();
  return text.length > MAX_DETAIL_LENGTH
    ? `${text.slice(0, MAX_DETAIL_LENGTH - 1)}…`
    : text;
}

/**
 * A failure in words the panel can show: what went wrong, by kind, then what
 * the provider itself said about it.
 */
export function harnessError(
  provider: AgentProviderId,
  kind: AgentErrorKind,
  detail: string | undefined,
  options: { status?: number; cause?: unknown } = {}
): AgentHarnessError {
  const name = providerName(provider);
  const lead: Record<AgentErrorKind, string> = {
    auth: `${name} did not accept the API key`,
    "rate-limit": `${name} is rate limiting this key`,
    "bad-request": `${name} rejected the request`,
    network: `Could not reach ${name}`,
    provider: `${name} had a problem`,
    other: `The request to ${name} failed`,
  };
  const said = detail ? shortened(detail) : "";
  const error = new AgentHarnessError(
    kind,
    said ? `${lead[kind]}: ${said}` : `${lead[kind]}.`,
    options.status
  );
  if (options.cause !== undefined) {
    error.cause = options.cause;
  }
  return error;
}

/** A reply that stopped arriving before the provider said how it ended. */
export function incompleteReplyError(provider: AgentProviderId): AgentHarnessError {
  return harnessError(
    provider,
    "network",
    "the reply stopped arriving before it was complete"
  );
}

export function errorText(error: unknown): string {
  if (error instanceof Error) {
    return error.message;
  }
  // An error that came off the wire and was passed on as the object it was.
  if (isRecord(error)) {
    if (typeof error.message === "string" && error.message) {
      return error.message;
    }
    try {
      return JSON.stringify(error);
    } catch {
      // Not something JSON can show. `String` below will do.
    }
  }
  return String(error);
}

/**
 * A provider's stream failed while it was being read. `cause` is what the
 * stream threw: an SDK's own error when the provider reported a failure
 * part-way, and otherwise whatever `fetch` throws when a connection dies,
 * which differs from browser to browser and says little.
 */
export class BrokenStreamError extends Error {
  constructor(cause: unknown) {
    super(errorText(cause));
    this.name = "BrokenStreamError";
    this.cause = cause;
  }
}

/**
 * Reads a provider's stream. A failure of the stream itself comes out as a
 * `BrokenStreamError`, which keeps it apart from anything thrown by the code
 * that handles what was read.
 */
export async function* readStream<T>(stream: AsyncIterable<T>): AsyncGenerator<T> {
  const iterator = stream[Symbol.asyncIterator]();
  try {
    for (;;) {
      let next: IteratorResult<T>;
      try {
        next = await iterator.next();
      } catch (error) {
        throw new BrokenStreamError(error);
      }
      if (next.done) {
        return;
      }
      yield next.value;
    }
  } finally {
    // Stopping early closes the connection.
    try {
      await iterator.return?.();
    } catch {
      // The stream is gone already, which is all that was wanted.
    }
  }
}

/** The message of what an error was caused by, where it says more. */
export function causeText(error: Error): string {
  const { cause } = error;
  return cause instanceof Error && cause.message ? cause.message : error.message;
}

// --- Token counts ---

/** Adds up the tokens of a turn's model calls and reports the running total. */
export class TurnUsage {
  private inputTokens = 0;
  private outputTokens = 0;

  constructor(private readonly request: Pick<AgentTurnRequest, "onEvent">) {}

  add(
    inputTokens: number | null | undefined,
    outputTokens: number | null | undefined
  ): void {
    this.inputTokens += countOf(inputTokens);
    this.outputTokens += countOf(outputTokens);
    this.request.onEvent({
      type: "usage",
      inputTokens: this.inputTokens,
      outputTokens: this.outputTokens,
    });
  }
}

function countOf(value: number | null | undefined): number {
  return typeof value === "number" && Number.isFinite(value) && value > 0
    ? value
    : 0;
}

// --- Reasoning ---

/**
 * Reports a model's reasoning where it arrives in parts: the paragraphs of a
 * summary, one block of thinking after another. A part that follows another
 * directly, with nothing else reported in between, is set off from it as a
 * new paragraph, because whoever listens joins the two into one text.
 */
export class ReasoningEvents {
  /** Reasoning was the last thing reported. */
  private running = false;
  private paragraphDue = false;

  constructor(private readonly request: Pick<AgentTurnRequest, "onEvent">) {}

  /** A new part begins. */
  part(): void {
    this.paragraphDue = this.running;
  }

  delta(text: string): void {
    if (!text) {
      return;
    }
    this.request.onEvent({
      type: "reasoning",
      delta: this.paragraphDue ? `\n\n${text}` : text,
    });
    this.running = true;
    this.paragraphDue = false;
  }

  /** Something other than reasoning is being reported: text, or a tool call. */
  interrupted(): void {
    this.running = false;
    this.paragraphDue = false;
  }
}

// --- Tool calls ---

interface OpenToolCall {
  name: string;
  /** The JSON text of the input that has arrived so far. */
  text: string;
  /** `tool-input` has been sent: the tool is running, or about to. */
  hasInput: boolean;
}

/**
 * Reports the tool calls of a turn, and keeps to the order the panel is
 * promised for each: `tool-start`, the input in pieces, then `tool-input` and
 * `tool-result`, or `tool-abandoned` if the call is never going to run.
 * However a harness comes to call it, a call is started once and ended once,
 * and nothing is reported for a call after its end.
 */
export class ToolCallEvents {
  private readonly open = new Map<string, OpenToolCall>();
  private readonly ended = new Set<string>();

  constructor(private readonly request: Pick<AgentTurnRequest, "onEvent">) {}

  /** The model has begun a call. */
  start(id: string, name: string): void {
    if (this.open.has(id) || this.ended.has(id)) {
      return;
    }
    this.open.set(id, { name, text: "", hasInput: false });
    this.request.onEvent({ type: "tool-start", id, name });
  }

  /** The next piece of a call's input has arrived. */
  delta(id: string, delta: string): void {
    const call = this.open.get(id);
    if (!call || call.hasInput || delta === "") {
      return;
    }
    call.text += delta;
    this.request.onEvent({ type: "tool-input-delta", id, delta });
  }

  /** The JSON text of a call's input, as far as it has arrived. */
  textOf(id: string): string {
    return this.open.get(id)?.text ?? "";
  }

  nameOf(id: string): string {
    return this.open.get(id)?.name ?? "";
  }

  /**
   * A call's input is complete and the tool runs next. The pieces sent so far
   * have to add up to the JSON of `input`. Where none were sent, because the
   * provider did not stream the input or the model wrote nothing for a tool
   * that takes no arguments, the JSON goes out here as one piece.
   */
  input(id: string, input: unknown): void {
    const call = this.open.get(id);
    if (!call || call.hasInput) {
      return;
    }
    if (call.text.trim() === "") {
      this.delta(id, JSON.stringify(input ?? {}) ?? "{}");
    }
    call.hasInput = true;
    this.request.onEvent({ type: "tool-input", id, input });
  }

  /** The tool has run. */
  result(id: string, result: AgentToolResult): void {
    const call = this.open.get(id);
    if (!call || !call.hasInput) {
      return;
    }
    this.end(id);
    this.request.onEvent({ type: "tool-result", id, result });
  }

  /** The call is not going to run, or not going to finish. */
  abandon(id: string): void {
    if (!this.open.has(id)) {
      return;
    }
    this.end(id);
    this.request.onEvent({ type: "tool-abandoned", id });
  }

  /** Abandons every call that has not ended, except those in `keep`. */
  abandonAll(keep?: ReadonlySet<string>): void {
    for (const id of [...this.open.keys()]) {
      if (!keep?.has(id)) {
        this.abandon(id);
      }
    }
  }

  private end(id: string): void {
    this.open.delete(id);
    this.ended.add(id);
  }
}

export type ParsedToolInput =
  | { ok: true; input: Record<string, unknown> }
  | { ok: false; problem: string };

/**
 * Reads a tool call's input from the JSON text the model wrote. Strict on
 * purpose: text that is not one whole JSON object, or that does not fit the
 * tool's schema, is refused, never repaired, because a repaired input is a
 * guess at what the model meant and the tool would act on the guess.
 */
export function parseToolInput(
  tool: AgentTool | undefined,
  raw: string
): ParsedToolInput {
  let value: unknown = {};
  if (raw.trim() !== "") {
    try {
      value = JSON.parse(raw);
    } catch (error) {
      return { ok: false, problem: `it is not valid JSON (${errorText(error)})` };
    }
  }
  if (!isRecord(value)) {
    return { ok: false, problem: "it is not a JSON object" };
  }
  // An unknown tool name is answered by `callAgentTool`, which lists the tools.
  const problem = tool ? schemaProblem(tool.inputSchema, value) : undefined;
  return problem ? { ok: false, problem } : { ok: true, input: value };
}

/**
 * What the model is told in place of a result when a tool was not run because
 * its input could not be read: what was wrong, then the text it sent, wrapped
 * the way Anthropic's API hands a model its own unreadable input.
 */
export function unreadableInputResult(
  name: string,
  raw: string,
  problem: string
): AgentToolResult {
  return {
    content: [
      {
        type: "text",
        text: `${name} was not run, because its input could not be used: ${problem}. Send the call again with the input corrected.`,
      },
      { type: "text", text: JSON.stringify({ INVALID_JSON: raw }) },
    ],
    isError: true,
  };
}

/** Why a tool was not run, for the model, when the turn was stopped. */
export const STOPPED_FIRST = "the turn was stopped first";

/** Why a tool was not run, for the model, when its call never became whole. */
export const CUT_OFF = "the reply was cut off before the call was complete";

/** What the model is told in place of a result when a tool was not run. */
export function notRunResult(name: string, why: string): AgentToolResult {
  return errorResult(`${name} was not run: ${why}.`);
}

/** Runs a tool the way every harness has to: with the turn and the call's id. */
export function callTool(
  request: Pick<AgentTurnRequest, "tools" | "turnId">,
  id: string,
  name: string,
  input: unknown
): Promise<AgentToolResult> {
  const call: AgentToolCall = { turnId: request.turnId, toolCallId: id };
  return callAgentTool(request.tools, name, input, call);
}

/**
 * Runs one tool call the model made, from the JSON text of its input that
 * `events` has collected, and reports it. Always resolves with what to send
 * back to the model: for input that cannot be read, or a tool that throws,
 * that is an error result. A call with input that cannot be read is reported
 * as abandoned, since the tool never sees it.
 */
export async function runToolCall(
  request: Pick<AgentTurnRequest, "tools" | "turnId" | "signal">,
  events: ToolCallEvents,
  id: string
): Promise<AgentToolResult> {
  const name = events.nameOf(id);
  const raw = events.textOf(id);
  const tool = request.tools.find((candidate) => candidate.name === name);
  const parsed = parseToolInput(tool, raw);
  if (!parsed.ok) {
    events.abandon(id);
    return unreadableInputResult(name, raw, parsed.problem);
  }
  return runParsedToolCall(request, events, id, name, parsed.input);
}

/**
 * Reports a call's complete input, runs the tool and reports its result.
 *
 * If the turn is stopped before the tool has started, the tool is not run and
 * the call is abandoned. Once the tool has started it is left to finish, and
 * its result is reported even if the turn is stopped meanwhile: what it did
 * to the document has happened, and whoever is listening has to know.
 */
export async function runParsedToolCall(
  request: Pick<AgentTurnRequest, "tools" | "turnId" | "signal">,
  events: ToolCallEvents,
  id: string,
  name: string,
  input: unknown
): Promise<AgentToolResult> {
  events.input(id, input);
  // Listeners run inside `input`, and stopping the turn is one thing they do.
  if (request.signal.aborted) {
    events.abandon(id);
    return notRunResult(name, STOPPED_FIRST);
  }
  const result = await callTool(request, id, name, input);
  events.result(id, result);
  return result;
}

// --- Checking an input against a tool's schema ---

export function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/**
 * The first way `value` fails `schema`, in words, or nothing when it fits.
 *
 * It covers the keywords `JsonSchema` has. Two leniencies, both matching what
 * the document tools accept: `null` for a property that is not required counts
 * as the property being left out, and properties the schema does not name are
 * let through for the tool to judge. What it is here to stop is a tool running
 * on input of the wrong shape: a missing required field, a list where an
 * object belongs.
 */
export function schemaProblem(schema: JsonSchema, value: unknown): string | undefined {
  return problemAt(schema, value, "");
}

function problemAt(schema: JsonSchema, value: unknown, path: string): string | undefined {
  const where = path || "the input";

  if (schema.anyOf && schema.anyOf.length > 0) {
    const problems = schema.anyOf.map((option) => problemAt(option, value, path));
    if (problems.every((problem) => problem !== undefined)) {
      return `${where} fits none of the allowed forms (${problems.join("; ")})`;
    }
  }
  if (schema.const !== undefined && !sameJson(schema.const, value)) {
    return `${where} must be ${JSON.stringify(schema.const)}`;
  }
  if (schema.enum && !schema.enum.some((option) => sameJson(option, value))) {
    return `${where} must be one of ${schema.enum.map((option) => JSON.stringify(option)).join(", ")}`;
  }
  if (schema.type !== undefined) {
    const types = Array.isArray(schema.type) ? schema.type : [schema.type];
    if (!types.some((type) => hasJsonType(type, value))) {
      return `${where} must be ${types.join(" or ")}, not ${jsonTypeOf(value)}`;
    }
  }

  if (isRecord(value)) {
    const required = schema.required ?? [];
    for (const key of required) {
      if (value[key] === undefined) {
        return `${propertyPath(path, key)} is required`;
      }
    }
    for (const [key, propertySchema] of Object.entries(schema.properties ?? {})) {
      const propertyValue = value[key];
      if (propertyValue === undefined) {
        continue;
      }
      if (propertyValue === null && !required.includes(key)) {
        continue;
      }
      const problem = problemAt(propertySchema, propertyValue, propertyPath(path, key));
      if (problem) {
        return problem;
      }
    }
  }

  if (Array.isArray(value) && schema.items) {
    for (let index = 0; index < value.length; index += 1) {
      const problem = problemAt(schema.items, value[index], `${path}[${index}]`);
      if (problem) {
        return problem;
      }
    }
  }

  return undefined;
}

function propertyPath(path: string, key: string): string {
  return path ? `${path}.${key}` : key;
}

function hasJsonType(type: string, value: unknown): boolean {
  switch (type) {
    case "object":
      return isRecord(value);
    case "array":
      return Array.isArray(value);
    case "string":
      return typeof value === "string";
    case "boolean":
      return typeof value === "boolean";
    case "number":
      return typeof value === "number" && Number.isFinite(value);
    case "integer":
      return typeof value === "number" && Number.isInteger(value);
    case "null":
      return value === null;
    default:
      // Not a JSON type this checker knows: leave it to the tool.
      return true;
  }
}

function jsonTypeOf(value: unknown): string {
  if (value === null) {
    return "null";
  }
  if (Array.isArray(value)) {
    return "array";
  }
  return typeof value;
}

function sameJson(left: unknown, right: unknown): boolean {
  if (left === right) {
    return true;
  }
  if (typeof left !== "object" || typeof right !== "object" || !left || !right) {
    return false;
  }
  return JSON.stringify(left) === JSON.stringify(right);
}

// --- OpenAI models ---

/**
 * Whether an OpenAI model id names a reasoning model: the o-series, and GPT-5
 * and later except the GPT-5 chat models. Only these take the reasoning
 * settings of the Responses API. The rule is the one the AI SDK's OpenAI
 * provider applies to an id it does not list, and it agrees with that
 * provider's list on every id that is in it.
 */
export function isOpenAIReasoningModel(model: string): boolean {
  if (/^o\d+(?:-|$)/.test(model)) {
    return true;
  }
  const gpt = /^gpt-(\d+)(\.\d+)?(?:-(.+))?$/.exec(model);
  return (
    gpt !== null &&
    Number(gpt[1]) >= 5 &&
    !(gpt[2] === undefined && (gpt[3]?.startsWith("chat") ?? false))
  );
}

/** Keep tool calls available on models that require reasoning off over Chat Completions. */
export function openaiReasoningEffort({ config, tools }: AgentTurnRequest): "low" | "none" | undefined {
  const model = config.model.replace(/-\d{4}-\d{2}-\d{2}$/, "");
  if (!isOpenAIReasoningModel(model) || /-(?:chat|pro)(?:-|$)|^o1-(?:mini|preview)$/.test(model)) {
    return;
  }
  if (tools.length && openaiApiOf(config) === "chat") {
    if (/^gpt-(?:5\.[456]|6-(?:luna|sol)|6\.1-terra)(?:-|$)/.test(model)) return "none";
    if (/^gpt-(?:[6-9]|\d{2,})/.test(model)) return;
  }
  return "low";
}

/**
 * Whether a rejected request (HTTP 400) was turned down for asking for
 * summaries of the model's reasoning. OpenAI gives those only to
 * organizations it has verified. `said` is what came back: the message, and
 * the name of the parameter at fault where the API gives one.
 */
export function refusesReasoningSummary(
  status: number | undefined,
  said: string
): boolean {
  return status === 400 && /reasoning[._ ]summar/i.test(said);
}

// --- Claude models ---

/**
 * The Claude model families that take adaptive thinking and can return a
 * summary of it. Other ids (older models, ids this list does not know) are
 * sent no thinking setting at all, which every model accepts.
 */
const ADAPTIVE_THINKING_MODELS =
  /^claude-(?:(?:fable|mythos)-5(?:-\d)?|opus-5(?:-5)?|opus-4-[678]|sonnet-5(?:-5)?|sonnet-4-6|haiku-5-5)(?:-\d{8})?$/;

export function takesAdaptiveThinking(model: string): boolean {
  return ADAPTIVE_THINKING_MODELS.test(model);
}

/**
 * The Claude models whose safety refusals Anthropic can retry on another
 * model inside the same request, when the request opts in.
 */
const SERVER_FALLBACK_MODELS = new Set([
  "claude-fable-5-2",
  "claude-fable-5-1",
  "claude-mythos-5-2",
  "claude-mythos-5-1",
  "claude-opus-5-5",
  "claude-opus-5",
  "claude-sonnet-5-5",
]);

export function hasServerFallback(model: string): boolean {
  return SERVER_FALLBACK_MODELS.has(model);
}
