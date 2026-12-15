#!/usr/bin/env node
/**
 * A stand-in for the model providers, so that the agent panel and its
 * harnesses can be tried and tested end to end without an API key. It speaks
 * four wire formats, all streamed as server-sent events, and behind all four
 * sits one small scripted "model" that reads the conversation it is sent and
 * decides what to do next.
 *
 *   POST …/messages                              Anthropic Messages API
 *   POST …/chat/completions                      OpenAI Chat Completions API
 *   POST …/responses                             OpenAI Responses API
 *   POST …/models/<model>:streamGenerateContent  Google Gemini API
 *
 * Requests are told apart by the end of their path, so any prefix works and
 * one address serves every client. The address to give each harness as its
 * base URL, here and for a real server of that kind, and what is then asked:
 *
 *   harness        provider    base URL            the client then requests
 *   anthropic-sdk  anthropic   <url> or <url>/v1   <url>/v1/messages?beta=true
 *   ai-sdk         anthropic   <url> or <url>/v1   <url>/v1/messages
 *   openai-sdk     openai      <url>/v1            <url>/v1/chat/completions, or <url>/v1/responses
 *   ai-sdk         openai      <url>/v1            <url>/v1/chat/completions, or <url>/v1/responses
 *   ai-sdk         google      <url>/v1beta        <url>/v1beta/models/<model>:streamGenerateContent?alt=sse
 *
 * So one address per provider does for both of its harnesses. For Anthropic
 * that is the harnesses' doing: Anthropic's SDK wants the server's root and
 * the AI SDK wants it with /v1, and each harness turns either form into the
 * one its client needs. A slash at the end of an address is ignored.
 *
 * Which of OpenAI's two APIs is asked is the harnesses' `openaiApi` setting.
 * Left out, a custom address such as this server's gets Chat Completions, so
 * to reach /v1/responses here the setting has to say "responses".
 *
 * Run it:  node apps/playground/scripts/mock-llm-server.mjs --port 8787 [--chunk-delay 20] [--host 127.0.0.1]
 * Use it:  import { startMockLlmServer } from "./mock-llm-server.mjs"
 *
 * Every response carries CORS headers that let a page on another origin call
 * it, and preflights are answered. Nothing it is sent is stored except in two
 * lists of the object `startMockLlmServer` returns: `requests`, the bodies of
 * the requests it answered, and `rejections`, what it said to those it turned
 * away. Neither holds a header, so no key.
 *
 * The scripted model. It strips a leading <document_context>…</document_context>
 * block from the last user message and follows the instruction that is left:
 *
 *   replace "A" with "B"            docx_edit replaceText in the first block that has A
 *   insert "T" after "A"            docx_edit insertParagraphs after that block
 *   delete "A"                      docx_edit deleteBlock
 *   heading "A" 2                   docx_edit setParagraphStyle
 *   write 3 paragraphs after "A"    docx_edit insertParagraphs with filler prose;
 *   write 3 paragraphs              without an anchor, at the end of the document
 *   fail                            a docx_edit that the document refuses
 *   garble                          a docx_edit whose input is not valid JSON
 *   misshape                        a docx_edit whose input is not what the tool's schema asks for
 *   X and Y                         one docx_edit call holding both edits
 *   X also Y                        two docx_edit calls in one reply
 *   X then Y                        one docx_edit call per reply, one after the other
 *   long                            about 200 words of text, no tools
 *   cut off                         half a docx_edit call, then the reply ends at the output limit
 *   drop                            half a docx_edit call, then the connection is cut
 *   stop short                      half a docx_edit call, then the response just ends
 *   overload                        half a docx_edit call, then an error event inside the stream
 *   give up                         half a docx_edit call, then the reply ends as failed: over
 *                                   Responses a `response.failed` event, elsewhere as `overload`
 *   refuse                          a few words, then the reply ends as declined by the provider
 *   decline                         the model itself declines: over OpenAI's two APIs in words of
 *                                   its own, in their `refusal` field, elsewhere as `refuse`
 *   anything else                   a sentence that quotes the first block
 *
 * A turn always starts with a sentence and a docx_read call, and the
 * instruction is carried out once the read result has come back. The ones
 * from `long` down are whole replies of their own: each can stand where an
 * edit can in a `then` chain, and the turn ends with it. Otherwise the turn
 * ends with "Done: …", or with why the change could not be made.
 *
 * Other switches:
 *   API key "bad-key"            401 in the provider's error format
 *   API key "rate-limited-key"   429
 *   API key "overloaded-key"     529 (Anthropic) or 503
 *   model "no-such-model"        404
 *   Anthropic: a request that asks for thinking gets a thinking block first,
 *     and the block must come back unchanged in later requests.
 *   OpenAI Chat Completions: a model id containing "reason" also streams
 *     `reasoning_content`, the way some OpenAI-compatible servers do. Tools
 *     sent with one of OpenAI's own model ids that take none over this API
 *     are answered with a 400, as OpenAI answers them (the wording is this
 *     server's): gpt-6.2-astra and the like always, gpt-6-luna and the like
 *     unless `reasoning_effort` is "none".
 *   OpenAI Responses: a model id containing "reason" is a reasoning model.
 *     Its replies open with a reasoning item that carries `encrypted_content`,
 *     which must come back unchanged, in front of the calls it led to. Asked
 *     for a summary (`reasoning.summary`), it streams one, a sentence to a
 *     part. Nothing is stored, whatever `store` says, so an `item_reference`
 *     is answered with a 400.
 *     A model id that also contains "bare" is a reasoning model on a server
 *     that hands out no encrypted reasoning: its reasoning items cannot be
 *     sent back, and its calls are taken without them.
 *     API key "unverified-key": a request for a reasoning summary gets the 400
 *     OpenAI gives an organization it has not verified.
 *     A model id containing "plain" is a model that takes no reasoning
 *     settings: a request that asks it for encrypted reasoning (`include`) or
 *     sets `reasoning` gets a 400 that names the parameter.
 *   Google: a request with `thinkingConfig.includeThoughts` gets a thought
 *     part first. Function calls carry a `thoughtSignature`, which must come back.
 *
 * Like the real APIs, it rejects with a 400 a history in which a tool call
 * has no result.
 */

import http from "node:http";
import { pathToFileURL } from "node:url";

const DEFAULT_CHUNK_DELAY_MS = 20;

const ALLOWED_HEADERS = [
  "*",
  "authorization",
  "content-type",
  "accept",
  "user-agent",
  "x-api-key",
  "anthropic-version",
  "anthropic-beta",
  "anthropic-dangerous-direct-browser-access",
  "openai-organization",
  "openai-project",
  "x-goog-api-key",
  "x-goog-api-client",
  "x-stainless-arch",
  "x-stainless-lang",
  "x-stainless-os",
  "x-stainless-package-version",
  "x-stainless-retry-count",
  "x-stainless-runtime",
  "x-stainless-runtime-version",
  "x-stainless-timeout",
  "x-stainless-helper",
  "x-stainless-helper-method",
];

const EXPOSED_HEADERS = [
  "request-id",
  "x-request-id",
  "retry-after",
  "retry-after-ms",
];

/**
 * Starts the server. `port` 0 picks a free one. `chunkDelayMs` is the pause
 * between two streamed events.
 *
 * Resolves with the address, a `close()` that stops it, and two lists, oldest
 * first. `requests` is what it has answered so far, as `{ api, path, model,
 * system, conversation, body }`. `rejections` is what it has turned away with
 * an error status, as `{ api, path, status, message }`.
 */
export async function startMockLlmServer({
  port = 0,
  host = "127.0.0.1",
  chunkDelayMs = DEFAULT_CHUNK_DELAY_MS,
} = {}) {
  const requests = [];
  const rejections = [];
  const state = { requests, rejections, chunkDelayMs, counter: 0 };

  const server = http.createServer((req, res) => {
    handle(req, res, state).catch((error) => {
      if (!res.headersSent) {
        sendJson(req, res, 500, {
          error: { message: `Mock server error: ${String(error?.message ?? error)}` },
        });
      } else {
        res.destroy();
      }
    });
  });

  await new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(port, host, () => {
      server.off("error", reject);
      resolve(undefined);
    });
  });

  const address = server.address();
  const boundPort = typeof address === "object" && address ? address.port : port;
  const shownHost = host.includes(":") ? `[${host}]` : host;

  return {
    url: `http://${shownHost}:${boundPort}`,
    port: boundPort,
    requests,
    rejections,
    close() {
      return new Promise((resolve) => {
        server.close(() => resolve(undefined));
        server.closeAllConnections?.();
      });
    },
  };
}

// --- HTTP ---

function corsHeaders(req) {
  const asked = String(req.headers["access-control-request-headers"] ?? "")
    .split(",")
    .map((name) => name.trim().toLowerCase())
    .filter(Boolean);
  const headers = {
    "access-control-allow-origin": "*",
    "access-control-allow-methods": "GET, POST, OPTIONS",
    // `*` does not cover Authorization, so the headers the SDKs send are
    // named, and whatever a preflight asks for is echoed back.
    "access-control-allow-headers": [...new Set([...ALLOWED_HEADERS, ...asked])].join(", "),
    "access-control-expose-headers": EXPOSED_HEADERS.join(", "),
    "access-control-max-age": "600",
    vary: "Origin, Access-Control-Request-Headers",
  };
  if (req.headers["access-control-request-private-network"]) {
    headers["access-control-allow-private-network"] = "true";
  }
  return headers;
}

function sendJson(req, res, status, body, extraHeaders = {}) {
  res.writeHead(status, {
    ...corsHeaders(req),
    "content-type": "application/json; charset=utf-8",
    ...extraHeaders,
  });
  res.end(JSON.stringify(body));
}

async function readJsonBody(req) {
  const chunks = [];
  for await (const chunk of req) {
    chunks.push(chunk);
  }
  const text = Buffer.concat(chunks).toString("utf8");
  return text.trim() === "" ? {} : JSON.parse(text);
}

function bearerToken(req) {
  const match = /^Bearer\s+(.+)$/i.exec(String(req.headers.authorization ?? ""));
  return match ? match[1].trim() : undefined;
}

const openaiError = (status, message) => ({
  error: {
    message,
    type: status >= 500 ? "server_error" : status === 429 ? "requests" : "invalid_request_error",
    param: null,
    code: OPENAI_ERROR_CODES[status] ?? null,
  },
});

const APIS = {
  anthropic: {
    keyOf: (req) => req.headers["x-api-key"] ?? bearerToken(req),
    modelOf: (body) => body.model,
    read: readAnthropic,
    check: checkAnthropic,
    stream: streamAnthropic,
    error: (status, message) => ({
      type: "error",
      error: { type: ANTHROPIC_ERROR_TYPES[status] ?? "api_error", message },
    }),
    overloadedStatus: 529,
  },
  openai: {
    keyOf: (req) => bearerToken(req),
    modelOf: (body) => body.model,
    read: readOpenAI,
    check: checkOpenAI,
    stream: streamOpenAI,
    error: openaiError,
    overloadedStatus: 503,
  },
  "openai-responses": {
    keyOf: (req) => bearerToken(req),
    modelOf: (body) => body.model,
    read: readResponses,
    check: checkResponses,
    stream: streamResponses,
    error: openaiError,
    overloadedStatus: 503,
  },
  google: {
    keyOf: (req, url) => req.headers["x-goog-api-key"] ?? url.searchParams.get("key") ?? undefined,
    modelOf: (_body, url) =>
      decodeURIComponent(/\/models\/([^/]+):streamGenerateContent$/.exec(url.pathname)?.[1] ?? ""),
    read: readGoogle,
    check: checkGoogle,
    stream: streamGoogle,
    error: (status, message) => ({
      error: { code: status, message, status: GOOGLE_ERROR_STATUSES[status] ?? "UNKNOWN" },
    }),
    overloadedStatus: 503,
  },
};

const ANTHROPIC_ERROR_TYPES = {
  400: "invalid_request_error",
  401: "authentication_error",
  404: "not_found_error",
  429: "rate_limit_error",
  529: "overloaded_error",
};

const OPENAI_ERROR_CODES = {
  401: "invalid_api_key",
  404: "model_not_found",
  429: "rate_limit_exceeded",
};

const GOOGLE_ERROR_STATUSES = {
  400: "INVALID_ARGUMENT",
  401: "UNAUTHENTICATED",
  404: "NOT_FOUND",
  429: "RESOURCE_EXHAUSTED",
  503: "UNAVAILABLE",
};

function apiFor(pathname) {
  if (pathname.endsWith("/messages")) {
    return "anthropic";
  }
  if (pathname.endsWith("/chat/completions")) {
    return "openai";
  }
  if (pathname.endsWith("/responses")) {
    return "openai-responses";
  }
  if (/\/models\/[^/]+:streamGenerateContent$/.test(pathname)) {
    return "google";
  }
  return undefined;
}

async function handle(req, res, state) {
  const url = new URL(req.url ?? "/", "http://mock.invalid");

  if (req.method === "OPTIONS") {
    res.writeHead(204, corsHeaders(req));
    res.end();
    return;
  }
  if (req.method === "GET" && (url.pathname === "/" || url.pathname === "/health")) {
    sendJson(req, res, 200, {
      name: "mock-llm-server",
      endpoints: [
        "POST /v1/messages",
        "POST /v1/chat/completions",
        "POST /v1/responses",
        "POST /v1beta/models/<model>:streamGenerateContent",
      ],
    });
    return;
  }

  const apiName = req.method === "POST" ? apiFor(url.pathname) : undefined;
  if (!apiName) {
    sendJson(req, res, 404, {
      error: { message: `The mock server has nothing at ${req.method} ${url.pathname}.` },
    });
    return;
  }
  const api = APIS[apiName];
  const requestId = `req_mock_${(state.counter += 1)}`;
  const fail = (status, message, extraHeaders = {}, errorBody = api.error(status, message)) => {
    state.rejections.push({ api: apiName, path: url.pathname, status, message });
    sendJson(req, res, status, errorBody, {
      "request-id": requestId,
      "x-request-id": requestId,
      ...extraHeaders,
    });
  };

  let body;
  try {
    body = await readJsonBody(req);
  } catch {
    fail(400, "The request body is not valid JSON.");
    return;
  }

  // A real API tells a client when to try again. Told nothing, the SDKs wait
  // seconds between their retries; this keeps them prompt.
  const retrySoon = { "retry-after-ms": "1" };
  const key = api.keyOf(req, url);
  if (key === "bad-key") {
    fail(401, "The API key is not valid (the mock server rejects the key \"bad-key\").");
    return;
  }
  if (key === "rate-limited-key") {
    fail(429, "Rate limit reached (the mock server limits the key \"rate-limited-key\").", retrySoon);
    return;
  }
  if (key === "overloaded-key") {
    fail(api.overloadedStatus, "Overloaded (the mock server is always overloaded for the key \"overloaded-key\").", retrySoon);
    return;
  }

  const model = String(api.modelOf(body, url) ?? "");
  if (model === "no-such-model") {
    fail(404, "The model `no-such-model` does not exist.");
    return;
  }
  if (apiName !== "google" && body.stream !== true) {
    fail(400, "The mock server only streams: send `stream: true`.");
    return;
  }
  const refusal = apiName === "openai-responses" ? reasoningRefusal(key, model, body) : undefined;
  if (refusal) {
    fail(400, refusal.message, {}, { error: { type: "invalid_request_error", ...refusal } });
    return;
  }
  const problem = api.check(body);
  if (problem) {
    fail(400, problem);
    return;
  }

  const { system, conversation } = api.read(body);
  state.requests.push({ api: apiName, path: url.pathname, model, system, conversation, body });

  const plan = decide(conversation);
  const out = openEventStream(req, res, requestId, state.chunkDelayMs);
  await api.stream(out, { body, model, plan, id: state.counter });
  out.end();
}

/**
 * What the Responses API turns down about a request's reasoning settings, for
 * the key and the model ids this server keeps for trying that out. The
 * wording is this server's own.
 */
function reasoningRefusal(key, model, body) {
  if (/plain/i.test(model)) {
    if (Array.isArray(body.include) && body.include.includes("reasoning.encrypted_content")) {
      return {
        message: `Encrypted content is not supported with this model (the mock server takes a model id containing "plain" for one that does not reason).`,
        param: "include",
        code: null,
      };
    }
    if (body.reasoning != null) {
      return {
        message: `Unsupported parameter: 'reasoning.summary' is not supported with this model (the mock server takes a model id containing "plain" for one that does not reason).`,
        param: "reasoning.summary",
        code: "unsupported_parameter",
      };
    }
  }
  if (key === "unverified-key" && body.reasoning?.summary != null) {
    return { message: UNVERIFIED_MESSAGE, param: "reasoning.summary", code: "unsupported_value" };
  }
  return undefined;
}

/** The response as a stream of events, each followed by a pause. */
function openEventStream(req, res, requestId, chunkDelayMs) {
  let open = true;
  res.on("close", () => {
    open = false;
  });
  res.writeHead(200, {
    ...corsHeaders(req),
    "content-type": "text/event-stream; charset=utf-8",
    "cache-control": "no-cache",
    connection: "keep-alive",
    "request-id": requestId,
    "x-request-id": requestId,
  });
  res.flushHeaders();

  const pause = () =>
    new Promise((resolve) =>
      chunkDelayMs > 0 ? setTimeout(resolve, chunkDelayMs) : setImmediate(resolve)
    );
  return {
    get open() {
      return open;
    },
    /** Writes one event. `name` is the SSE event name, where the API uses them. */
    async send(data, name) {
      if (!open) {
        return;
      }
      const payload = typeof data === "string" ? data : JSON.stringify(data);
      res.write(`${name ? `event: ${name}\n` : ""}data: ${payload}\n\n`);
      await pause();
    },
    /** Ends the response in the normal way. */
    end() {
      if (open) {
        open = false;
        res.end();
      }
    },
    /** Cuts the connection, as a network failure would. */
    drop() {
      open = false;
      res.destroy();
    },
  };
}

// --- The conversation, whatever the wire format ---
//
// Each API's messages are read into the same plain list:
//   { role: "user", text }
//   { role: "assistant", text, calls: [{ id, name, input }] }
//   { role: "tool", name, text, isError }

function textOfParts(parts) {
  if (typeof parts === "string") {
    return parts;
  }
  return (Array.isArray(parts) ? parts : [])
    .filter((part) => part && typeof part.text === "string" && part.thought !== true)
    .filter((part) => part.type === undefined || part.type === "text")
    .map((part) => part.text)
    .join("\n");
}

function readAnthropic(body) {
  const names = new Map();
  const conversation = [];
  for (const message of body.messages ?? []) {
    const blocks =
      typeof message.content === "string"
        ? [{ type: "text", text: message.content }]
        : (message.content ?? []);
    if (message.role === "assistant") {
      const calls = blocks
        .filter((block) => block.type === "tool_use")
        .map((block) => ({ id: block.id, name: block.name, input: block.input }));
      calls.forEach((call) => names.set(call.id, call.name));
      conversation.push({ role: "assistant", text: textOfParts(blocks), calls });
      continue;
    }
    for (const block of blocks) {
      if (block.type === "tool_result") {
        conversation.push({
          role: "tool",
          name: names.get(block.tool_use_id) ?? "",
          text: textOfParts(block.content ?? ""),
          isError: block.is_error === true,
        });
      }
    }
    const text = textOfParts(blocks);
    if (text) {
      conversation.push({ role: "user", text });
    }
  }
  return { system: textOfParts(body.system ?? ""), conversation };
}

function checkAnthropic(body) {
  const messages = body.messages;
  if (!Array.isArray(messages) || messages.length === 0) {
    return "messages: at least one message is required";
  }
  if (messages[0].role !== "user") {
    return "messages: first message must use the \"user\" role";
  }
  if (typeof body.max_tokens !== "number") {
    return "max_tokens: Field required";
  }
  const blocksOf = (message) => (Array.isArray(message?.content) ? message.content : []);
  const isUserText = (message) =>
    message.role === "user" &&
    (typeof message.content === "string" || blocksOf(message).some((block) => block.type === "text"));
  const lastUserText = messages.findLastIndex(isUserText);
  const thinks = body.thinking != null && body.thinking.type !== "disabled";

  for (let index = 0; index < messages.length; index += 1) {
    const message = messages[index];
    const blocks = blocksOf(message);
    if (message.role === "assistant") {
      for (const [at, block] of blocks.entries()) {
        if (block.type === "thinking" && block.signature !== signatureFor(block.thinking)) {
          return `messages.${index}.content.${at}: Invalid \`signature\` in \`thinking\` block`;
        }
        if (block.type === "tool_use" && (typeof block.input !== "object" || block.input === null || Array.isArray(block.input))) {
          return `messages.${index}.content.${at}.tool_use.input: Input should be a valid dictionary`;
        }
      }
      const asked = blocks.filter((block) => block.type === "tool_use").map((block) => block.id);
      if (asked.length > 0) {
        const answered = new Set(
          messages[index + 1]?.role === "user"
            ? blocksOf(messages[index + 1])
                .filter((block) => block.type === "tool_result")
                .map((block) => block.tool_use_id)
            : []
        );
        const missing = asked.filter((id) => !answered.has(id));
        if (missing.length > 0) {
          return `messages.${index}: \`tool_use\` ids were found without \`tool_result\` blocks immediately after: ${missing.join(", ")}. Each \`tool_use\` block must have a corresponding \`tool_result\` block in the next message.`;
        }
        // This model thinks before every reply, so a reply of the turn in
        // progress that comes back without its thinking block has lost it.
        if (thinks && index > lastUserText && !blocks.some((block) => block.type === "thinking" || block.type === "redacted_thinking")) {
          return `messages.${index}.content.0.type: Expected \`thinking\` or \`redacted_thinking\`, but found \`${blocks[0]?.type}\`. When \`thinking\` is enabled, an \`assistant\` message in the current tool loop must start with its thinking block.`;
        }
      }
    } else {
      const asked = new Set(
        messages[index - 1]?.role === "assistant"
          ? blocksOf(messages[index - 1])
              .filter((block) => block.type === "tool_use")
              .map((block) => block.id)
          : []
      );
      const stray = blocks.filter((block) => block.type === "tool_result" && !asked.has(block.tool_use_id));
      if (stray.length > 0) {
        return `messages.${index}: unexpected \`tool_use_id\` found in \`tool_result\` blocks: ${stray.map((block) => block.tool_use_id).join(", ")}. Each \`tool_result\` block must have a corresponding \`tool_use\` block in the previous message.`;
      }
    }
  }
  return undefined;
}

function readOpenAI(body) {
  const names = new Map();
  const conversation = [];
  const system = [];
  for (const message of body.messages ?? []) {
    if (message.role === "system" || message.role === "developer") {
      system.push(textOfParts(message.content ?? ""));
    } else if (message.role === "user") {
      conversation.push({ role: "user", text: textOfParts(message.content ?? "") });
    } else if (message.role === "assistant") {
      const calls = (message.tool_calls ?? []).map((call) => ({
        id: call.id,
        name: call.function?.name ?? "",
        input: parseJsonOr(call.function?.arguments, {}),
      }));
      calls.forEach((call) => names.set(call.id, call.name));
      conversation.push({ role: "assistant", text: textOfParts(message.content ?? ""), calls });
    } else if (message.role === "tool") {
      conversation.push({
        role: "tool",
        name: names.get(message.tool_call_id) ?? "",
        ...toolTextOf(textOfParts(message.content ?? "")),
      });
    }
  }
  return { system: system.join("\n"), conversation };
}

/**
 * A tool result as OpenAI's APIs carry it. They have no field for "the tool
 * failed", so clients say it in the text: with an "Error: " prefix, or as
 * JSON with one `error` key.
 */
function toolTextOf(text) {
  if (text.startsWith("Error: ")) {
    return { text: text.slice("Error: ".length), isError: true };
  }
  const wrapped = parseJsonOr(text, undefined);
  if (wrapped && typeof wrapped === "object" && typeof wrapped.error === "string" && Object.keys(wrapped).length === 1) {
    return { text: wrapped.error, isError: true };
  }
  return { text, isError: false };
}

/**
 * OpenAI's own models that take no function tools over Chat Completions, and
 * those that take them only with their reasoning switched off. The ids are
 * the ones the AI SDK's OpenAI provider lists that way.
 */
const CHAT_TAKES_NO_TOOLS = new Set(["gpt-6.2-astra", "gpt-6.2-sol", "gpt-6-astra", "gpt-6.1-sol"]);
const CHAT_TOOLS_NEED_NO_REASONING = new Set([
  "gpt-6.1-terra",
  "gpt-6-luna",
  "gpt-6-sol",
  "gpt-5.6",
  "gpt-5.6-luna",
  "gpt-5.6-sol",
  "gpt-5.6-terra",
  "gpt-5.5",
  "gpt-5.4",
  "gpt-5.4-mini",
  "gpt-5.4-nano",
]);

function checkOpenAI(body) {
  const messages = body.messages;
  if (!Array.isArray(messages) || messages.length === 0) {
    return "Invalid type for 'messages': expected a non-empty array of objects.";
  }
  const model = String(body.model ?? "");
  if (Array.isArray(body.tools) && body.tools.length > 0) {
    if (CHAT_TAKES_NO_TOOLS.has(model)) {
      return `Function tools are not supported with ${model} in the Chat Completions API. Use the Responses API instead.`;
    }
    if (CHAT_TOOLS_NEED_NO_REASONING.has(model) && body.reasoning_effort !== "none") {
      return `Function tools are supported with ${model} in the Chat Completions API only when 'reasoning_effort' is "none". Use the Responses API instead.`;
    }
  }
  for (let index = 0; index < messages.length; index += 1) {
    const message = messages[index];
    if (message.role === "assistant" && Array.isArray(message.tool_calls) && message.tool_calls.length > 0) {
      const answered = new Set();
      for (let next = index + 1; messages[next]?.role === "tool"; next += 1) {
        answered.add(messages[next].tool_call_id);
      }
      const missing = message.tool_calls.map((call) => call.id).filter((id) => !answered.has(id));
      if (missing.length > 0) {
        return `An assistant message with 'tool_calls' must be followed by tool messages responding to each 'tool_call_id'. The following tool_call_ids did not have response messages: ${missing.join(", ")}`;
      }
    }
    if (message.role === "tool") {
      let asker = index - 1;
      while (messages[asker]?.role === "tool") {
        asker -= 1;
      }
      const asked = (messages[asker]?.role === "assistant" ? (messages[asker].tool_calls ?? []) : []).map((call) => call.id);
      if (!asked.includes(message.tool_call_id)) {
        return `Invalid parameter: messages with role 'tool' must be a response to a preceeding message with 'tool_calls'.`;
      }
    }
  }
  return undefined;
}

// The Responses API takes a list of items in place of messages: a message is
// one item, and so is each function call, each call's output and each piece
// of reasoning.

function responsesItems(body) {
  if (typeof body.input === "string") {
    return [{ type: "message", role: "user", content: body.input }];
  }
  return Array.isArray(body.input) ? body.input : [];
}

/** An input item's type. A message may come without one, as a role and content. */
function itemKind(item) {
  return item?.type ?? (typeof item?.role === "string" ? "message" : undefined);
}

function textOfItemContent(content) {
  if (typeof content === "string") {
    return content;
  }
  return (Array.isArray(content) ? content : [])
    .filter((part) => part && typeof part.text === "string")
    .filter((part) => part.type === "input_text" || part.type === "output_text" || part.type === "text")
    .map((part) => part.text)
    .join("\n");
}

function readResponses(body) {
  const names = new Map();
  const conversation = [];
  const system = [];
  if (typeof body.instructions === "string" && body.instructions) {
    system.push(body.instructions);
  }
  // A reply comes back as several items in a row: its reasoning, its text,
  // its calls. Here they are one assistant message.
  let reply;
  const replyNow = () => {
    if (!reply) {
      reply = { role: "assistant", text: "", calls: [] };
      conversation.push(reply);
    }
    return reply;
  };
  for (const item of responsesItems(body)) {
    const kind = itemKind(item);
    if (kind === "message") {
      const text = textOfItemContent(item.content ?? "");
      if (item.role === "system" || item.role === "developer") {
        system.push(text);
      } else if (item.role === "assistant") {
        const current = replyNow();
        current.text = current.text ? `${current.text}\n${text}` : text;
      } else {
        reply = undefined;
        conversation.push({ role: "user", text });
      }
    } else if (kind === "reasoning") {
      replyNow();
    } else if (kind === "function_call") {
      names.set(item.call_id, item.name ?? "");
      replyNow().calls.push({
        id: item.call_id,
        name: item.name ?? "",
        input: parseJsonOr(item.arguments, {}),
      });
    } else if (kind === "function_call_output") {
      reply = undefined;
      conversation.push({
        role: "tool",
        name: names.get(item.call_id) ?? "",
        ...toolTextOf(textOfItemContent(item.output ?? "")),
      });
    }
  }
  return { system: system.join("\n"), conversation };
}

function checkResponses(body) {
  const items = responsesItems(body);
  if (items.length === 0) {
    return "Missing required parameter: 'input'.";
  }
  for (const [index, tool] of (Array.isArray(body.tools) ? body.tools : []).entries()) {
    // Function tools are written flat here, not under a `function` key.
    if (tool?.type === "function" && typeof tool.name !== "string") {
      return `Missing required parameter: 'tools[${index}].name'.`;
    }
  }
  // Whether the model's reasoning has to come back with its calls. It cannot
  // where the server hands none out.
  const model = String(body.model ?? "");
  const reasons = /reason/i.test(model) && !/bare/i.test(model);
  const lastUser = items.findLastIndex((item) => itemKind(item) === "message" && item.role === "user");
  const asked = new Set();
  const answered = new Set();
  // Whether the reply being read has come with its reasoning.
  let reasoned = false;
  for (const [index, item] of items.entries()) {
    const kind = itemKind(item);
    if (kind === "item_reference") {
      return `Item with id '${item.id}' not found. Items are not persisted when \`store\` is set to false. Try again with \`store\` set to true, or remove this item from your input.`;
    }
    if (kind === "reasoning") {
      const given = item.encrypted_content;
      if (typeof given !== "string" || given === "") {
        // All there is of it is an id, and nothing is kept here under ids.
        return `Item with id '${item.id}' not found. Items are not persisted when \`store\` is set to false. Try again with \`store\` set to true, or remove this item from your input.`;
      }
      const whole =
        typeof item.id === "string" ? given === encryptedFor(item.id) : given.startsWith(ENCRYPTED_PREFIX);
      if (!whole) {
        return `Invalid 'input[${index}].encrypted_content': the reasoning item could not be verified. A reasoning item has to come back as it was returned.`;
      }
      reasoned = true;
    } else if (kind === "function_call") {
      // This model reasons before every reply, so a call of the turn in
      // progress that comes back without a reasoning item has lost it.
      if (reasons && index > lastUser && !reasoned) {
        return `Item '${item.id ?? item.call_id}' of type 'function_call' was provided without its required 'reasoning' item.`;
      }
      asked.add(item.call_id);
    } else if (kind === "function_call_output") {
      if (!asked.has(item.call_id)) {
        return `No tool call found for function call output with call_id ${item.call_id}.`;
      }
      answered.add(item.call_id);
      reasoned = false;
    } else if (kind === "message" && item.role === "user") {
      reasoned = false;
    }
  }
  const missing = [...asked].filter((id) => !answered.has(id));
  if (missing.length > 0) {
    return `No tool output found for function call ${missing[0]}.`;
  }
  return undefined;
}

function readGoogle(body) {
  const conversation = [];
  for (const content of body.contents ?? []) {
    const parts = content.parts ?? [];
    if (content.role === "model") {
      const calls = parts
        .filter((part) => part.functionCall)
        .map((part) => ({ id: part.functionCall.id, name: part.functionCall.name, input: part.functionCall.args ?? {} }));
      conversation.push({ role: "assistant", text: textOfParts(parts), calls });
      continue;
    }
    for (const part of parts) {
      if (part.functionResponse) {
        const response = part.functionResponse.response ?? {};
        const isError = typeof response.error === "string";
        const text = isError
          ? response.error
          : typeof response.content === "string"
            ? response.content
            : JSON.stringify(response);
        conversation.push({ role: "tool", name: part.functionResponse.name ?? "", text, isError });
      }
    }
    const text = textOfParts(parts);
    if (text) {
      conversation.push({ role: "user", text });
    }
  }
  const instruction = body.systemInstruction ?? body.system_instruction;
  return { system: textOfParts(instruction?.parts ?? ""), conversation };
}

function checkGoogle(body) {
  const contents = body.contents;
  if (!Array.isArray(contents) || contents.length === 0) {
    return "* GenerateContentRequest.contents: contents is not specified";
  }
  const partsOf = (content) => (Array.isArray(content?.parts) ? content.parts : []);
  const lastUserText = contents.findLastIndex(
    (content) => content.role !== "model" && partsOf(content).some((part) => typeof part.text === "string")
  );
  for (let index = 0; index < contents.length; index += 1) {
    if (contents[index].role !== "model") {
      continue;
    }
    const calls = partsOf(contents[index]).filter((part) => part.functionCall);
    if (calls.length === 0) {
      continue;
    }
    const responses = contents[index + 1]?.role === "model" ? [] : partsOf(contents[index + 1]).filter((part) => part.functionResponse);
    if (responses.length !== calls.length) {
      return "Please ensure that the number of function response parts is equal to the number of function call parts of the function call turn.";
    }
    if (index > lastUserText) {
      const unsigned = calls.find((part) => part.thoughtSignature !== signatureFor(part.functionCall.name));
      if (unsigned) {
        return `Function call is missing a thought_signature in functionCall parts. This is required for tools to work correctly, and missing thought_signature may lead to degraded model performance. Function call \`${unsigned.functionCall.name}\`, position ${index + 1}.`;
      }
    }
  }
  return undefined;
}

function parseJsonOr(text, fallback) {
  if (typeof text !== "string") {
    return fallback;
  }
  try {
    return JSON.parse(text);
  } catch {
    return fallback;
  }
}

/** Stands in for the opaque signature a provider puts on its reasoning. */
function signatureFor(text) {
  let hash = 5381;
  for (const character of String(text)) {
    hash = (hash * 33 + character.codePointAt(0)) >>> 0;
  }
  return `mock-signature-${hash.toString(16)}`;
}

const ENCRYPTED_PREFIX = "mock-encrypted-";

/** Stands in for the encrypted reasoning the Responses API puts in a reasoning item. */
function encryptedFor(itemId) {
  return `${ENCRYPTED_PREFIX}${signatureFor(itemId).slice("mock-signature-".length)}`;
}

// --- The scripted model ---

const CONTEXT_BLOCK = /^\s*<document_context>[\s\S]*?<\/document_context>\s*/;

/**
 * What to reply to a conversation:
 *   { thinking, text, calls: [{ name, input }], end }
 * `end` is how a reply that does not finish normally stops. Half-way through
 * its tool call: "length", "drop", "short", "error" or "failed". After its
 * text: "refusal", with `own` set when the text is the model's own refusal.
 */
function decide(conversation) {
  const lastUser = conversation.findLastIndex((message) => message.role === "user");
  const instruction = (conversation[lastUser]?.text ?? "").replace(CONTEXT_BLOCK, "").trim();
  const since = conversation.slice(lastUser + 1);
  const results = since.filter((message) => message.role === "tool");

  const read = /^read (reference|comments)$/i.exec(instruction);
  if (read) {
    if (!results.length) return { text: "", calls: [{ name: "docx_read", input: { [read[1].toLowerCase()]: true } }] };
    return { text: results.at(-1).text, calls: [] };
  }

  const find = /^find "([^"]+)"$/i.exec(instruction);
  if (find) {
    if (!results.length) return { text: "", calls: [{ name: "docx_find", input: { query: find[1] } }] };
    return { text: results.at(-1).text, calls: [] };
  }

  const pageEdit = /^insert (text|paragraph) "([^"]+)" at (top|end) of page (\d+)$/i.exec(instruction);
  if (pageEdit) {
    const [, kind, text, edge, number] = pageEdit;
    const page = Number(number);
    if (!results.length) return { thinking: "Checking the requested page.", text: "", calls: [{ name: "docx_read", input: { page } }] };
    if (results.at(-1).isError) return { text: results.at(-1).text, calls: [] };
    if (results.length === 1) return { thinking: "The page boundary is available.", text: "", calls: [{ name: "docx_insert_at_page",
      input: { page, edge, ...(kind === "text" ? { text } : { paragraphs: [{ text }] }) } }] };
    return { thinking: "The edit is complete.", text: "Page edit complete.", calls: [] };
  }

  if (results.length === 0) {
    return {
      thinking: "The user wants something done with the document. I need its blocks and their ids before anything else.",
      text: "Let me read the document first.",
      calls: [{ name: "docx_read", input: {} }],
    };
  }

  const blocks = blocksFrom(results);
  const steps = parseInstruction(instruction);
  if (!steps) {
    return {
      thinking: "This is not one of the instructions I know how to follow.",
      text: `I only follow a few scripted instructions, and that is not one of them. The document begins with "${blocks[0]?.text ?? ""}".`,
      calls: [],
    };
  }

  const editReplies = since.filter(
    (message) => message.role === "assistant" && message.calls.some((call) => call.name === "docx_edit")
  ).length;
  if (editReplies >= steps.length) {
    const failed = results.findLast((result) => result.name === "docx_edit" && result.isError);
    const proposed = results.some((result) => result.name === "docx_edit" && result.text.startsWith("Proposed "));
    return {
      thinking: "Every step has been tried. Time to report.",
      text: failed
        ? `The change could not be made: ${failed.text.split("\n")[0]}`
        : proposed
          ? "The proposed edits are ready for review."
          : `Done: ${steps.flatMap((step) => describeStep(step)).join("; ")}.`,
      calls: [],
    };
  }

  const step = steps[editReplies];
  if (step.kind === "long") {
    return {
      thinking: "No edit is wanted, only a long answer.",
      text: [0, 1, 2, 3].map((index) => fillerParagraph(index)).join("\n\n"),
      calls: [],
    };
  }
  if (step.kind === "refuse") {
    return {
      thinking: "",
      text: step.own ? "I can't help with that." : "I started on an answer, and then",
      calls: [],
      end: "refusal",
      // The refusal is the model's own, for the formats that tell the two apart.
      own: step.own === true,
    };
  }
  if (step.kind === "broken") {
    const last = blocks.at(-1);
    return {
      thinking: "I will write three new paragraphs at the end.",
      text: "Writing that now.",
      calls: [
        {
          name: "docx_edit",
          input: {
            ops: [
              {
                op: "insertParagraphs",
                ...(last ? { after: last.id } : {}),
                paragraphs: [0, 1, 2].map((index) => ({ text: fillerParagraph(index) })),
              },
            ],
          },
        },
      ],
      end: step.end,
    };
  }

  const calls = [];
  for (const edits of step.calls) {
    if (edits.some((edit) => edit.kind === "garble" || edit.kind === "misshape")) {
      // A call no tool can be run on. Where the wire format takes any text
      // for the input, `garble` sends text that is not JSON.
      calls.push({
        name: "docx_edit",
        input: { ops: "all of them" },
        ...(edits.some((edit) => edit.kind === "garble")
          ? { raw: `{"ops":[{"op":"replaceText","block":"${blocks[0]?.id ?? "none"}","find":"one" "replace":]}` }
          : {}),
      });
      continue;
    }
    const ops = [];
    for (const edit of edits) {
      const op = opFor(edit, blocks);
      if (typeof op === "string") {
        return {
          thinking: "The text I was asked about is not in what I read.",
          text: `I could not find "${op}" in the document.`,
          calls: [],
        };
      }
      ops.push(op);
    }
    calls.push({ name: "docx_edit", input: { ops } });
  }
  const single = calls.length === 1 && calls[0].input.ops.length === 1;
  return {
    thinking: "I have the block ids. Next is the edit itself.",
    text: single ? "Making that change now." : "Making those changes now.",
    calls,
  };
}

/**
 * The blocks of the document as the tool results so far show them: the
 * `[id tags] text` lines of the read, then what each edit result says it
 * changed, added or deleted.
 */
function blocksFrom(results) {
  const blocks = [];
  for (const result of results) {
    if (result.isError) {
      continue;
    }
    if (result.name === "docx_read") {
      blocks.length = 0;
    }
    let addAfter;
    for (const line of result.text.split("\n")) {
      const added = /^Added (?:after (\S+)|at the start of the document):$/.exec(line);
      if (added) {
        addAfter = added[1] ? blocks.findIndex((block) => block.id === added[1]) : -1;
        continue;
      }
      const deleted = /^Deleted (\S+)\.$/.exec(line);
      if (deleted) {
        const at = blocks.findIndex((block) => block.id === deleted[1]);
        if (at >= 0) {
          blocks.splice(at, 1);
        }
        continue;
      }
      const shown = /^(?:\s*r\d+c\d+ )?\[([^\s\]]+)(?: [^\]]*)?\](?: (.*))?$/.exec(line);
      if (!shown) {
        continue;
      }
      const block = { id: shown[1], text: shown[2] ?? "" };
      const at = blocks.findIndex((existing) => existing.id === block.id);
      if (at >= 0) {
        blocks[at] = block;
      } else if (addAfter !== undefined) {
        addAfter += 1;
        blocks.splice(addAfter, 0, block);
      } else {
        blocks.push(block);
      }
    }
  }
  return blocks;
}

/** Splits at a joining word, leaving alone any that sits inside quotes. */
function splitOutsideQuotes(text, word) {
  const parts = [];
  const joiner = ` ${word} `;
  let quoted = false;
  let start = 0;
  for (let index = 0; index < text.length; index += 1) {
    if (text[index] === '"') {
      quoted = !quoted;
    } else if (!quoted && text.slice(index, index + joiner.length).toLowerCase() === joiner) {
      parts.push(text.slice(start, index));
      start = index + joiner.length;
      index = start - 1;
    }
  }
  parts.push(text.slice(start));
  return parts.map((part) => part.trim());
}

/**
 * The instruction as the replies it takes, in order: each either a list of
 * docx_edit calls (each a list of edits), or one of the special replies.
 * Nothing when any part of it is not an instruction the script knows.
 */
function parseInstruction(instruction) {
  const text = instruction
    .replace(/"[^"]*"|[“”]/g, token => token.length === 1 ? '"' : token)
    .replace(/[.!]\s*$/, "")
    .trim();
  const steps = [];
  for (const part of splitOutsideQuotes(text, "then")) {
    if (/^long$/i.test(part)) {
      steps.push({ kind: "long" });
    } else if (/^cut\s+off$/i.test(part)) {
      steps.push({ kind: "broken", end: "length" });
    } else if (/^drop$/i.test(part)) {
      steps.push({ kind: "broken", end: "drop" });
    } else if (/^stop\s+short$/i.test(part)) {
      steps.push({ kind: "broken", end: "short" });
    } else if (/^overload$/i.test(part)) {
      steps.push({ kind: "broken", end: "error" });
    } else if (/^give\s+up$/i.test(part)) {
      steps.push({ kind: "broken", end: "failed" });
    } else if (/^refuse$/i.test(part)) {
      steps.push({ kind: "refuse" });
    } else if (/^decline$/i.test(part)) {
      steps.push({ kind: "refuse", own: true });
    } else {
      const calls = splitOutsideQuotes(part, "also").map((call) =>
        splitOutsideQuotes(call, "and").map(parseEdit)
      );
      if (calls.some((edits) => edits.some((edit) => !edit))) {
        return undefined;
      }
      steps.push({ kind: "edits", calls });
    }
  }
  return steps;
}

function parseEdit(text) {
  let match;
  if ((match = /^image "([^"]+)" at "([^"]+)"$/i.exec(text)))
    return { kind: "image", assetId: match[1], anchor: match[2] };
  if ((match = /^comment "([^"]+)" on "([^"]+)"$/i.exec(text)))
    return { kind: "comment", text: match[1], anchor: match[2] };
  if ((match = /^bold\s+"([^"]+)"$/i.exec(text))) return { kind: "bold", anchor: match[1] };
  if ((match = /^clear highlights in\s+"([^"]+)"$/i.exec(text))) return { kind: "clearHighlights", anchor: match[1] };
  if ((match = /^table\s+after\s+"([^"]+)"$/i.exec(text))) return { kind: "table", anchor: match[1] };
  if ((match = /^replace\s+"([^"]*)"\s+with\s+"([^"]*)"$/i.exec(text))) {
    return { kind: "replace", find: match[1], replace: match[2] };
  }
  if ((match = /^insert\s+"([^"]*)"\s+after\s+"([^"]*)"$/i.exec(text))) {
    return { kind: "insert", text: match[1], anchor: match[2] };
  }
  if ((match = /^delete\s+"([^"]*)"$/i.exec(text))) {
    return { kind: "delete", anchor: match[1] };
  }
  if ((match = /^heading\s+"([^"]*)"\s+(\d)$/i.exec(text))) {
    return { kind: "heading", anchor: match[1], level: Number(match[2]) };
  }
  if ((match = /^write\s+(\d+)\s+paragraphs?(?:\s+after\s+"([^"]*)")?$/i.exec(text))) {
    return { kind: "write", count: Math.min(Math.max(Number(match[1]), 1), 20), anchor: match[2] };
  }
  if (/^fail$/i.test(text)) {
    return { kind: "fail" };
  }
  if (/^garble$/i.test(text)) {
    return { kind: "garble" };
  }
  if (/^misshape$/i.test(text)) {
    return { kind: "misshape" };
  }
  return undefined;
}

/**
 * The docx_edit op for one edit, or, when the text it names is not in the
 * document, that text. Keys go in the order a model is asked to write them:
 * the op, then where it applies, then the rest, so that the place is known
 * before the text starts to arrive.
 */
function opFor(edit, blocks) {
  const blockWith = (text) => blocks.find((block) => block.text.includes(text));
  if (edit.kind === "fail") {
    return {
      op: "replaceText",
      block: blocks[0]?.id ?? "none",
      find: "text that is not in the document",
      replace: "anything",
    };
  }
  if (edit.kind === "write" && edit.anchor === undefined) {
    return { op: "insertParagraphs", paragraphs: fillerParagraphs(edit.count) };
  }
  const wanted = edit.kind === "replace" ? edit.find : edit.anchor;
  const block = blockWith(wanted);
  if (!block) {
    return wanted;
  }
  switch (edit.kind) {
    case "image":
      return { op: "insertImage", block: block.id, image: { assetId: edit.assetId } };
    case "comment":
      return { op: "addComment", block: block.id, find: edit.anchor, text: edit.text };
    case "bold":
      return { op: "formatText", block: block.id, find: edit.anchor, style: { bold: true } };
    case "clearHighlights":
      return { op: "formatText", block: block.id, style: { highlight: "none" } };
    case "table":
      return { op: "insertTable", after: block.id, rows: [["A", "B"], ["C", "D"]] };
    case "replace":
      return { op: "replaceText", block: block.id, find: edit.find, replace: edit.replace };
    case "insert":
      return { op: "insertParagraphs", after: block.id, paragraphs: [{ text: edit.text }] };
    case "delete":
      return { op: "deleteBlock", block: block.id };
    case "heading":
      return { op: "setParagraphStyle", block: block.id, heading: edit.level };
    default:
      return { op: "insertParagraphs", after: block.id, paragraphs: fillerParagraphs(edit.count) };
  }
}

function describeStep(step) {
  if (step.kind !== "edits") {
    return [];
  }
  return step.calls.flat().map((edit) => {
    switch (edit.kind) {
      case "image":
        return `inserted an image at "${edit.anchor}"`;
      case "comment":
        return `commented on "${edit.anchor}"`;
      case "bold":
        return `made "${edit.anchor}" bold`;
      case "clearHighlights":
        return `cleared highlights in "${edit.anchor}"`;
      case "table":
        return `inserted a table after "${edit.anchor}"`;
      case "replace":
        return `replaced "${edit.find}" with "${edit.replace}"`;
      case "insert":
        return `inserted "${edit.text}" after "${edit.anchor}"`;
      case "delete":
        return `deleted "${edit.anchor}"`;
      case "heading":
        return `made "${edit.anchor}" a level ${edit.level} heading`;
      case "write":
        return `wrote ${edit.count} paragraph${edit.count === 1 ? "" : "s"} ${edit.anchor === undefined ? "at the end" : `after "${edit.anchor}"`}`;
      default:
        return "tried an edit that cannot be made";
    }
  });
}

const FILLER_SENTENCES = [
  "The morning light came slowly over the hills and settled on the quiet town.",
  "Nobody in the office could remember who had first suggested the plan.",
  "A small boat drifted past the pier while the gulls argued overhead.",
  "She wrote the numbers down twice, because the first column never added up.",
  "The old road follows the river for miles before it turns toward the coast.",
  "By noon the market was full, and every stall had something worth a look.",
  "He kept the letter in a drawer and read it again each winter.",
  "Rain was expected by evening, so the meeting moved indoors without complaint.",
  "The report ran to forty pages, though the summary fit on one.",
  "Across the square, a clock that had been wrong for years struck three.",
  "They agreed on the price quickly and spent the rest of the hour on details.",
  "The garden behind the house had been left alone since the spring.",
  "Every shelf in the workshop held a tool that someone had made by hand.",
  "The train was late again, which surprised no one on the platform.",
  "A second draft arrived on Friday with most of the questions answered.",
  "The lake was calm enough that the far shore showed twice.",
  "Most of the team had read the notes before the call began.",
  "The bakery on the corner sold out of bread before eight.",
  "Nothing in the contract said who would pay for the repairs.",
  "The children counted the steps to the top and lost track near ninety.",
  "A cold wind came down the valley and rattled the shutters all night.",
  "The committee met twice a year and rarely needed the full hour.",
  "He described the route carefully, drawing each turn on the back of a receipt.",
  "The library kept its oldest maps in a room that few visitors ever saw.",
];

/** Forty to sixty words of plain prose. A different paragraph for each index. */
function fillerParagraph(index) {
  const sentences = [];
  let words = 0;
  for (let pick = 0; words < 40; pick += 1) {
    const sentence = FILLER_SENTENCES[(index * 5 + pick * 7) % FILLER_SENTENCES.length];
    sentences.push(sentence);
    words += sentence.split(" ").length;
  }
  return sentences.join(" ");
}

function fillerParagraphs(count) {
  return Array.from({ length: count }, (_, index) => ({ text: fillerParagraph(index) }));
}

// --- Streaming ---

/** A text as the pieces it is streamed in: one word at a time. */
function wordsOf(text) {
  return text.match(/\s*\S+\s*/g) ?? [];
}

const PIECE_SIZES = [12, 9, 15, 8, 14, 11, 16, 10];

/** JSON text as the pieces it is streamed in: 8 to 16 characters each. */
function piecesOf(json) {
  const pieces = [];
  for (let start = 0, turn = 0; start < json.length; turn += 1) {
    const size = PIECE_SIZES[turn % PIECE_SIZES.length];
    pieces.push(json.slice(start, start + size));
    start += size;
  }
  return pieces;
}

/**
 * The pieces a tool call's input is streamed in. Only the first half of them
 * when the reply is one that breaks off.
 */
function inputPieces(call, plan) {
  const pieces = piecesOf(call.raw ?? JSON.stringify(call.input));
  return breaksOff(plan) ? pieces.slice(0, Math.ceil(pieces.length / 2)) : pieces;
}

/** Whether the reply stops half-way through what it was going to say. */
function breaksOff(plan) {
  return plan.end !== undefined && plan.end !== "refusal";
}

function tokensFor(text) {
  return Math.max(1, Math.ceil(text.length / 4));
}

function outputTokens(plan) {
  return tokensFor(`${plan.thinking ?? ""}${plan.text}${plan.calls.map((call) => JSON.stringify(call)).join("")}`);
}

const OVERLOADED_MESSAGE = "Overloaded (the mock server breaks off the reply it was asked to with \"overload\").";
const GAVE_UP_MESSAGE = "The server had an error while processing the request (the mock server gives up on the reply it was asked to with \"give up\").";
const UNVERIFIED_MESSAGE = "Your organization must be verified to generate reasoning summaries (the mock server takes the key \"unverified-key\" for an organization that is not).";

/**
 * Breaks the response off the way `plan.end` says. True when it did.
 * `sendError` writes the error event of the wire format in use.
 */
async function breakOff(out, plan, sendError) {
  if (plan.end === "drop") {
    out.drop();
    return true;
  }
  if (plan.end === "short") {
    out.end();
    return true;
  }
  // Only the Responses format has an event of its own for a reply that failed.
  if (plan.end === "error" || plan.end === "failed") {
    await sendError(plan.end === "failed" ? GAVE_UP_MESSAGE : OVERLOADED_MESSAGE);
    out.end();
    return true;
  }
  return false;
}

async function streamAnthropic(out, { body, model, plan, id }) {
  const send = (data) => out.send(data, data.type);
  const thinks = body.thinking != null && body.thinking.type !== "disabled";
  await send({
    type: "message_start",
    message: {
      id: `msg_mock_${id}`,
      type: "message",
      role: "assistant",
      model,
      content: [],
      stop_reason: null,
      stop_sequence: null,
      usage: {
        input_tokens: tokensFor(JSON.stringify(body)),
        cache_creation_input_tokens: 0,
        cache_read_input_tokens: 0,
        output_tokens: 1,
      },
    },
  });
  await out.send({ type: "ping" }, "ping");

  let index = 0;
  if (thinks && plan.thinking) {
    const shown = body.thinking.display !== "omitted";
    await send({ type: "content_block_start", index, content_block: { type: "thinking", thinking: "", signature: "" } });
    for (const word of shown ? wordsOf(plan.thinking) : []) {
      await send({ type: "content_block_delta", index, delta: { type: "thinking_delta", thinking: word } });
    }
    await send({
      type: "content_block_delta",
      index,
      delta: { type: "signature_delta", signature: signatureFor(shown ? plan.thinking : "") },
    });
    await send({ type: "content_block_stop", index });
    index += 1;
  }
  if (plan.text) {
    await send({ type: "content_block_start", index, content_block: { type: "text", text: "" } });
    for (const word of wordsOf(plan.text)) {
      await send({ type: "content_block_delta", index, delta: { type: "text_delta", text: word } });
    }
    await send({ type: "content_block_stop", index });
    index += 1;
  }
  for (const [at, call] of plan.calls.entries()) {
    await send({
      type: "content_block_start",
      index,
      content_block: { type: "tool_use", id: `toolu_mock_${id}_${at}`, name: call.name, input: {} },
    });
    // The real API opens every tool input with an empty piece.
    for (const piece of ["", ...inputPieces(call, plan)]) {
      await send({ type: "content_block_delta", index, delta: { type: "input_json_delta", partial_json: piece } });
    }
    const brokeOff = await breakOff(out, plan, (message) =>
      send({ type: "error", error: { type: "overloaded_error", message } })
    );
    if (brokeOff) {
      return;
    }
    await send({ type: "content_block_stop", index });
    index += 1;
  }
  const stopReason =
    plan.end === "length"
      ? "max_tokens"
      : plan.end === "refusal"
        ? "refusal"
        : plan.calls.length > 0
          ? "tool_use"
          : "end_turn";
  await send({
    type: "message_delta",
    delta: {
      stop_reason: stopReason,
      stop_sequence: null,
      ...(stopReason === "refusal"
        ? {
            stop_details: {
              type: "refusal",
              category: null,
              explanation: "The mock server declines the instruction \"refuse\".",
            },
          }
        : {}),
    },
    usage: { output_tokens: outputTokens(plan) },
  });
  await send({ type: "message_stop" });
}

async function streamOpenAI(out, { body, model, plan, id }) {
  const withUsage = body.stream_options?.include_usage === true;
  const base = {
    id: `chatcmpl-mock-${id}`,
    object: "chat.completion.chunk",
    created: Math.floor(Date.now() / 1000),
    model,
    system_fingerprint: "fp_mock",
  };
  const send = (delta, finishReason = null) =>
    out.send({
      ...base,
      choices: [{ index: 0, delta, logprobs: null, finish_reason: finishReason }],
      ...(withUsage ? { usage: null } : {}),
    });

  await send({ role: "assistant", content: "", refusal: null });
  if (plan.thinking && /reason/i.test(model)) {
    for (const word of wordsOf(plan.thinking)) {
      await send({ reasoning_content: word });
    }
  }
  for (const word of wordsOf(plan.text)) {
    await send(plan.own ? { refusal: word } : { content: word });
  }
  for (const [index, call] of plan.calls.entries()) {
    await send({
      tool_calls: [
        { index, id: `call_mock_${id}_${index}`, type: "function", function: { name: call.name, arguments: "" } },
      ],
    });
    for (const piece of inputPieces(call, plan)) {
      await send({ tool_calls: [{ index, function: { arguments: piece } }] });
    }
    const brokeOff = await breakOff(out, plan, (message) =>
      out.send({ error: { message, type: "server_error", param: null, code: null } })
    );
    if (brokeOff) {
      return;
    }
  }
  await send(
    {},
    plan.end === "length"
      ? "length"
      : plan.end === "refusal" && !plan.own
        ? "content_filter"
        : plan.calls.length > 0
          ? "tool_calls"
          : "stop"
  );
  if (withUsage) {
    const promptTokens = tokensFor(JSON.stringify(body));
    const completionTokens = outputTokens(plan);
    await out.send({
      ...base,
      choices: [],
      usage: {
        prompt_tokens: promptTokens,
        completion_tokens: completionTokens,
        total_tokens: promptTokens + completionTokens,
      },
    });
  }
  await out.send("[DONE]");
}

/**
 * A reply in the Responses format: a list of output items, each opened, filled
 * in and closed by events of its own, between events for the response as a
 * whole. The event and field names are those of the `openai` package's
 * `ResponseStreamEvent` types.
 */
async function streamResponses(out, { body, model, plan, id }) {
  const createdAt = Math.floor(Date.now() / 1000);
  const reasons = /reason/i.test(model);
  // Stands in for a server that does not hand out encrypted reasoning.
  const bare = /bare/i.test(model);
  // The finished items, which the event that ends the response lists again.
  const output = [];
  let sequence = 0;
  const send = (event) => {
    const numbered = { type: event.type, sequence_number: sequence, ...event };
    sequence += 1;
    return out.send(numbered, event.type);
  };
  const response = (status, extra = {}) => ({
    id: `resp_mock_${id}`,
    object: "response",
    created_at: createdAt,
    status,
    background: false,
    error: null,
    incomplete_details: null,
    instructions: body.instructions ?? null,
    model,
    output: [],
    parallel_tool_calls: body.parallel_tool_calls ?? true,
    previous_response_id: null,
    store: body.store ?? true,
    tool_choice: body.tool_choice ?? "auto",
    tools: body.tools ?? [],
    usage: null,
    ...extra,
  });

  await send({ type: "response.created", response: response("in_progress") });
  await send({ type: "response.in_progress", response: response("in_progress") });

  if (reasons) {
    const itemId = `rs_mock_${id}`;
    const outputIndex = output.length;
    // A summary comes in parts, each of them a paragraph. Here every
    // sentence of the reasoning is one.
    const asked = body.reasoning?.summary != null ? (plan.thinking ?? "") : "";
    const summary = (asked.match(/[^.!?]+[.!?]+/g) ?? (asked ? [asked] : []))
      .map((text) => ({ type: "summary_text", text: text.trim() }));
    // As the real API warns, the encrypted content an item opens with is not
    // yet the whole of it. What has to come back is in the finished item.
    await send({
      type: "response.output_item.added",
      output_index: outputIndex,
      item: {
        id: itemId,
        type: "reasoning",
        summary: [],
        ...(bare ? {} : { encrypted_content: encryptedFor(itemId).slice(0, ENCRYPTED_PREFIX.length + 2) }),
      },
    });
    for (const [index, part] of summary.entries()) {
      const at = { item_id: itemId, output_index: outputIndex, summary_index: index };
      await send({ type: "response.reasoning_summary_part.added", ...at, part: { ...part, text: "" } });
      for (const word of wordsOf(part.text)) {
        await send({ type: "response.reasoning_summary_text.delta", ...at, delta: word });
      }
      await send({ type: "response.reasoning_summary_text.done", ...at, text: part.text });
      await send({ type: "response.reasoning_summary_part.done", ...at, part });
    }
    const item = {
      id: itemId,
      type: "reasoning",
      summary,
      ...(bare ? {} : { encrypted_content: encryptedFor(itemId) }),
    };
    await send({ type: "response.output_item.done", output_index: outputIndex, item });
    output.push(item);
  }

  if (plan.text) {
    const itemId = `msg_mock_${id}`;
    const outputIndex = output.length;
    const at = { item_id: itemId, output_index: outputIndex, content_index: 0 };
    // A model's own refusal is a content part of its own kind.
    const part = plan.own
      ? { type: "refusal", refusal: plan.text }
      : { type: "output_text", text: plan.text, annotations: [] };
    await send({
      type: "response.output_item.added",
      output_index: outputIndex,
      item: { id: itemId, type: "message", status: "in_progress", role: "assistant", content: [] },
    });
    if (plan.own) {
      await send({ type: "response.content_part.added", ...at, part: { ...part, refusal: "" } });
      for (const word of wordsOf(plan.text)) {
        await send({ type: "response.refusal.delta", ...at, delta: word });
      }
      await send({ type: "response.refusal.done", ...at, refusal: plan.text });
    } else {
      await send({ type: "response.content_part.added", ...at, part: { ...part, text: "" } });
      for (const word of wordsOf(plan.text)) {
        await send({ type: "response.output_text.delta", ...at, delta: word, logprobs: [] });
      }
      await send({ type: "response.output_text.done", ...at, text: plan.text, logprobs: [] });
    }
    await send({ type: "response.content_part.done", ...at, part });
    const item = {
      id: itemId,
      type: "message",
      status: plan.end === "refusal" && !plan.own ? "incomplete" : "completed",
      role: "assistant",
      content: [part],
    };
    await send({ type: "response.output_item.done", output_index: outputIndex, item });
    output.push(item);
  }

  for (const [index, call] of plan.calls.entries()) {
    const itemId = `fc_mock_${id}_${index}`;
    const outputIndex = output.length;
    const opened = {
      id: itemId,
      type: "function_call",
      status: "in_progress",
      call_id: `call_mock_${id}_${index}`,
      name: call.name,
      arguments: "",
    };
    await send({ type: "response.output_item.added", output_index: outputIndex, item: opened });
    const pieces = inputPieces(call, plan);
    for (const piece of pieces) {
      await send({
        type: "response.function_call_arguments.delta",
        item_id: itemId,
        output_index: outputIndex,
        delta: piece,
      });
    }
    if (plan.end === "failed") {
      await send({
        type: "response.failed",
        response: response("failed", {
          error: { code: "server_error", message: GAVE_UP_MESSAGE },
          output,
        }),
      });
      out.end();
      return;
    }
    const brokeOff = await breakOff(out, plan, (message) =>
      send({ type: "error", code: "server_error", message, param: null })
    );
    if (brokeOff) {
      return;
    }
    // A call the output limit cut short is closed like any other, marked
    // incomplete, with as much of its arguments as there is.
    const written = pieces.join("");
    const item = {
      ...opened,
      status: plan.end === "length" ? "incomplete" : "completed",
      arguments: written,
    };
    await send({
      type: "response.function_call_arguments.done",
      item_id: itemId,
      output_index: outputIndex,
      arguments: written,
    });
    await send({ type: "response.output_item.done", output_index: outputIndex, item });
    output.push(item);
  }

  // A refusal of the model's own ends a response that is complete.
  const cutBy =
    plan.end === "length"
      ? "max_output_tokens"
      : plan.end === "refusal" && !plan.own
        ? "content_filter"
        : undefined;
  const inputTokens = tokensFor(JSON.stringify(body));
  const outputTokenCount = outputTokens(plan);
  await send({
    type: cutBy ? "response.incomplete" : "response.completed",
    response: response(cutBy ? "incomplete" : "completed", {
      incomplete_details: cutBy ? { reason: cutBy } : null,
      output,
      usage: {
        input_tokens: inputTokens,
        input_tokens_details: { cached_tokens: 0 },
        output_tokens: outputTokenCount,
        output_tokens_details: { reasoning_tokens: reasons ? tokensFor(plan.thinking ?? "") : 0 },
        total_tokens: inputTokens + outputTokenCount,
      },
    }),
  });
}

/**
 * Gemini does not stream a function call's arguments: a call arrives whole,
 * in one part. So a reply that breaks off never shows its call at all here,
 * and breaks off in its text instead.
 */
async function streamGoogle(out, { body, model, plan, id }) {
  const promptTokens = tokensFor(JSON.stringify(body));
  const completionTokens = outputTokens(plan);
  const send = (parts, finishReason) =>
    out.send({
      candidates: [
        { content: { role: "model", parts }, index: 0, ...(finishReason ? { finishReason } : {}) },
      ],
      usageMetadata: {
        promptTokenCount: promptTokens,
        candidatesTokenCount: finishReason ? completionTokens : 1,
        totalTokenCount: promptTokens + (finishReason ? completionTokens : 1),
      },
      modelVersion: model,
      responseId: `mock-${id}`,
    });

  if (plan.thinking && body.generationConfig?.thinkingConfig?.includeThoughts === true) {
    await send([{ text: plan.thinking, thought: true }]);
  }
  const words = wordsOf(plan.text);
  const whole = breaksOff(plan) ? words.slice(0, Math.ceil(words.length / 2)) : words;
  const calls = breaksOff(plan) ? [] : plan.calls;
  // The last piece of the reply carries the reason it ended.
  const closesWithText = calls.length === 0 && !plan.end;
  for (const [index, word] of whole.entries()) {
    await send([{ text: word }], closesWithText && index === whole.length - 1 ? "STOP" : undefined);
  }
  const brokeOff = await breakOff(out, plan, (message) =>
    out.send({ error: { code: 503, message, status: "UNAVAILABLE" } })
  );
  if (brokeOff) {
    return;
  }
  if (plan.end === "length") {
    await send([{ text: "" }], "MAX_TOKENS");
  } else if (plan.end === "refusal") {
    await send([{ text: "" }], "SAFETY");
  } else if (calls.length > 0) {
    await send(
      calls.map((call) => ({
        functionCall: { name: call.name, args: call.input },
        thoughtSignature: signatureFor(call.name),
      })),
      "STOP"
    );
  } else if (whole.length === 0) {
    await send([{ text: "" }], "STOP");
  }
}

// --- Run directly ---

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const option = (name) => {
    const at = process.argv.indexOf(name);
    return at >= 0 ? process.argv[at + 1] : undefined;
  };
  const numberOption = (name, fallback) => {
    const value = Number(option(name) ?? fallback);
    return Number.isFinite(value) && value >= 0 ? value : fallback;
  };
  const server = await startMockLlmServer({
    port: numberOption("--port", 8787),
    host: option("--host") ?? "127.0.0.1",
    chunkDelayMs: numberOption("--chunk-delay", DEFAULT_CHUNK_DELAY_MS),
  });
  console.log(`Mock LLM server listening on ${server.url}`);
  console.log(`The API address to give each provider, in either of its harnesses:`);
  console.log(`  anthropic   ${server.url}   (or ${server.url}/v1)`);
  console.log(`  openai      ${server.url}/v1   (Chat Completions, and Responses when the settings ask for it)`);
  console.log(`  google      ${server.url}/v1beta`);
  console.log(`Any API key works except "bad-key". Stop with Ctrl+C.`);
}
