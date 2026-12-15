import { afterAll, beforeAll, expect, it } from "vitest";
import { createDocxAgent, createDocxMemoryStore } from "@extend-ai/react-docx-agent";
import { loadHarness } from "../../apps/playground/src/agent/harness";
import type { AgentModelConfig } from "../../apps/playground/src/agent/types";
// @ts-ignore -- the local provider simulator is untyped
import { startMockLlmServer } from "../../apps/playground/scripts/mock-llm-server.mjs";
import { bodyTexts, loadDocx, p } from "./agent-fixtures";

const png = "iVBORw0KGgoAAAANSUhEUgAAAAMAAAACAQMAAACnuvRZAAAAA1BMVEUAAP+KeNJXAAAADElEQVQI12NgYGAAAAAEAAEnNCcKAAAAAElFTkSuQmCC";
const targets: Pick<AgentModelConfig, "harness" | "provider" | "openaiApi">[] = [
  { harness: "anthropic-sdk", provider: "anthropic" },
  { harness: "ai-sdk", provider: "anthropic" },
  { harness: "ai-sdk", provider: "google" },
  { harness: "google-adk", provider: "google" },
];
for (const harness of ["ai-sdk", "openai-sdk", "langchain"] as const) {
  for (const openaiApi of ["chat", "responses"] as const) {
    targets.push({ harness, provider: "openai", openaiApi });
  }
}
const models = { openai: "gpt-mock", anthropic: "claude-opus-5-5", google: "gemini-mock" };
const paths = { openai: "/v1", anthropic: "", google: "/v1beta" };

let server: {
  url: string;
  requests: { body: { tools: Array<{ name?: string; strict?: boolean | null }> } }[];
  close(): Promise<void>;
};

beforeAll(async () => {
  server = await startMockLlmServer({ chunkDelayMs: 0 });
});
afterAll(async () => {
  await server.close();
});

it.each(targets)("inserts an image locally with $harness / $provider / $openaiApi", async target => {
  const { model } = await loadDocx(p("Anchor"));
  const store = createDocxMemoryStore(model);
  const turnId = "picture";
  const agent = createDocxAgent(store, {
    turnId,
    streaming: true,
    imageAssets: { "image-1": { dataBase64: png, contentType: "image/png" } },
  });
  const { createConversation } = await loadHarness(target.harness);
  const start = server.requests.length;
  try {
    const result = await createConversation().send({
      config: {
        ...target,
        model: models[target.provider],
        apiKey: "test-key",
        baseURL: server.url + paths[target.provider],
      },
      turnId,
      signal: new AbortController().signal,
      system: agent.instructions,
      tools: agent.tools,
      prompt: 'image "image-1" at "Anchor" and insert "Caption" after "Anchor"',
      onEvent(event) {
        if (event.type !== "text" && event.type !== "reasoning" && event.type !== "usage") {
          agent.stream?.handle(event);
        }
      },
    });
    expect(result.stopReason).toBe("done");
  } finally {
    agent.stream?.settle();
  }

  const requests = server.requests.slice(start);
  expect(requests).toHaveLength(3);
  const definitions = requests[0]!.body.tools;
  if (target.openaiApi === "responses") {
    expect(definitions.find(tool => tool.name === "docx_edit")?.strict).toBe(false);
  }
  const tools = JSON.stringify(definitions);
  expect(tools).toContain('"insertImage"');
  expect(tools).toContain('"assetId"');
  expect(tools).toContain('"image-1"');
  expect(tools).toContain('"setHeaderFooter"');
  expect(JSON.stringify(requests)).not.toContain(png);
  expect(bodyTexts(store.getModel())).toEqual(["Anchor", "Caption"]);
  const first = store.getModel().nodes[0]!;
  expect(first.type === "paragraph" && first.children.find(child => child.type === "image")?.data)
    .toEqual(new Uint8Array(Buffer.from(png, "base64")));
  expect(store.undo()).toBe(true);
  expect(store.getModel()).toBe(model);
});
