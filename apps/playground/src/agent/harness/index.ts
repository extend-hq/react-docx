import { AgentHarnessError } from "../types";
import type { AgentHarnessId, AgentHarnessModule } from "../types";

/**
 * Loads a harness. Each one sits behind its own dynamic import, so the SDK it
 * is built on is a separate chunk that is only downloaded once that harness
 * is chosen.
 */
export function loadHarness(id: AgentHarnessId): Promise<AgentHarnessModule> {
  switch (id) {
    case "anthropic-sdk":
      return import("./anthropic-sdk");
    case "openai-sdk":
      return import("./openai-sdk");
    case "langchain":
      return import("./langchain");
    case "google-adk":
      return import("./google-adk");
    case "ai-sdk":
      return import("./ai-sdk");
    default:
      // A stored setting from another version of the app can name anything.
      return Promise.reject(
        new AgentHarnessError("other", `There is no harness called "${String(id)}".`)
      );
  }
}
