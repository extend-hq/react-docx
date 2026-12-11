import { readFileSync, readdirSync } from "node:fs";
import path from "node:path";
import ts from "typescript";
import { expect, it } from "vitest";
import playground from "../../apps/playground/vite.config";

it("prebundles runtime imports from every playground agent harness", () => {
  const directory = path.resolve(__dirname, "../../apps/playground/src/agent/harness");
  const needed = new Set<string>();
  for (const file of readdirSync(directory).filter(name => name.endsWith(".ts"))) {
    const { outputText } = ts.transpileModule(readFileSync(path.join(directory, file), "utf8"), {
      compilerOptions: { module: ts.ModuleKind.ESNext, target: ts.ScriptTarget.ESNext },
    });
    for (const { fileName } of ts.preProcessFile(outputText).importedFiles) {
      if (!fileName.startsWith(".") && !fileName.startsWith("@/") && !fileName.startsWith("@extend-ai/")) {
        needed.add(fileName);
      }
    }
  }
  expect(needed.size).toBeGreaterThan(0);
  expect([...(playground.optimizeDeps?.include ?? [])].sort()).toEqual([...needed].sort());
});
