import path from "path";
import { clippyIdleSprite } from "./clippy-idle-plugin";
import { existsSync, readFileSync } from "node:fs";
import tailwindcss from "@tailwindcss/vite";
import { defineConfig, normalizePath, type Plugin } from "vite";
import react from "@vitejs/plugin-react";
import tsconfigPaths from "vite-tsconfig-paths";

const workspaceRoot = path.resolve(__dirname, "../..");
const buildInfoPath = path.resolve(__dirname, "public/build-info.json");
const builtViewerDir = `${normalizePath(path.resolve(workspaceRoot, "packages/react-viewer/dist"))}/`;

/**
 * The vanilla page runs the viewer as it was built, out of
 * packages/react-viewer/dist, so a rebuild has to reload that page. Left to
 * Vite, a rebuild reloads every open page. The React playground runs from
 * source and has nothing to gain from that: it only loses its document, its
 * place in it and its conversation, whenever anyone builds the package.
 *
 * So a change to the built viewer reloads the vanilla page alone, once the
 * build has stopped writing files.
 */
function builtViewerReloadsVanillaOnly(): Plugin {
  let pending: ReturnType<typeof setTimeout> | undefined;
  return {
    name: "playground:built-viewer-reloads-vanilla-only",
    hotUpdate({ file, server }) {
      if (!file.startsWith(builtViewerDir)) {
        return;
      }
      // Type declarations and source maps are written last, and no page runs
      // them.
      if (this.environment.name === "client" && !/\.d\.c?ts$|\.map$/.test(file)) {
        clearTimeout(pending);
        pending = setTimeout(() => {
          server.config.logger.info("vanilla page reload (the viewer was rebuilt)", {
            timestamp: true,
          });
          // A reload that names a page is acted on by that page only.
          server.environments.client.hot.send({ type: "full-reload", path: "/vanilla.html" });
        }, 300);
      }
      return [];
    },
  };
}
const workspaceSourceAliases = {
  "@extend-ai/react-docx": path.resolve(workspaceRoot, "packages/react-viewer/src/index.tsx"),
  "@extend-ai/react-docx-doc-model": path.resolve(workspaceRoot, "packages/doc-model/src/index.ts"),
  "@extend-ai/react-docx-editor-ops": path.resolve(workspaceRoot, "packages/editor-ops/src/index.ts"),
  "@extend-ai/react-docx-agent": path.resolve(workspaceRoot, "packages/agent/src/index.ts"),
  "@extend-ai/react-docx-layout-core": path.resolve(workspaceRoot, "packages/layout-core/src/index.ts"),
  "@extend-ai/react-docx-layout-engine": path.resolve(workspaceRoot, "packages/layout-engine/src/index.ts"),
  "@extend-ai/react-docx-ooxml-core": path.resolve(workspaceRoot, "packages/ooxml-core/src/index.ts"),
  "@extend-ai/react-docx-serializer": path.resolve(workspaceRoot, "packages/serializer/src/index.ts"),
  "@extend-ai/react-docx-wasm": path.resolve(workspaceRoot, "packages/wasm/src/index.ts"),
};

export default defineConfig({
  define: {
    __DOCX_BUILD__: existsSync(buildInfoPath) ? readFileSync(buildInfoPath, "utf8") : "null",
  },
  build: {
    rollupOptions: {
      input: {
        main: path.resolve(__dirname, "index.html"),
        vanilla: path.resolve(__dirname, "vanilla.html"),
      },
    },
  },
  worker: { format: "es" },
  plugins: [clippyIdleSprite(), react(), tsconfigPaths(), tailwindcss(), builtViewerReloadsVanillaOnly()],
  optimizeDeps: {
    // The assistant's SDKs are imported only when a harness is first used.
    // Named here, they are prepared when the server starts. Found later, they
    // make Vite reload the page in the middle of the first conversation. That
    // goes for every path a harness imports from, not only a package's root.
    include: [
      "ai",
      "langchain",
      "@langchain/core/messages",
      "@langchain/core/tools",
      "@langchain/openai",
      "@google/adk",
      "@ai-sdk/anthropic",
      "@ai-sdk/google",
      "@ai-sdk/openai",
      "@anthropic-ai/sdk",
      "clippyjs",
      "clippyjs/agents/clippy",
      "openai",
      "openai/lib/responses/ResponseInputItems",
    ],
    exclude: [
      ...Object.keys(workspaceSourceAliases),
      "@extend-ai/react-docx/vanilla",
      "@extend-ai/react-docx/internal",
    ],
  },
  resolve: {
    dedupe: ["react", "react-dom"],
    alias: [
      { find: /^@extend-ai\/react-docx\/agent$/, replacement: path.resolve(workspaceRoot, "packages/react-viewer/src/agent.ts") },
      { find: /^@extend-ai\/react-docx\/vanilla$/, replacement: path.resolve(workspaceRoot, "packages/react-viewer/dist/vanilla.js") },
      { find: /^@extend-ai\/react-docx\/internal$/, replacement: path.resolve(workspaceRoot, "packages/react-viewer/dist/internal.js") },
      { find: "@", replacement: path.resolve(__dirname, "./src") },
      ...Object.entries(workspaceSourceAliases).map(([find, replacement]) => ({ find, replacement })),
    ],
  },
});
