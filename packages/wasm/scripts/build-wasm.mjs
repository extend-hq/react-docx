// Copies the parser runtime from the installed @extend-ai/pages package.
import { createHash } from "node:crypto";
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";

const wasmPackage = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const generated = path.join(wasmPackage, "src/generated");
const manifestPath = createRequire(import.meta.url).resolve("@extend-ai/pages/package.json");
const pages = path.dirname(manifestPath);
const { name, version } = JSON.parse(readFileSync(manifestPath, "utf8"));

mkdirSync(generated, { recursive: true });
for (const extension of ["js", "d.ts"]) {
  // The bindings name the binary beside them; bundlers resolve that name, so it must match the shipped file.
  const source = readFileSync(path.join(pages, `generated/extend_ai_pages.${extension}`), "utf8");
  writeFileSync(path.join(generated, `docx_wasm.${extension}`), source.replaceAll("extend_ai_pages_bg.wasm", "docx_wasm_bg.wasm").replace("extend_ai_pages.d.ts", "docx_wasm.d.ts"));
}
const binary = path.join(pages, "generated/extend_ai_pages_bg.wasm");
copyFileSync(binary, path.join(wasmPackage, "src/docx_wasm_bg.wasm"));
const notices = ["THIRD-PARTY-NOTICES.txt", "FONT-DATA-LICENSE"].map(file => readFileSync(path.join(pages, file), "utf8").trimEnd());
writeFileSync(path.join(wasmPackage, "OfficeArt-NOTICES.txt"), `${notices.join("\n\n--------------------\n\n")}\n`);
const wasmSha256 = createHash("sha256").update(readFileSync(binary)).digest("hex");
writeFileSync(path.join(generated, "build-info.json"), `${JSON.stringify({ package: name, version, wasmSha256 }, null, 2)}\n`);
console.log(`Copied the parser runtime from ${name} ${version}.`);
