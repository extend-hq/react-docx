import { readFileSync, readdirSync } from "node:fs";
import path from "node:path";
import ts from "typescript";
import { describe, expect, it } from "vitest";

/**
 * A harness is a file the page only loads when that harness is first used,
 * and with it the SDK it is built on. The dev server prepares the packages it
 * knows of when it starts. One it meets later it has to prepare then, and it
 * reloads the page to do so: in the middle of the user's first conversation,
 * taking their document with it.
 *
 * So every package path a harness imports code from is named in the
 * playground's `optimizeDeps.include`. This checks that the two lists agree,
 * because nothing else notices when they do not.
 */
const PLAYGROUND = path.resolve(__dirname, "../../apps/playground");
const HARNESSES = path.join(PLAYGROUND, "src/agent/harness");

function parse(file: string): ts.SourceFile {
  return ts.createSourceFile(
    file,
    readFileSync(file, "utf8"),
    ts.ScriptTarget.Latest,
    true
  );
}

/** Every module a file imports code from. Imports of types alone leave no trace in what runs. */
function importedModules(source: ts.SourceFile): string[] {
  const found: string[] = [];
  const visit = (node: ts.Node): void => {
    if (
      ts.isImportDeclaration(node) &&
      !node.importClause?.isTypeOnly &&
      ts.isStringLiteral(node.moduleSpecifier)
    ) {
      found.push(node.moduleSpecifier.text);
    } else if (
      ts.isExportDeclaration(node) &&
      !node.isTypeOnly &&
      node.moduleSpecifier &&
      ts.isStringLiteral(node.moduleSpecifier)
    ) {
      found.push(node.moduleSpecifier.text);
    } else if (
      ts.isCallExpression(node) &&
      node.expression.kind === ts.SyntaxKind.ImportKeyword &&
      node.arguments[0] &&
      ts.isStringLiteralLike(node.arguments[0])
    ) {
      found.push(node.arguments[0].text);
    }
    ts.forEachChild(node, visit);
  };
  visit(source);
  return found;
}

/** The strings in the `include` list of the config's `optimizeDeps`. */
function prebundled(config: ts.SourceFile): string[] {
  let included: string[] | undefined;
  const visit = (node: ts.Node, insideOptimizeDeps: boolean): void => {
    if (ts.isPropertyAssignment(node) && ts.isIdentifier(node.name)) {
      if (
        insideOptimizeDeps &&
        node.name.text === "include" &&
        ts.isArrayLiteralExpression(node.initializer)
      ) {
        included = node.initializer.elements
          .filter(ts.isStringLiteralLike)
          .map((element) => element.text);
        return;
      }
      if (node.name.text === "optimizeDeps") {
        ts.forEachChild(node, (child) => visit(child, true));
        return;
      }
    }
    ts.forEachChild(node, (child) => visit(child, insideOptimizeDeps));
  };
  visit(config, false);
  if (!included) {
    throw new Error("vite.config.ts has no optimizeDeps.include list");
  }
  return included;
}

/**
 * Whether the dev server has to prepare a module: one that comes out of
 * node_modules. A file of the app does not, and nor does a package of this
 * repository, which the playground runs from source.
 */
function isPackage(module: string): boolean {
  return (
    !module.startsWith(".") &&
    !module.startsWith("@/") &&
    !module.startsWith("@extend-ai/")
  );
}

describe("the playground's dev server", () => {
  const included = prebundled(parse(path.join(PLAYGROUND, "vite.config.ts")));
  const files = readdirSync(HARNESSES).filter((file) => file.endsWith(".ts"));

  it("finds the harnesses and the list it checks them against", () => {
    expect(files).toContain("ai-sdk.ts");
    expect(files).toContain("anthropic-sdk.ts");
    expect(files).toContain("openai-sdk.ts");
    expect(included).toContain("openai");
  });

  it.each(files)("has prepared everything %s loads", (file) => {
    const needed = importedModules(parse(path.join(HARNESSES, file))).filter(
      isPackage
    );
    expect(needed.filter((module) => !included.includes(module))).toEqual([]);
  });

  it("prepares nothing the harnesses do not load", () => {
    const loaded = new Set(
      files.flatMap((file) => importedModules(parse(path.join(HARNESSES, file))))
    );
    expect(included.filter((module) => !loaded.has(module))).toEqual([]);
  });
});
