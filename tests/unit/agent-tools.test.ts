import { describe, expect, it } from "vitest";
import {
  callAgentTool,
  createDocxAgent,
  createDocxMemoryStore,
  createDocxSession,
  createDocxTools,
  indexDocxBlocks,
  listAgentTools,
  runDocxEdit,
  type AgentTool,
  type DocxDocumentStore,
  type DocxProposal,
  type DocxSessionOptions,
  type DocxToolsOptions,
  type JsonSchema,
} from "@extend-ai/react-docx-agent";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import {
  bodyTexts,
  idAt,
  loadDocx,
  p,
  reopen,
  savedBody,
  table,
} from "./agent-fixtures";

const CONTRACT =
  p("Service Agreement") +
  p(
    "This Agreement is made between Acme Ltd (“Supplier”) and Birch plc (“Customer”)."
  ) +
  // Someone's tracked insertion: text the tools must not rewrite.
  `<w:p><w:r><w:t xml:space="preserve">1. </w:t></w:r><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Term</w:t></w:r></w:ins></w:p>` +
  p(
    "The term is 12 months. The term renews for 12 months unless either party gives notice."
  ) +
  table([
    ["Fee", "Amount"],
    ["Setup", ""],
  ]) +
  `<w:p><w:r><w:t>Line one</w:t><w:br/><w:t>line two</w:t></w:r></w:p>` +
  p("");

async function open(
  body = CONTRACT,
  options: DocxToolsOptions = {},
  sessionOptions: DocxSessionOptions = {}
) {
  const loaded = await loadDocx(body);
  const store = createDocxMemoryStore(loaded.model);
  const session = createDocxSession(store, sessionOptions);
  const kit = createDocxTools(session, options);
  const tag = indexDocxBlocks(loaded.model).tag;
  const call = (name: string, input: unknown, turnId?: string) =>
    callAgentTool(kit.tools, name, input, turnId ? { turnId } : undefined);
  const text = async (name: string, input: unknown, turnId?: string) =>
    (await call(name, input, turnId)).content[0]!.text;
  return { ...loaded, store, session, kit, tag, call, text };
}

function everySchema(schema: JsonSchema, visit: (schema: JsonSchema) => void) {
  visit(schema);
  for (const child of Object.values(schema.properties ?? {})) {
    everySchema(child, visit);
  }
  if (schema.items) {
    everySchema(schema.items, visit);
  }
}

describe("the tool list", () => {
  it("is plain data in the shape a tools/list answer takes", async () => {
    const { kit } = await open();
    const listed = listAgentTools(kit.tools);

    expect(listed.tools.map(tool => tool.name)).toEqual(["docx_read", "docx_find", "docx_edit"]);
    expect(JSON.parse(JSON.stringify(listed))).toEqual(listed);
    expect(listed.tools[0]!.annotations).toEqual({ readOnlyHint: true, idempotentHint: true });
    expect(listed.tools[2]!.annotations).toEqual({ readOnlyHint: false, destructiveHint: true });
  });

  it("uses only schema features every model API takes", async () => {
    const { kit } = await open();
    for (const tool of kit.tools) {
      everySchema(tool.inputSchema, (schema) => {
        expect(schema).not.toHaveProperty("anyOf");
        expect(schema).not.toHaveProperty("oneOf");
        expect(schema).not.toHaveProperty("$ref");
        expect(typeof schema.type).toBe("string");
        if (schema.type === "object") {
          expect(schema.additionalProperties).toBe(false);
        }
      });
    }
  });

  it("asks for a new paragraph's style before its text", async () => {
    // Models write fields in the order the schema lists them, so an app that
    // shows a paragraph as its text streams in knows its style from the start.
    const { kit } = await open();
    const edit = kit.tools.find((tool) => tool.name === "docx_edit")!;
    const paragraph =
      edit.inputSchema.properties!.ops!.items!.properties!.paragraphs!.items!;
    expect(Object.keys(paragraph.properties!)).toEqual([
      "heading",
      "align",
      "text",
    ]);
    expect(paragraph.required).toEqual(["text"]);
  });

  it("passes call context through and reports missing or failing tools", async () => {
    const context = { turnId: "turn-1", toolCallId: "call-1" };
    const { kit } = await open();
    const broken: AgentTool = {
      ...kit.tools[0]!,
      async execute(_input, received) {
        expect(received).toEqual(context);
        throw new Error("failed to read");
      },
    };
    const failed = await callAgentTool([broken], broken.name, {}, context);
    expect(failed.isError).toBe(true);
    expect(failed.content[0]!.text).toContain("failed to read");
    const missing = await callAgentTool(kit.tools, "missing", {});
    expect(missing.isError).toBe(true);
    expect(missing.content[0]!.text).toContain("docx_read, docx_find, docx_edit");
  });

  it("leaves the edit tool out for an assistant that only reads", async () => {
    const { kit } = await open(CONTRACT, { edits: "off" });
    expect(kit.tools.map((tool) => tool.name)).toEqual([
      "docx_read",
      "docx_find",
    ]);
    expect(kit.instructions).toContain("cannot change the document");
    expect(kit.instructions).not.toContain("docx_edit");
  });
});

describe("docx_read", () => {
  it("shows every block with the id and exact text an edit needs", async () => {
    const { call, tag } = await open();
    const result = await call("docx_read", null);
    const shown = result.content[0]!.text;
    expect(shown).toContain(`[${tag}/2 pending-insertion] 1. Term`);
    expect(shown).toContain(`r2c2 [${tag}/4/row/1/cell/1/0 empty]`);
    expect(shown).toContain(`[${tag}/5] Line one\nline two`);
    const data = result.structuredContent!;
    expect(data.total).toBe(7);
    expect(data.next).toBeUndefined();
    expect(data.blocks).toHaveLength(11);
    expect(data.blocks).toEqual(expect.arrayContaining([
      { id: `${tag}/2`, type: "paragraph", text: "1. Term", pendingInsertion: true },
      { id: `${tag}/4`, type: "table", rows: 2, columns: 2 },
      { id: `${tag}/4/row/1/cell/1/0`, type: "paragraph", text: "", cell: { table: `${tag}/4`, row: 2, column: 2 } },
    ]));
  });

  it("returns a long document in parts and says how to read on", async () => {
    const { call, tag } = await open(CONTRACT, { readLimit: 120 });

    const first = await call("docx_read", {});
    const firstText = first.content[0]!.text;
    expect(firstText.split("\n").slice(0, 2)).toEqual([
      `[${tag}/0] Service Agreement`,
      `[${tag}/1] This Agreement is made between Acme Ltd (“Supplier”) and Birch plc (“Customer”).`,
    ]);
    expect(firstText).toContain(
      `The document continues. Read on with from: "${tag}/2".`
    );
    expect(first.structuredContent!.next).toBe(`${tag}/2`);

    // Following the pointer to the end returns every block exactly once.
    const seen: string[] = [];
    let from: string | undefined;
    for (let guard = 0; guard < 20; guard += 1) {
      const part = await call("docx_read", from === undefined ? {} : { from });
      const content = part.structuredContent as {
        blocks: Array<{ id: string }>;
        next?: string;
      };
      seen.push(...content.blocks.map((block) => block.id));
      from = content.next;
      if (from === undefined) break;
    }
    expect(seen).toHaveLength(11);
    expect(new Set(seen).size).toBe(11);
    expect(seen[0]).toBe(`${tag}/0`);
    expect(seen[10]).toBe(`${tag}/6`);
  });

  it("pages inside large paragraphs and cells without losing text or splitting a character", async () => {
    const long = "🦊".repeat(25_000);
    const { call } = await open(p(long) + table([[long]]) + p("end"));
    const parts = new Map<string, string>();
    let from: string | undefined;
    let pages = 0;
    do {
      const result = await call("docx_read", { from });
      expect(result.isError).toBeFalsy();
      expect(result.content[0]!.text.length).toBeLessThan(24_150);
      const data = result.structuredContent as { blocks: { id: string; text?: string }[]; next?: string };
      for (const { id, text } of data.blocks) {
        if (text === undefined) continue;
        expect(text.length).toBeLessThanOrEqual(24_000);
        expect(text).not.toMatch(/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/);
        parts.set(id, (parts.get(id) ?? "") + text);
      }
      from = data.next;
      expect(++pages).toBeLessThan(12);
    } while (from);
    expect([...parts.values()]).toEqual([long, long, "end"]);
  });

  it("continues an oversized heading in outline mode", async () => {
    const heading = "a long heading ".repeat(20);
    const { call, tag } = await open(p(heading) + p("body"), { readLimit: 80 });
    await call("docx_edit", { ops: [{ op: "setParagraphStyle", block: `${tag}/0`, heading: 1 }] });
    let from: string | undefined;
    let combined = "";
    do {
      const result = await call("docx_read", { outline: true, from });
      const data = result.structuredContent as { blocks: { text: string; heading: number }[]; next?: string };
      expect(data.blocks).toHaveLength(1);
      expect(data.blocks[0]!.heading).toBe(1);
      expect(data.blocks[0]!.text.length).toBeGreaterThan(0);
      combined += data.blocks[0]!.text;
      expect(combined.length).toBeLessThanOrEqual(heading.length);
      from = data.next;
    } while (from);
    expect(combined).toBe(heading);
  });

  it("gives the headings alone as an outline", async () => {
    const { text, call, tag } = await open();
    expect(await text("docx_read", { outline: true })).toBe(
      'The document has 7 paragraphs and tables, and no headings. Read it without "outline".'
    );

    await call("docx_edit", {
      ops: [
        { op: "setParagraphStyle", block: `${tag}/0`, heading: 1 },
        { op: "setParagraphStyle", block: `${tag}/3`, heading: 2 },
      ],
    });
    expect(await text("docx_read", { outline: true })).toBe(
      [
        "The document has 7 paragraphs and tables. Its headings:",
        `[${tag}/0 h1] Service Agreement`,
        `[${tag}/3 h2] The term is 12 months. The term renews for 12 months unless either party gives notice.`,
      ].join("\n")
    );
  });

  it("says so when asked to start at a block that is not there", async () => {
    const { call, tag } = await open();
    const result = await call("docx_read", { from: `${tag}/99` });
    expect(result.isError).toBe(true);
    expect(result.content[0]!.text).toBe(
      `No block has the id "${tag}/99". Read from the beginning to get current ids.`
    );
    expect((await call("docx_read", { from: 3 })).isError).toBe(true);
  });

  it("marks a pending insertion while allowing edits to surrounding text", async () => {
    const edit = { op: "setText", text: "1. Duration" };

    const strict = await open();
    expect(await strict.text("docx_read", {})).toContain(
      `[${strict.tag}/2 pending-insertion] 1. Term`
    );
    expect(
      (await strict.call("docx_edit", { ops: [{ ...edit, block: `${strict.tag}/2` }] }))
        .isError
    ).toBe(true);

    // The host accepts losing tracked changes, once, on the session. The tools and
    // any proposal follow it without being told again.
    const lenient = await open(CONTRACT, {}, { allowLoss: ["trackedChange"] });
    expect(await lenient.text("docx_read", {})).toContain(
      `[${lenient.tag}/2] 1. Term`
    );
    expect(
      (await lenient.call("docx_edit", { ops: [{ ...edit, block: `${lenient.tag}/2` }] }))
        .isError
    ).toBeUndefined();
    expect(bodyTexts(lenient.session.getModel())[2]).toBe("1. Duration");

    const proposing = await open(CONTRACT, { edits: "propose" }, { allowLoss: "all" });
    await proposing.call("docx_edit", {
      ops: [{ ...edit, block: `${proposing.tag}/2` }],
    });
    expect(proposing.kit.getProposal()!.accept().ok).toBe(true);
  });
});

describe("docx_find", () => {
  it("returns each match with what an edit needs to name it", async () => {
    const { call, text, tag } = await open();

    const found = await call("docx_find", { query: "12 MONTHS" });
    expect(found.content[0]!.text).toBe(
      [
        `[${tag}/3] occurrence 1: "12 months" in "The term is 12 months. The term renews for 12 months unless e…"`,
        `[${tag}/3] occurrence 2: "12 months" in "… term is 12 months. The term renews for 12 months unless either party gives notice."`,
      ].join("\n")
    );
    expect(found.structuredContent).toMatchObject({
      total: 2,
      matches: [
        { block: `${tag}/3`, text: "12 months", occurrence: 1 },
        { block: `${tag}/3`, text: "12 months", occurrence: 2 },
      ],
    });

    // Straight quotes in the query find the document's curly ones, and the
    // match comes back as the document has it.
    expect(await text("docx_find", { query: '"Supplier"' })).toContain(
      'occurrence 1: "“Supplier”"'
    );
    expect(await text("docx_find", { query: "setup" })).toContain(
      `[${tag}/4/row/1/cell/0/0]`
    );
  });

  it("can match case exactly, and says when there is nothing", async () => {
    const { call, text } = await open();
    expect(
      (await call("docx_find", { query: "Term", caseSensitive: true }))
        .structuredContent
    ).toMatchObject({ total: 1, matches: [{ text: "Term" }] });
    expect(
      (await call("docx_find", { query: "Term", caseSensitive: null }))
        .structuredContent
    ).toMatchObject({ total: 3, matches: [{ text: "Term" }, { text: "term" }, { text: "term" }] });
    expect(await text("docx_find", { query: "indemnity" })).toBe(
      'No match for "indemnity". Try a shorter or differently worded query.'
    );
    expect((await call("docx_find", {})).isError).toBe(true);
    expect((await call("docx_find", { query: "" })).isError).toBe(true);
  });
});

describe("docx_edit", () => {
  it("reports applied, added, removed and refused blocks in the same batch", async () => {
    const { call, model, store, tag } = await open();
    const result = await call("docx_edit", { ops: [
      { op: "setParagraphStyle", block: `${tag}/0`, heading: 1 },
      { op: "setText", block: `${tag}/4/row/1/cell/1/0`, text: "£500" },
      { op: "insertParagraphs", after: `${tag}/3`, paragraphs: [{ text: "Fees", heading: 2 }] },
      { op: "deleteBlock", block: `${tag}/6` },
      { op: "setText", block: `${tag}/2`, text: "Locked" },
      { op: "replaceText", block: `${tag}/3`, find: "missing", replace: "new" },
    ] });
    expect(result.isError).toBeUndefined();
    const added = idAt(store.getModel(), 4);
    const short = `${tag}/${added}`;
    expect(result.structuredContent).toMatchObject({
      revision: 1, applied: true,
      results: [
        { index: 0, changed: [`${tag}/0`] },
        { index: 1, changed: [`${tag}/4/row/1/cell/1/0`] },
        { index: 2, created: [short] },
        { index: 3, removed: [`${tag}/6`] },
      ],
      refused: [
        { index: 4, code: "protected_content", protected: ["trackedChange"] },
        { index: 5, code: "text_not_found" },
      ],
      touched: [
        { block: idAt(model, 0), change: "changed" },
        { block: `${idAt(model, 4)}/row/1/cell/1/0`, change: "changed" },
        { block: added, change: "created" },
        { block: idAt(model, 6), change: "removed" },
      ],
    });
    const report = result.content[0]!.text;
    for (const snippet of ["Applied 4 of 6 edits", "would remove tracked changes", "£500", `[${short} h2] Fees`, `Deleted ${tag}/6`]) {
      expect(report).toContain(snippet);
    }
    const followUp = await call("docx_edit", { ops: [{ op: "setText", block: short, text: "Updated fees" }] });
    expect(followUp.content[0]!.text).toContain(`[${short} h2] Updated fees`);
    expect(store.undo()).toBe(true);
    expect(store.undo()).toBe(true);
    expect(store.getModel()).toBe(model);
  });

  it("returns an error without an undo step when every edit is refused", async () => {
    const { call, model, store, tag } = await open();
    const ops = [
      { op: "setText", block: `${tag}/2`, text: "Locked" },
      { op: "deleteBlock", block: `${tag}/42` },
    ];
    for (const batch of [ops.slice(0, 1), ops]) {
      const result = await call("docx_edit", { ops: batch });
      expect(result.isError).toBe(true);
      expect(result.structuredContent!.refused).toHaveLength(batch.length);
      expect(result.content[0]!.text).toContain("nothing changed");
    }
    const unchanged = { op: "setText", block: `${tag}/0`, text: "Service Agreement" };
    const mixed = await call("docx_edit", { ops: [unchanged, ops[1]] });
    expect(mixed.isError).toBeUndefined();
    expect(mixed.content[0]!.text).toContain("The rest changed nothing");
    expect(store.getModel()).toBe(model);
    expect(store.canUndo()).toBe(false);
  });

  it("lets a later edit build on an earlier one, and shows each block once", async () => {
    const { text, session, tag } = await open();
    const report = await text("docx_edit", {
      ops: [
        { op: "replaceText", block: `${tag}/0`, find: "Service", replace: "Master" },
        { op: "insertParagraphs", before: `${tag}/0`, paragraphs: [{ text: "DRAFT", heading: 0 }] },
        { op: "replaceText", block: `${tag}/0`, find: "Master Agreement", replace: "Master Services Agreement" },
      ],
    });
    const draft = idAt(session.getModel(), 0);

    expect(report).toBe(
      [
        "Applied 3 edits. These blocks now read:",
        `[${tag}/0] Master Services Agreement`,
        "Added at the start of the document:",
        `[${tag}/${draft}] DRAFT`,
      ].join("\n")
    );

    // An edit that had nothing to change is named, so that every edit in the
    // call is accounted for.
    expect(
      await text("docx_edit", {
        ops: [
          { op: "setParagraphStyle", block: `${tag}/0`, align: "center" },
          { op: "replaceText", block: `${tag}/0`, find: "Master", replace: "Master" },
          { op: "deleteBlock", block: `${tag}/${draft}` },
        ],
      })
    ).toBe(
      [
        "Applied 3 edits.",
        "Edit 2 changed nothing: the document already reads that way.",
        "These blocks now read:",
        `[${tag}/0] Master Services Agreement`,
        `Deleted ${tag}/${draft}.`,
      ].join("\n")
    );
    // Heading 0 on a new paragraph means body text, as it does for a style.
    const added = session.getModel().nodes[0]!;
    expect(added.type === "paragraph" && added.style?.headingLevel).toBeFalsy();
  });

  it("explains each kind of refusal in words the model can act on", async () => {
    const { text, tag, kit } = await open();
    const refusal = (op: Record<string, unknown>) =>
      text("docx_edit", { ops: [op] });

    expect(
      await refusal({ op: "replaceText", block: `${tag}/3`, find: "12 months", replace: "a year" })
    ).toContain("occurrence");
    expect(
      await refusal({ op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" })
    ).toContain("would remove tracked changes from the document");
    expect(await refusal({ op: "setText", block: `${tag}/4`, text: "x" })).toContain(
      "is a table. Name a paragraph inside one of its cells"
    );
    expect(
      await refusal({
        op: "deleteBlock",
        block: `${tag}/4/row/0/cell/0/0`,
      })
    ).toContain("Keep a final paragraph inside a table cell");
    const schema = kit.tools.find(tool => tool.name === "docx_edit")!.inputSchema;
    const operations = schema.properties!.ops!.items!.properties!.op!.enum!;
    expect(await refusal({ op: "bold", block: `${tag}/1` })).toContain(
      `Unknown op "bold". Use one of ${operations.join(", ")}.`
    );
    expect(await refusal({ op: "deleteBlock", block: `${tag}/42` })).toContain(
      "Ids come from the read and find tools"
    );
  });

  it("reads null as a field that was left out, and heading 0 as body text", async () => {
    const { call, session, tag } = await open();
    const made = await call("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block: `${tag}/0`,
          find: "Service",
          replace: "Master",
          occurrence: null,
          text: null,
          after: null,
          before: null,
          paragraphs: null,
          heading: null,
          align: null,
        },
        { op: "setParagraphStyle", block: `${tag}/0`, heading: 3, align: null },
      ],
    });
    expect(made.isError).toBeUndefined();
    const heading = () => {
      const node = session.getModel().nodes[0]!;
      if (node.type !== "paragraph") throw new Error("Expected a paragraph");
      return node.style?.headingLevel;
    };
    expect(bodyTexts(session.getModel())[0]).toBe("Master Agreement");
    expect(heading()).toBe(3);

    await call("docx_edit", {
      ops: [{ op: "setParagraphStyle", block: `${tag}/0`, heading: 0 }],
    });
    expect(heading()).toBeUndefined();
  });

  it("rejects input that is not a list of edits", async () => {
    const { call } = await open();
    for (const input of [undefined, "edit", { ops: "all" }, { ops: [] }]) {
      expect((await call("docx_edit", input)).isError).toBe(true);
    }
  });

  it("says when an edit changes nothing", async () => {
    const { call, store, tag } = await open();
    const result = await call("docx_edit", {
      ops: [{ op: "replaceText", block: `${tag}/1`, find: "Acme Ltd", replace: "Acme Ltd" }],
    });
    expect(result.isError).toBeUndefined();
    expect(result.content[0]!.text).toBe(
      "Nothing changed: the document already reads that way."
    );
    expect(store.canUndo()).toBe(false);
  });

  it("can be worked out on no store, with the same outcome and report", async () => {
    const { call, session, pkg, tag } = await open();
    const before = session.getModel();
    const input = {
      ops: [
        { op: "replaceText", block: `${tag}/1`, find: "Acme Ltd", replace: "Acme Group" },
        // Pinned ids, so that both runs name the new block alike.
        { op: "insertParagraphs", after: `${tag}/0`, paragraphs: [{ text: "DRAFT" }], ids: ["draft-1"] },
        // Refused: the paragraph holds a tracked change.
        { op: "setText", block: `${tag}/2`, text: "1. Duration" },
      ],
    };

    const worked = runDocxEdit(before, input);
    expect(session.getModel()).toBe(before);
    expect(worked.result.content[0]!.text).toContain("Applied 2 of 3 edits.");

    const made = await call("docx_edit", input);
    expect(worked.result.content).toEqual(made.content);
    expect(worked.result.isError).toBe(made.isError);
    const { revision, ...rest } = made.structuredContent!;
    expect(revision).toBe(session.getRevision());
    expect(worked.result.structuredContent).toEqual(rest);
    expect(await savedBody(worked.model, pkg)).toBe(
      await savedBody(session.getModel(), pkg)
    );
  });

  it("can be worked out on no store for input it turns away, or under a loss policy", async () => {
    const { call, model, tag } = await open();
    for (const input of [undefined, { ops: [] }]) {
      const worked = runDocxEdit(model, input);
      expect(worked.model).toBe(model);
      expect(worked.result).toEqual(await call("docx_edit", input));
    }

    const tracked = { ops: [{ op: "setText", block: `${tag}/2`, text: "1. Duration" }] };
    const refused = runDocxEdit(model, tracked);
    expect(refused.model).toBe(model);
    expect(refused.result.isError).toBe(true);
    const allowed = runDocxEdit(model, tracked, { allowLoss: ["trackedChange"] });
    expect(bodyTexts(allowed.model)[2]).toBe("1. Duration");
    expect(allowed.result.structuredContent).toMatchObject({ applied: true });
  });

});

describe("proposing edits", () => {
  it("collects them for the user and leaves the document alone", async () => {
    const proposals: DocxProposal[] = [];
    const { call, text, kit, session, model, tag } = await open(CONTRACT, {
      edits: "propose",
      onProposal: (proposal) => proposals.push(proposal),
    });
    expect(kit.tools[2]!.title).toBe("Propose edits");
    expect(kit.instructions).toContain("Your edits are proposals");
    expect(kit.getProposal()).toBeUndefined();

    const proposed = await call("docx_edit", {
      ops: [{ op: "replaceText", block: `${tag}/0`, find: "Service", replace: "Master" }],
    });
    expect(proposed.content[0]!.text).toBe(
      [
        "Proposed 1 edit. Nothing has changed yet: the user decides whether to keep them. With them, these blocks would read:",
        `[${tag}/0] Master Agreement`,
      ].join("\n")
    );
    expect(proposed.structuredContent).toMatchObject({ proposed: true });
    expect(session.getModel()).toBe(model);

    // The assistant reads the document with its own proposals in place, and
    // builds on them.
    expect(await text("docx_read", {})).toContain(`[${tag}/0] Master Agreement`);
    expect(await text("docx_find", { query: "master" })).toContain(`[${tag}/0]`);
    await call("docx_edit", {
      ops: [{ op: "replaceText", block: `${tag}/0`, find: "Master", replace: "Main" }],
    });

    const proposal = kit.getProposal()!;
    expect(proposals).toEqual([proposal, proposal]);
    expect(proposal.ops).toHaveLength(2);
    expect(proposal.touched).toEqual([idAt(model, 0)]);
    expect(session.getModel()).toBe(model);

    expect(proposal.accept().ok).toBe(true);
    expect(bodyTexts(session.getModel())[0]).toBe("Main Agreement");
    expect(kit.getProposal()).toBeUndefined();

    // The next edit starts a fresh proposal.
    await call("docx_edit", {
      ops: [{ op: "deleteBlock", block: `${tag}/6` }],
    });
    expect(kit.getProposal()).not.toBe(proposal);
    expect(kit.getProposal()!.ops).toHaveLength(1);
  });

  it("refuses a proposal the document would refuse", async () => {
    const { call, kit, tag } = await open(CONTRACT, { edits: "propose" });
    const result = await call("docx_edit", {
      ops: [{ op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" }],
    });
    expect(result.isError).toBe(true);
    expect(result.content[0]!.text).toContain("would remove tracked changes");
    expect(kit.getProposal()).toBeUndefined();
  });

  it("proposes the edits it can and leaves the refused ones out", async () => {
    const { call, kit, session, model, tag } = await open(CONTRACT, {
      edits: "propose",
    });
    const result = await call("docx_edit", {
      ops: [
        { op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" },
        { op: "deleteBlock", block: `${tag}/6` },
        { op: "insertParagraphs", after: `${tag}/3`, paragraphs: [{ text: "2. Fees" }] },
      ],
    });

    expect(result.isError).toBeUndefined();
    const proposal = kit.getProposal()!;
    const added = idAt(proposal.preview, 4);
    expect(result.content[0]!.text).toBe(
      [
        "Proposed 2 of 3 edits. Nothing has changed yet: the user decides whether to keep them. One was refused and is not in the document:",
        `- Edit 1: Changing ${tag}/2 would remove tracked changes from the document. This edit overlaps a pending insertion. Leave the original block intact and tell the user which edit needs review.`,
        "With them, these blocks would read:",
        `Would delete ${tag}/6.`,
        `Would be added after ${tag}/3:`,
        `[${tag}/${added}] 2. Fees`,
      ].join("\n")
    );
    expect(session.getModel()).toBe(model);

    expect(proposal.ops.map(op => op.op)).toEqual(["deleteBlock", "insertParagraphs"]);
    expect(proposal.accept().ok).toBe(true);
    expect(bodyTexts(session.getModel())[4]).toBe("2. Fees");
  });
});

describe("what the user is looking at", () => {
  it("is nothing without a viewer", async () => {
    const { kit } = await open();
    expect(kit.getContext()).toBeUndefined();
    expect(kit.instructions).not.toContain("selected");
  });

  it("is described with the ids and text an edit would use", async () => {
    const { model } = await loadDocx(CONTRACT);
    const tag = indexDocxBlocks(model).tag;
    let context: ReturnType<
      NonNullable<DocxDocumentStore["view"]>["getContext"]
    > = { visibleBlocks: [] };
    const store: DocxDocumentStore = {
      ...createDocxMemoryStore(model),
      view: {
        reveal: () => true,
        select: () => true,
        getContext: () => context,
      },
    };
    const kit = createDocxTools(createDocxSession(store));
    const at = (index: number) => idAt(model as DocModel, index);

    expect(kit.instructions).toContain("what they have selected");
    expect(kit.getContext()).toBeUndefined();

    context = {
      visibleBlocks: [at(0), at(1), at(2), at(3)],
      selection: {
        start: { block: at(3), offset: 43 },
        end: { block: at(3), offset: 52 },
      },
    };
    expect(kit.getContext()).toBe(
      [
        "The user has selected this text:",
        `[${tag}/3] "12 months" (occurrence 2 in the block)`,
        `On the user's screen: blocks ${tag}/0 to ${tag}/3.`,
      ].join("\n")
    );

    context = {
      visibleBlocks: [at(5)],
      selection: {
        start: { block: at(5), offset: 2 },
        end: { block: at(5), offset: 2 },
      },
    };
    expect(kit.getContext()).toBe(
      [
        `The user's cursor is in block ${tag}/5.`,
        `On the user's screen: block ${tag}/5.`,
      ].join("\n")
    );
  });
});

describe("a whole turn, the way a harness runs it", () => {
  it("reads, edits from what it read, and saves a file Word content survives in", async () => {
    const { kit, session, pkg } = await open();
    // All a harness needs: the list for the model, and one function to run
    // whatever the model calls.
    const { tools } = listAgentTools(kit.tools);
    const run = (name: string, input: unknown) =>
      callAgentTool(kit.tools, name, input, { turnId: "turn-1" });
    expect(tools).toHaveLength(3);

    const found = await run("docx_find", { query: "renews for 12 months" });
    const match = (found.structuredContent as {
      matches: Array<{ block: string; text: string }>;
    }).matches[0]!;
    const edited = await run("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block: match.block,
          find: match.text,
          replace: "renews for 6 months",
        },
      ],
    });
    expect(edited.isError).toBeUndefined();

    const later = await reopen(session.getModel(), pkg);
    expect(bodyTexts(later.model)[3]).toBe(
      "The term is 12 months. The term renews for 6 months unless either party gives notice."
    );
    // The tracked change in the heading the edit did not touch is still in the file.
    const reread = await callAgentTool(
      createDocxTools(createDocxSession(createDocxMemoryStore(later.model))).tools,
      "docx_read",
      {}
    );
    expect(reread.content[0]!.text).toContain("pending-insertion] 1. Term");
  });
});

describe("document-wide tools", () => {
  const dataBase64 = "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==";
  const imageAssets = { logo: { dataBase64, contentType: "image/gif", alt: "Emblem" } };
  const imageOp = { op: "insertImage", block: "body/0", image: { assetId: "logo", widthPx: 120 } };
  const properties = (kit: ReturnType<typeof createDocxTools>) =>
    kit.tools.find(tool => tool.name === "docx_edit")!.inputSchema.properties!.ops!.items!.properties!;

  it("exposes enabled settings without leaking the assets or wider permissions to another turn", async () => {
    const { kit, call } = await open(p("Body"), {
      operations: ["resizeImage", "formatTableRows", "insertHtml"], imageAssets,
    });
    const fields = properties(kit);
    expect(Object.keys(fields).sort()).toEqual(["after", "before", "block", "image", "op", "range", "rich", "table"]);
    expect(Object.keys(fields.image.properties!).sort()).toEqual(["heightPx", "index", "widthPx"]);
    expect(fields.table.properties).toHaveProperty("isHeader");
    expect(fields.table.properties).not.toHaveProperty("widthTwips");
    expect(Object.keys(fields.rich.properties!)).toEqual(["html"]);
    expect((await call("docx_edit", { ops: [imageOp] })).isError).toBe(true);
    const unrestricted = properties((await open(p("Body"))).kit);
    expect(unrestricted.image.properties).not.toHaveProperty("assetId");
    expect(unrestricted.image.properties).toHaveProperty("dataBase64");
    expect(unrestricted.table.properties).toHaveProperty("widthTwips");
    expect(unrestricted.rich.properties).toHaveProperty("ooxml");
    expect(Object.keys(unrestricted.note.properties!).sort()).toEqual(["id", "kind", "position"]);
    const move = properties((await open(p("Body"), { operations: ["moveImage", "deleteNote"] })).kit);
    expect(move.next).toEqual({ type: "string" });
    expect(move.image.properties).not.toHaveProperty("dataBase64");
    expect(Object.keys(move.note.properties!).sort()).toEqual(["id", "kind"]);
  });

  it("resolves only host-provided IDs, rejects conflicting sources and keeps valid sibling edits", async () => {
    const { kit, call, session, pkg } = await open(p("Body"), { imageAssets });
    expect(properties(kit).image.properties!.assetId.enum).toEqual(["logo"]);
    expect(JSON.stringify(listAgentTools(kit.tools))).not.toContain(dataBase64);
    const result = await call("docx_edit", { ops: [
      { ...imageOp, image: { assetId: "toString" } },
      { ...imageOp, image: { assetId: "logo", dataBase64 } },
      imageOp,
    ] });
    expect(result.structuredContent?.refused).toMatchObject([{ index: 0 }, { index: 1 }]);
    expect(result.structuredContent?.results).toMatchObject([{ op: "insertImage" }]);
    expect(JSON.stringify(result)).not.toContain(dataBase64);
    expect(imageOp.image).toEqual({ assetId: "logo", widthPx: 120 });
    const read = await call("docx_read", { formatting: true });
    expect(JSON.stringify(read)).not.toContain(dataBase64);
    expect(read.structuredContent?.blocks).toMatchObject([{
      pictures: [{ index: 1, widthPx: 120, heightPx: 80, alt: "Emblem" }],
    }]);
    const saved = await reopen(session.getModel(), pkg);
    expect(saved.pkg.binaryAssets.size).toBe(1);
  });

  it("previews a supplied picture without exposing the bytes or writing it before approval", async () => {
    const { kit, call, session, pkg } = await open(p("Body"), { edits: "propose", imageAssets });
    const result = await call("docx_edit", { ops: [imageOp] });
    expect(result.structuredContent).toMatchObject({ proposed: true, requiresAcceptance: true });
    expect(result.content[0]!.text).toContain("until accepted");
    expect(JSON.stringify(result)).not.toContain(dataBase64);
    const preview = await call("docx_read", { formatting: true });
    expect(preview.structuredContent?.blocks).toMatchObject([{ pictures: [{ alt: "Emblem" }] }]);
    expect((await reopen(session.getModel(), pkg)).pkg.binaryAssets.size).toBe(0);
    expect(kit.getProposal()?.accept().ok).toBe(true);
    expect((await reopen(session.getModel(), pkg)).pkg.binaryAssets.size).toBe(1);
    expect(session.undo()).toBe(true);
    expect((await reopen(session.getModel(), pkg)).pkg.binaryAssets.size).toBe(0);
  });

  it("lists paragraph styles with dedicated cursors and no internal formatting metadata", async () => {
    const { model } = await loadDocx(p("Body"));
    model.metadata.paragraphStyles = [
      { id: "base", name: "Body", align: "center" }, { id: "quote", name: "Quotation", basedOnId: "base" },
    ];
    const { tools } = createDocxTools(createDocxSession(createDocxMemoryStore(model)));
    const read = (input: unknown) => callAgentTool(tools, "docx_read", input);
    const first = await read({ styles: true, limit: 1 });
    expect(first.structuredContent).toEqual({ styles: [{ id: "base", name: "Body" }], next: "styles:1" });
    const next = await read({ styles: true, from: first.structuredContent?.next });
    expect(next.structuredContent).toEqual({ styles: [{ id: "quote", name: "Quotation" }] });
    for (const from of ["layout:0", "styles:2", "comment:0:0"])
      expect((await read({ styles: true, from })).isError).toBe(true);
  });

  it("paginates headers and edits a match without touching identical body text", async () => {
    const { call, session } = await open(p("Same"));
    const header = { type: "header" };
    const setup = await call("docx_edit", { ops: [
      { op: "setHeaderFooter", headerFooter: header, text: "Same" },
      { op: "setHeaderFooter", headerFooter: { ...header, action: "append" }, text: "Next" },
    ] });
    expect(setup.structuredContent?.refused).toEqual([]);
    const first = await call("docx_read", { story: "header", limit: 1 });
    expect(first.structuredContent?.blocks).toMatchObject([{ text: "Same", story: "header", section: 1 }]);
    expect(first.content[0]!.text).toContain('story: "header"');
    const second = await call("docx_read", { story: "header", from: first.structuredContent?.next });
    expect(second.structuredContent?.blocks).toMatchObject([{ text: "Next" }]);
    const found = await call("docx_find", { story: "header", query: "Same" });
    expect(found.structuredContent?.matches).toMatchObject([{ story: "header", text: "Same" }]);
    const [{ block }] = found.structuredContent?.matches as Array<{ block: string }>;
    const edit = await call("docx_edit", { ops: [{ op: "setText", block, text: "Different" }] });
    expect(edit.content[0]!.text).toContain("Different");
    expect(bodyTexts(session.getModel())).toEqual(["Same"]);
    expect((await call("docx_find", { story: "all", query: "Same" })).structuredContent?.total).toBe(1);
    for (const input of [{ story: "unknown" }, { story: "header", page: 1 },
      { story: "all", comments: true }, { revisions: true, pageSetup: true }, { revisions: 1 }])
      expect((await call("docx_read", input)).isError).toBe(true);
    expect((await call("docx_find", { query: "Same", story: [] })).isError).toBe(true);
  });

  it("streams non-body text and rolls back interrupted previews in the same story", async () => {
    const { call, store, session } = await open(p("Body"));
    await call("docx_edit", { ops: [
      { op: "setHeaderFooter", headerFooter: { type: "footer" }, text: "Old" },
    ] });
    const read = await call("docx_read", { story: "footer" });
    const [{ id: block }] = read.structuredContent?.blocks as { id: string }[];
    const arrivals: string[] = [];
    const agent = createDocxAgent(store, {
      streaming: true, onStreamText: part => arrivals.push(part.text),
    });
    const stream = agent.stream!;
    const input = { ops: [{ op: "setText", block, text: "New footer text" }] };
    stream.handle({ type: "tool-start", id: "a", name: "docx_edit" });
    stream.handle({ type: "tool-input", id: "a", input });
    stream.flush();
    expect(arrivals.join("")).toBe("New footer text");
    expect(bodyTexts(session.getModel())).toEqual(["Body"]);
    const footer = () => call("docx_read", { story: "footer" });
    expect((await footer()).structuredContent?.blocks).toMatchObject([{ text: "New footer text" }]);
    stream.handle({ type: "tool-abandoned", id: "a" });
    expect((await footer()).structuredContent?.blocks).toMatchObject([{ text: "Old" }]);
    stream.settle();
  });

  it("discovers tracked changes by revision ID and pages through them without splitting Unicode", async () => {
    const text = "X🙂YZ";
    const body = '<w:p><w:ins w:id="42" w:author="A"><w:r><w:t>' + text + '</w:t></w:r></w:ins></w:p>';
    const { call } = await open(body, { readLimit: 2 });
    const read = (from?: unknown) => call("docx_read", { revisions: true, from });
    const first = await read();
    const [entry] = first.structuredContent?.revisions as { id: string; text: string }[];
    expect(entry).toMatchObject({ text: "X", author: "A", kind: "insertion", scope: "text" });
    expect(entry.id).toBeTruthy();
    const second = await read(first.structuredContent?.next);
    expect(second.structuredContent?.revisions).toMatchObject([{ id: entry.id, text: "🙂" }]);
    const third = await read(second.structuredContent?.next);
    expect(third.structuredContent?.revisions).toMatchObject([{ id: entry.id, text: "YZ" }]);
    expect(third.structuredContent?.next).toBeUndefined();
    for (const from of ["revision:0:2", "comment:0:0", "revision:1:0"])
      expect((await read(from)).isError).toBe(true);
    const reviewed = await call("docx_edit", { ops: [
      { op: "review", review: { action: "accept", revisionId: entry.id } },
    ] });
    expect(reviewed.structuredContent?.refused).toEqual([]);
    expect((await read()).structuredContent?.total).toBe(0);
  });

  it("uses the same footer IDs for tracked changes, reads and edits", async () => {
    const { call, store } = await open(p("Body"));
    await call("docx_edit", { ops: [
      { op: "setHeaderFooter", headerFooter: { type: "footer" }, text: "Old" },
    ] });
    const read = await call("docx_read", { story: "footer" });
    const [{ id: block }] = read.structuredContent?.blocks as { id: string }[];
    const tracked = createDocxAgent(store, { trackChanges: true });
    const edit = await tracked.callTool("docx_edit", { ops: [{ op: "setText", block, text: "New" }] });
    expect(edit.structuredContent?.refused).toEqual([]);
    const result = await tracked.callTool("docx_read", { revisions: true });
    expect(result.structuredContent?.revisions).toEqual(expect.arrayContaining([
      expect.objectContaining({ block, story: "footer", section: 1, kind: "insertion", text: "New" }),
    ]));
  });

  it("shows the current author's tracked edits and attributes replies to the host's author", async () => {
    const { call, kit } = await open(p("First"), { commentAuthor: "Host" }, { trackChanges: { author: "Writer" } });
    const write = (op: Record<string, unknown>) => call("docx_edit", { ops: [op] });
    expect((await write({ op: "setText", block: "body/0", text: "Second" })).isError).toBeFalsy();
    const revisions = await call("docx_read", { revisions: true });
    expect(revisions.structuredContent?.revisions).toEqual(expect.arrayContaining([
      expect.objectContaining({ text: "Second", kind: "insertion", author: "Writer" }),
    ]));
    expect(properties(kit)).not.toHaveProperty("author");
    expect((await write({ op: "addComment", block: "body/0", text: "Feedback" })).isError).toBeFalsy();
    const comments = () => call("docx_read", { comments: true });
    const [comment] = (await comments()).structuredContent?.comments as { id: number }[];
    const reply = await write({
      op: "review", review: { action: "reply", commentId: comment.id }, text: "Done", author: "Spoofed",
    });
    expect(reply.structuredContent?.refused).toEqual([]);
    expect((await comments()).structuredContent?.comments).toMatchObject([
      { text: "Feedback", author: "Host" }, { text: "Done", parentId: comment.id, author: "Host" },
    ]);
  });
});
