import { describe, expect, it } from "vitest";
import {
  callAgentTool,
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
    callAgentTool(
      kit.tools,
      name,
      input,
      turnId === undefined ? undefined : { turnId }
    );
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

    expect(listed.tools.map((tool) => tool.name)).toEqual([
      "docx_read",
      "docx_find",
      "docx_edit",
    ]);
    expect(JSON.parse(JSON.stringify(listed))).toEqual(listed);
    for (const tool of listed.tools) {
      expect(tool).not.toHaveProperty("execute");
      expect(tool.description.length).toBeGreaterThan(40);
      expect(tool.inputSchema.type).toBe("object");
    }
    expect(listed.tools[0]!.annotations).toEqual({
      readOnlyHint: true,
      idempotentHint: true,
    });
    expect(listed.tools[2]!.annotations).toEqual({
      readOnlyHint: false,
      destructiveHint: true,
    });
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

  it("answers a call to a missing or failing tool instead of throwing", async () => {
    const { kit } = await open();
    const missing = await callAgentTool(kit.tools, "docx_format", {});
    expect(missing.isError).toBe(true);
    expect(missing.content[0]!.text).toContain("docx_read, docx_find, docx_edit");

    const broken: AgentTool = {
      name: "broken",
      description: "Always fails.",
      inputSchema: { type: "object" },
      execute: async () => {
        throw new Error("disk on fire");
      },
    };
    const failed = await callAgentTool([broken], "broken", {});
    expect(failed.isError).toBe(true);
    expect(failed.content[0]!.text).toContain("disk on fire");
  });

  it("hands the tool the call's turn and id", async () => {
    const seen: unknown[] = [];
    const echo: AgentTool = {
      name: "echo",
      description: "Says what it was called with.",
      inputSchema: { type: "object" },
      execute: async (_input, context) => {
        seen.push(context);
        return { content: [{ type: "text", text: "ok" }] };
      },
    };
    await callAgentTool([echo], "echo", {}, { turnId: "turn-1", toolCallId: "toolu_1" });
    expect(seen).toEqual([{ turnId: "turn-1", toolCallId: "toolu_1" }]);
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
    const { text, call, tag } = await open();

    expect(await text("docx_read", {})).toBe(
      [
        `[${tag}/0] Service Agreement`,
        `[${tag}/1] This Agreement is made between Acme Ltd (“Supplier”) and Birch plc (“Customer”).`,
        `[${tag}/2 locked:trackedChange] 1. Term`,
        `[${tag}/3] The term is 12 months. The term renews for 12 months unless either party gives notice.`,
        `[${tag}/4 table 2x2]`,
        `  r1c1 [${tag}/4/row/0/cell/0/0] Fee`,
        `  r1c2 [${tag}/4/row/0/cell/1/0] Amount`,
        `  r2c1 [${tag}/4/row/1/cell/0/0] Setup`,
        `  r2c2 [${tag}/4/row/1/cell/1/0 empty]`,
        `[${tag}/5] Line one`,
        "line two",
        `[${tag}/6 empty]`,
      ].join("\n")
    );

    const structured = (await call("docx_read", null)).structuredContent as {
      blocks: Array<Record<string, unknown>>;
      total: number;
      next?: string;
    };
    // Seven paragraphs and tables in the body; the four cell paragraphs are
    // listed as blocks but not counted.
    expect(structured.total).toBe(7);
    expect(structured.blocks).toHaveLength(11);
    expect(structured.next).toBeUndefined();
    expect(structured.blocks[2]).toEqual({
      id: `${tag}/2`,
      type: "paragraph",
      text: "1. Term",
      locked: ["trackedChange"],
    });
    expect(structured.blocks[4]).toEqual({
      id: `${tag}/4`,
      type: "table",
      rows: 2,
      columns: 2,
    });
    expect(structured.blocks[8]).toEqual({
      id: `${tag}/4/row/1/cell/1/0`,
      type: "paragraph",
      text: "",
      cell: { table: `${tag}/4`, row: 2, column: 2 },
    });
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

  it("marks a block locked exactly when the session would refuse to edit it", async () => {
    const edit = { op: "setText", text: "1. Duration" };

    const strict = await open();
    expect(await strict.text("docx_read", {})).toContain(
      `[${strict.tag}/2 locked:trackedChange] 1. Term`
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
  it("applies a batch and shows how the changed blocks read now", async () => {
    const { call, session, model, tag } = await open();
    const result = await call("docx_edit", {
      ops: [
        { op: "setParagraphStyle", block: `${tag}/0`, heading: 1, align: "center" },
        {
          op: "replaceText",
          block: `${tag}/3`,
          find: "12 months",
          replace: "24 months",
          occurrence: 1,
        },
        { op: "setText", block: `${tag}/4/row/1/cell/1/0`, text: "£500" },
        {
          op: "insertParagraphs",
          after: `${tag}/3`,
          paragraphs: [
            { text: "2. Fees", heading: 2 },
            { text: "Fees are set out below." },
          ],
        },
        { op: "deleteBlock", block: `${tag}/6` },
      ],
    });

    expect(result.isError).toBeUndefined();
    const [firstNew, secondNew] = [4, 5].map((at) =>
      idAt(session.getModel(), at)
    );
    expect(result.content[0]!.text).toBe(
      [
        "Applied 5 edits. These blocks now read:",
        `[${tag}/0 h1] Service Agreement`,
        `[${tag}/3] The term is 24 months. The term renews for 12 months unless either party gives notice.`,
        `r2c2 [${tag}/4/row/1/cell/1/0] £500`,
        `Added after ${tag}/3:`,
        `[${tag}/${firstNew} h2] 2. Fees`,
        `[${tag}/${secondNew}] Fees are set out below.`,
        `Deleted ${tag}/6.`,
      ].join("\n")
    );
    expect(result.structuredContent).toMatchObject({
      applied: true,
      revision: 1,
      results: [
        { index: 0, op: "setParagraphStyle", changed: [`${tag}/0`] },
        { index: 1, op: "replaceText", changed: [`${tag}/3`] },
        { index: 2, op: "setText", changed: [`${tag}/4/row/1/cell/1/0`] },
        {
          index: 3,
          op: "insertParagraphs",
          created: [`${tag}/${firstNew}`, `${tag}/${secondNew}`],
        },
        { index: 4, op: "deleteBlock", removed: [`${tag}/6`] },
      ],
      refused: [],
      // The same outcome for the app, by the ids the session and store use.
      touched: [
        { block: idAt(model, 0), change: "changed" },
        { block: idAt(model, 3), change: "changed" },
        { block: `${idAt(model, 4)}/row/1/cell/1/0`, change: "changed" },
        { block: firstNew, change: "created" },
        { block: secondNew, change: "created" },
        { block: idAt(model, 6), change: "removed" },
      ],
    });
    expect(bodyTexts(session.getModel())).toEqual([
      "Service Agreement",
      bodyTexts(model)[1],
      "1. Term",
      "The term is 24 months. The term renews for 12 months unless either party gives notice.",
      "2. Fees",
      "Fees are set out below.",
      "<table>",
      "Line one\nline two",
    ]);

    // The new blocks can be named in the next call by the ids just shown.
    const followUp = await call("docx_edit", {
      ops: [
        {
          op: "replaceText",
          block: `${tag}/${secondNew}`,
          find: "below",
          replace: "in the table below",
        },
      ],
    });
    expect(followUp.content[0]!.text).toBe(
      [
        "Applied 1 edit. These blocks now read:",
        `[${tag}/${secondNew}] Fees are set out in the table below.`,
      ].join("\n")
    );
  });

  it("makes the edits it can and says which were refused, and why", async () => {
    const { call, session, store, tag } = await open();
    const result = await call(
      "docx_edit",
      {
        ops: [
          { op: "setText", block: `${tag}/0`, text: "Master Agreement" },
          { op: "replaceText", block: `${tag}/3`, find: "twelve months", replace: "a year" },
          { op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" },
          { op: "replaceText", block: `${tag}/1`, find: "Birch plc", replace: "Birch Group plc" },
        ],
      },
      "turn-1"
    );

    // Two of the four went in: the result is not an error, and it says so.
    expect(result.isError).toBeUndefined();
    expect(result.content[0]!.text).toBe(
      [
        "Applied 2 of 4 edits. 2 were refused and are not in the document:",
        `- Edit 2: The text "twelve months" is not in ${tag}/3, whose text is now "The term is 12 months. The term renews for 12 months unless either party gives notice.". Quote from that.`,
        `- Edit 3: Changing ${tag}/2 would remove tracked changes from the document, so the edit was refused. Leave this block as it is, and tell the user it was not changed and why.`,
        "These blocks now read:",
        `[${tag}/0] Master Agreement`,
        `[${tag}/1] This Agreement is made between Acme Ltd (“Supplier”) and Birch Group plc (“Customer”).`,
      ].join("\n")
    );
    expect(result.structuredContent).toMatchObject({
      applied: true,
      results: [
        { index: 0, op: "setText", changed: [`${tag}/0`] },
        { index: 3, op: "replaceText", changed: [`${tag}/1`] },
      ],
      refused: [
        { index: 1, code: "text_not_found", block: `${tag}/3` },
        { index: 2, code: "protected_content", block: `${tag}/2`, protected: ["trackedChange"] },
      ],
    });
    expect(bodyTexts(session.getModel()).slice(0, 4)).toEqual([
      "Master Agreement",
      "This Agreement is made between Acme Ltd (“Supplier”) and Birch Group plc (“Customer”).",
      "1. Term",
      "The term is 12 months. The term renews for 12 months unless either party gives notice.",
    ]);

    // What went in is still one undo step.
    expect(session.undo()).toBe(true);
    expect(store.canUndo()).toBe(false);
  });

  it("renames a heading that holds a bookmark, and the bookmark stays", async () => {
    const heading =
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="4" w:name="_Toc42"/><w:r><w:t>1. Definitions</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>`;
    const { text, session, pkg, tag } = await open(heading + p("Body text."));

    // A table of contents points at this bookmark. The heading is not locked.
    expect((await text("docx_read", {})).split("\n")[0]).toBe(
      `[${tag}/0 h1] 1. Definitions`
    );
    expect(
      await text("docx_edit", {
        ops: [
          {
            op: "replaceText",
            block: `${tag}/0`,
            find: "Definitions",
            replace: "Definitions and interpretation",
          },
        ],
      })
    ).toBe(
      [
        "Applied 1 edit. These blocks now read:",
        `[${tag}/0 h1] 1. Definitions and interpretation`,
      ].join("\n")
    );
    expect(await savedBody(session.getModel(), pkg)).toContain(
      `<w:bookmarkStart w:id="4" w:name="_Toc42"/><w:r><w:t>1. Definitions and interpretation</w:t></w:r><w:bookmarkEnd w:id="4"/>`
    );
  });

  it("is an error only when none of the edits could be made", async () => {
    const { call, session, model, store, tag } = await open();
    const one = await call("docx_edit", {
      ops: [{ op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" }],
    });
    expect(one.isError).toBe(true);
    expect(one.content[0]!.text).toBe(
      `The edit was refused, so nothing changed. Changing ${tag}/2 would remove tracked changes from the document, so the edit was refused. Leave this block as it is, and tell the user it was not changed and why.`
    );

    const both = await call("docx_edit", {
      ops: [
        { op: "replaceText", block: `${tag}/2`, find: "Term", replace: "Duration" },
        { op: "deleteBlock", block: `${tag}/42` },
      ],
    });
    expect(both.isError).toBe(true);
    expect(both.content[0]!.text.split("\n")).toEqual([
      "All 2 edits were refused, so nothing changed:",
      expect.stringContaining(`- Edit 1: Changing ${tag}/2 would remove tracked changes`),
      expect.stringContaining(`- Edit 2: No block has the id "${tag}/42".`),
    ]);
    expect(both.structuredContent).toMatchObject({
      refused: [{ index: 0 }, { index: 1, code: "block_not_found" }],
    });
    expect(session.getModel()).toBe(model);
    expect(store.canUndo()).toBe(false);

    // An edit that changes nothing beside one that is refused.
    const mixed = await call("docx_edit", {
      ops: [
        { op: "replaceText", block: `${tag}/1`, find: "Acme Ltd", replace: "Acme Ltd" },
        { op: "deleteBlock", block: `${tag}/42` },
      ],
    });
    expect(mixed.isError).toBeUndefined();
    expect(mixed.content[0]!.text.split("\n")).toEqual([
      "1 of 2 edits was refused:",
      expect.stringContaining("- Edit 2: No block has the id"),
      "The rest changed nothing: the document already reads that way.",
    ]);
    expect(session.getModel()).toBe(model);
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
    const { text, tag } = await open();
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
        op: "insertParagraphs",
        after: `${tag}/4/row/0/cell/0/0`,
        paragraphs: [{ text: "x" }],
      })
    ).toContain("cannot be added inside table cells yet");
    expect(await refusal({ op: "bold", block: `${tag}/1` })).toContain(
      'Unknown op "bold". Use one of replaceText, setText, insertParagraphs, deleteBlock, setParagraphStyle.'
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
    const first = () => session.getModel().nodes[0]!;
    expect(bodyTexts(session.getModel())[0]).toBe("Master Agreement");
    expect(first().type === "paragraph" && first().style?.headingLevel).toBe(3);

    await call("docx_edit", {
      ops: [{ op: "setParagraphStyle", block: `${tag}/0`, heading: 0 }],
    });
    const style = first().style as { headingLevel?: number } | undefined;
    expect(style?.headingLevel).toBeUndefined();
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

  it("makes one undo step of all the edits in a turn", async () => {
    const { call, session, model, tag } = await open();
    const edit = (find: string, replace: string, turnId: string) =>
      call(
        "docx_edit",
        { ops: [{ op: "replaceText", block: `${tag}/0`, find, replace }] },
        turnId
      );

    await edit("Service", "Master", "turn-1");
    await edit("Agreement", "Contract", "turn-1");
    await edit("Master", "Main", "turn-2");
    expect(bodyTexts(session.getModel())[0]).toBe("Main Contract");

    session.undo();
    expect(bodyTexts(session.getModel())[0]).toBe("Master Contract");
    session.undo();
    expect(session.getModel()).toBe(model);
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

  it("refuses an id from an earlier copy of the file", async () => {
    const first = await open();
    await first.call("docx_edit", {
      ops: [
        {
          op: "insertParagraphs",
          before: `${first.tag}/0`,
          paragraphs: [{ text: "DRAFT" }],
        },
      ],
    });
    const later = await reopen(first.session.getModel(), first.pkg);
    const session = createDocxSession(createDocxMemoryStore(later.model));
    const { tools } = createDocxTools(session);

    // In the saved file the title sits one place further down. Its old id
    // must not now delete the line above it.
    const result = await callAgentTool(tools, "docx_edit", {
      ops: [{ op: "deleteBlock", block: `${first.tag}/1` }],
    });
    expect(result.isError).toBe(true);
    expect(result.content[0]!.text).toContain(
      "It was given out for an earlier copy of this document"
    );
    expect(session.getModel()).toBe(later.model);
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
        `- Edit 1: Changing ${tag}/2 would remove tracked changes from the document, so the edit was refused. Leave this block as it is, and tell the user it was not changed and why.`,
        "With them, these blocks would read:",
        `Would delete ${tag}/6.`,
        `Would be added after ${tag}/3:`,
        `[${tag}/${added}] 2. Fees`,
      ].join("\n")
    );
    expect(session.getModel()).toBe(model);

    // Only what was taken up is in the proposal, and accepting it works.
    expect(proposal.ops.map((op) => op.op)).toEqual(["deleteBlock", "insertParagraphs"]);
    expect(proposal.accept().ok).toBe(true);
    expect(bodyTexts(session.getModel())).toEqual([
      "Service Agreement",
      bodyTexts(model)[1],
      "1. Term",
      bodyTexts(model)[3],
      "2. Fees",
      "<table>",
      "Line one\nline two",
    ]);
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
    expect(reread.content[0]!.text).toContain("locked:trackedChange] 1. Term");
  });
});
