import { describe, expect, it } from "vitest";
import {
  applyDocxOps,
  createDocxMemoryStore,
  createDocxReview,
  createDocxSession,
  readDocx,
  type DocxProtectedKind,
} from "@extend-ai/react-docx-agent";
import { updateParagraphText } from "@extend-ai/react-docx-editor-ops";
import {
  LANDSCAPE,
  PORTRAIT,
  W_NS,
  bodyTexts,
  loadDocx,
  p,
  reopen,
  savedBody,
  tabbed,
  type DocxParts,
} from "./agent-fixtures";

const COMMENTS: DocxParts = {
  parts: {
    "word/comments.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}"><w:comment w:id="0" w:author="A" w:date="2026-01-01T00:00:00Z" w:initials="A"><w:p><w:r><w:t>Check this</w:t></w:r></w:p></w:comment></w:comments>`,
  },
  relationships: [["rId1", "comments", "comments.xml"]],
  contentTypes: [["word/comments.xml", "comments"]],
};

const FOOTNOTES: DocxParts = {
  parts: {
    "word/footnotes.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="2"><w:p><w:r><w:t>A note</w:t></w:r></w:p></w:footnote></w:footnotes>`,
  },
  relationships: [["rId2", "footnotes", "footnotes.xml"]],
  contentTypes: [["word/footnotes.xml", "footnotes"]],
};

const DRAWING = `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="Picture 1" descr="Alt text"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="img.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;

const IMAGE: DocxParts = {
  relationships: [["rId9", "image", "media/img.png"]],
  defaults: [["png", "image/png"]],
  binary: {
    "word/media/img.png": Uint8Array.from(
      atob(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
      ),
      (char) => char.charCodeAt(0)
    ),
  },
};

interface Protected {
  name: string;
  /** A paragraph whose text contains the word "alpha". */
  paragraph: string;
  /** Markup that is in the file before the edit and should stay in it. */
  marker: string;
  kinds: DocxProtectedKind[];
  extra?: DocxParts;
  /**
   * True when the editor changes the text inside the paragraph's original
   * markup, which keeps this. See packages/editor-ops/src/source-text.ts.
   */
  kept?: boolean;
}

const PROTECTED: Protected[] = [
  {
    name: "a bookmark",
    paragraph: `<w:p><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Bookmark alpha text</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`,
    marker: 'w:name="_Toc1"',
    kinds: ["bookmark"],
    kept: true,
  },
  {
    name: "a comment",
    paragraph: `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Comment alpha text</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
    marker: "<w:commentReference",
    kinds: ["comment"],
    extra: COMMENTS,
    kept: true,
  },
  {
    name: "a tracked insertion",
    paragraph: `<w:p><w:r><w:t xml:space="preserve">Revision alpha </w:t></w:r><w:ins w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>`,
    marker: "<w:ins ",
    kinds: ["trackedChange"],
  },
  {
    name: "a tracked deletion",
    paragraph: `<w:p><w:r><w:t xml:space="preserve">Deletion alpha </w:t></w:r><w:del w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del></w:p>`,
    marker: "<w:del ",
    kinds: ["trackedChange"],
  },
  {
    name: "a content control",
    paragraph: `<w:p><w:r><w:t xml:space="preserve">Control alpha </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/></w:sdtPr><w:sdtContent><w:r><w:t>value</w:t></w:r></w:sdtContent></w:sdt></w:p>`,
    marker: "<w:sdt>",
    kinds: ["contentControl"],
  },
  {
    name: "a field",
    paragraph: `<w:p><w:r><w:t xml:space="preserve">Field alpha </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
    marker: "<w:instrText",
    kinds: ["field"],
  },
  {
    name: "a page break",
    paragraph: `<w:p><w:r><w:t>Page alpha</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>after</w:t></w:r></w:p>`,
    marker: 'w:type="page"',
    kinds: ["pageBreak"],
    kept: true,
  },
  {
    name: "an editing-permission range",
    paragraph: `<w:p><w:permStart w:id="9" w:edGrp="everyone"/><w:r><w:t>Perm alpha text</w:t></w:r><w:permEnd w:id="9"/></w:p>`,
    marker: "<w:permStart",
    kinds: ["permission"],
    kept: true,
  },
  {
    name: "a section break on a paragraph that cannot be patched",
    paragraph: tabbed("Break alpha", PORTRAIT),
    marker: 'w:w="12240" w:h="15840"',
    kinds: ["sectionBreak"],
    kept: true,
  },
  {
    name: "alternate content",
    paragraph: `<w:p><w:r><w:t>Alt alpha text</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="w14"><w:t>choice</w:t></mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>`,
    marker: "<mc:AlternateContent",
    kinds: ["drawing"],
  },
];

const EDIT = [
  { op: "replaceText", block: "body/0", find: "alpha", replace: "beta" },
];
// New text with a line break in it needs an element of its own in the markup.
const BROKEN_LINE = [
  { op: "replaceText", block: "body/0", find: "alpha", replace: "be\nta" },
];
// A symbol character is one the editor does not follow into the markup: a
// paragraph that holds one is still written out afresh when its text changes.
const SYMBOL = '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>';
// Every file Word writes has a styles part, and with one each run carries
// formatting of its own: new text then takes that of the text before it.
const STYLED: DocxParts = {
  parts: {
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
  },
  relationships: [["rId7", "styles", "styles.xml"]],
  contentTypes: [["word/styles.xml", "styles"]],
};

async function load(entry: Protected) {
  return loadDocx(entry.paragraph + p("Last"), {
    ...entry.extra,
    sectionProperties: LANDSCAPE,
  });
}

describe("content an edit would drop from the file", () => {
  for (const entry of PROTECTED) {
    describe(entry.name, () => {
      if (entry.kept) {
        it("is kept when the editor's own edit functions change the paragraph", async () => {
          const { model, pkg } = await load(entry);
          expect(await savedBody(model, pkg)).toContain(entry.marker);

          const text = bodyTexts(model)[0]!;
          const edited = updateParagraphText(
            model,
            0,
            text.replace("alpha", "beta")
          );
          expect(edited).not.toBe(model);
          const body = await savedBody(edited, pkg);
          expect(body).toContain(entry.marker);
          expect(body).not.toContain("alpha");
        });

        it("is kept when the text is changed through the agent", async () => {
          const { model, pkg } = await load(entry);
          const before = bodyTexts(model)[0]!;
          expect(readDocx(model).blocks[0]!.locked).toBeUndefined();
          expect(readDocx(model).text).not.toContain("locked:");

          // Whatever the host would accept losing, nothing is lost.
          for (const options of [{}, { allowLoss: "all" as const }]) {
            const result = applyDocxOps(model, EDIT, options);
            expect(result.ok).toBe(true);
            if (!result.ok) return;
            expect(result.rewritten).toEqual([]);
            expect(bodyTexts(result.model)[0]).toBe(
              before.replace("alpha", "beta")
            );
            const body = await savedBody(result.model, pkg);
            expect(body).toContain(entry.marker);
            expect(body).not.toContain("alpha");
            // The saved file reads the same when it is opened again.
            const later = await reopen(result.model, pkg);
            expect(bodyTexts(later.model)[0]).toBe(
              before.replace("alpha", "beta")
            );
            expect(await savedBody(later.model, later.pkg)).toContain(
              entry.marker
            );
          }
        });

        it("is kept when a line break is put into the text", async () => {
          const { model, pkg } = await load(entry);
          const before = bodyTexts(model)[0]!;
          const result = applyDocxOps(model, BROKEN_LINE);
          expect(result.ok).toBe(true);
          if (!result.ok) return;
          expect(result.rewritten).toEqual([]);
          expect(bodyTexts(result.model)[0]).toBe(
            before.replace("alpha", "be\nta")
          );
          const body = await savedBody(result.model, pkg);
          expect(body).toContain(entry.marker);
          expect(body).toContain("be</w:t><w:br/><w:t");
        });

        it("is still guarded when the paragraph cannot be edited inside its markup", async () => {
          const { model } = await loadDocx(
            entry.paragraph.replace(/<\/w:p>$/, `${SYMBOL}</w:p>`) + p("Last"),
            { ...entry.extra, sectionProperties: LANDSCAPE }
          );
          expect(readDocx(model).blocks[0]!.locked).toEqual(entry.kinds);

          const refused = applyDocxOps(model, EDIT);
          expect(refused.ok).toBe(false);
          if (refused.ok) return;
          expect(refused.error.code).toBe("protected_content");
          expect(refused.error.protected).toEqual(entry.kinds);

          const allowed = applyDocxOps(model, EDIT, {
            allowLoss: entry.kinds,
          });
          expect(allowed.ok).toBe(true);
          expect(allowed.ok && allowed.rewritten).toEqual([
            model.nodes[0]!.blockId,
          ]);
        });
        return;
      }

      // Why the guard exists. When this starts failing, the engine has
      // learned to keep this content through an edit: mark the entry as kept.
      it("is lost when the editor's own edit functions change the paragraph", async () => {
        const { model, pkg } = await load(entry);
        expect(await savedBody(model, pkg)).toContain(entry.marker);

        const text = bodyTexts(model)[0]!;
        const edited = updateParagraphText(
          model,
          0,
          text.replace("alpha", "beta")
        );
        expect(edited).not.toBe(model);
        expect(await savedBody(edited, pkg)).not.toContain(entry.marker);
      });

      it("makes the edit a refusal that names it", async () => {
        const { model } = await load(entry);
        const result = applyDocxOps(model, EDIT);

        expect(result.ok).toBe(false);
        if (result.ok) return;
        expect(result.error.code).toBe("protected_content");
        expect(result.error.protected).toEqual(entry.kinds);
        expect(result.error.block).toBe(model.nodes[0]!.blockId);
        expect(result.error.message).toContain("tell the user it was not changed and why");
      });

      it("is reported by a read, so the edit is not attempted", async () => {
        const { model } = await load(entry);
        const [first, last] = readDocx(model).blocks;
        expect(first!.locked).toEqual(entry.kinds);
        expect(last!.locked).toBeUndefined();
        expect(readDocx(model).text.split("\n")[0]).toContain(
          `locked:${entry.kinds.join(",")}`
        );
      });

      it("goes through when the host has said that loss is acceptable", async () => {
        const { model } = await load(entry);
        const result = applyDocxOps(model, EDIT, { allowLoss: entry.kinds });
        expect(result.ok).toBe(true);
        expect(readDocx(model, { allowLoss: entry.kinds }).blocks[0]!.locked).toBeUndefined();
      });
    });
  }

  it("leaves a computed field alone whatever the host allows", async () => {
    const { model } = await loadDocx(
      `<w:p><w:r><w:t xml:space="preserve">Dated alpha </w:t></w:r><w:fldSimple w:instr=" DATE "><w:r><w:t>July 9, 2026</w:t></w:r></w:fldSimple></w:p>`
    );
    const result = applyDocxOps(model, EDIT, { allowLoss: "all" });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe("protected_content");
    expect(result.error.protected).toEqual(["field"]);
  });

  it("refuses a style change too, because that always rewrites the paragraph", async () => {
    const { model } = await loadDocx(
      `<w:p><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Heading text</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>` +
        p("Ends a section", PORTRAIT) +
        p("Last"),
      { sectionProperties: LANDSCAPE }
    );
    const bookmark = applyDocxOps(model, [
      { op: "setParagraphStyle", block: "body/0", heading: 1 },
    ]);
    expect(!bookmark.ok && bookmark.error.protected).toEqual(["bookmark"]);

    const section = applyDocxOps(model, [
      { op: "setParagraphStyle", block: "body/1", align: "center" },
    ]);
    expect(!section.ok && section.error.protected).toEqual(["sectionBreak"]);
  });
});

describe("changing text inside the original markup", () => {
  const edited = (result: ReturnType<typeof applyDocxOps>) => {
    if (!result.ok) throw new Error(result.error.message);
    return result.model;
  };
  const MARKED =
    `<w:p><w:r><w:t xml:space="preserve">Payment is due </w:t></w:r>` +
    `<w:bookmarkStart w:id="1" w:name="due"/><w:r><w:rPr><w:b/></w:rPr><w:t>within 30 days</w:t></w:r><w:bookmarkEnd w:id="1"/>` +
    `<w:r><w:t>.</w:t></w:r></w:p>`;

  it("changes only the text elements it has to", async () => {
    const { model, pkg } = await loadDocx(MARKED + p("Last"), STYLED);
    const result = edited(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "30", replace: "60" },
      ])
    );
    // Everything but the one number is byte for byte what the file had.
    expect(await savedBody(result, pkg)).toContain(
      MARKED.replace("within 30 days", "within 60 days")
    );
  });

  it("puts new text in the run of the text before it", async () => {
    const { model, pkg } = await loadDocx(MARKED + p("Last"), STYLED);
    const result = edited(
      applyDocxOps(model, [
        {
          op: "replaceText",
          block: "body/0",
          find: "due within",
          replace: "payable inside",
        },
      ])
    );
    expect(bodyTexts(result)[0]).toBe("Payment is payable inside 30 days.");
    expect(await savedBody(result, pkg)).toContain(
      `<w:r><w:t xml:space="preserve">Payment is payable inside</w:t></w:r>` +
        `<w:bookmarkStart w:id="1" w:name="due"/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> 30 days</w:t></w:r><w:bookmarkEnd w:id="1"/>`
    );
    // What the open document shows is what the file says: the bold run kept
    // its formatting and lost only the word that was replaced.
    const paragraph = result.nodes[0]!;
    if (paragraph.type !== "paragraph") throw new Error("expected a paragraph");
    expect(
      paragraph.children.map((child) =>
        child.type === "text" ? [child.text, Boolean(child.style?.bold)] : child.type
      )
    ).toEqual([
      ["Payment is payable inside", false],
      [" 30 days", true],
      [".", false],
    ]);
  });

  it("adds text between two runs at the end of the first, as typing would", async () => {
    const { model, pkg } = await loadDocx(MARKED + p("Last"), STYLED);
    const result = edited(
      applyDocxOps(model, [
        {
          op: "setText",
          block: "body/0",
          text: "Payment is due in full within 30 days.",
        },
      ])
    );
    const body = await savedBody(result, pkg);
    expect(body).toContain(
      '<w:t xml:space="preserve">Payment is due in full </w:t>'
    );
    expect(body).toContain("<w:t>within 30 days</w:t>");
  });

  it("rewrites a whole heading and keeps the bookmark around it", async () => {
    const heading = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="2" w:name="_Toc7"/><w:r><w:t>Fish &amp; chips &#8212; daily</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>`;
    const { model, pkg } = await loadDocx(heading + p("Last"));
    expect(bodyTexts(model)[0]).toBe("Fish & chips \u2014 daily");

    // Text the file spells with character references is read and written.
    const some = edited(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "chips", replace: "peas" },
      ])
    );
    expect(await savedBody(some, pkg)).toContain(
      '<w:bookmarkStart w:id="2" w:name="_Toc7"/><w:r><w:t>Fish &amp; peas \u2014 daily</w:t></w:r><w:bookmarkEnd w:id="2"/>'
    );

    // Characters that mean something in markup are written safely.
    const all = edited(
      applyDocxOps(some, [
        { op: "setText", block: "body/0", text: 'R&D <draft> "2" ' },
      ])
    );
    expect(await savedBody(all, pkg)).toContain(
      '<w:bookmarkStart w:id="2" w:name="_Toc7"/><w:r><w:t xml:space="preserve">R&amp;D &lt;draft&gt; "2" </w:t></w:r><w:bookmarkEnd w:id="2"/>'
    );
    const later = await reopen(all, pkg);
    expect(bodyTexts(later.model)[0]).toBe('R&D <draft> "2" ');
    expect(readDocx(later.model).blocks[0]!.heading).toBe(1);
  });

  it("keeps a tab that the edit does not touch, and takes out one that it does", async () => {
    const row = `<w:p><w:bookmarkStart w:id="3" w:name="row"/><w:r><w:t>Name:</w:t><w:tab/><w:t>alpha</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>`;
    const { model, pkg } = await loadDocx(row + p("Last"));
    expect(bodyTexts(model)[0]).toBe("Name:\talpha");

    const beside = edited(applyDocxOps(model, EDIT));
    expect(await savedBody(beside, pkg)).toContain(
      row.replace("alpha", "beta")
    );

    const through = edited(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "Name:\talpha", replace: "x" },
      ])
    );
    expect(await savedBody(through, pkg)).toContain(
      '<w:p><w:bookmarkStart w:id="3" w:name="row"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>'
    );

    // And puts one in, as an element of the run the text is in.
    const added = edited(
      applyDocxOps(model, [
        { op: "replaceText", block: "body/0", find: "alpha", replace: "a\tb" },
      ])
    );
    expect(await savedBody(added, pkg)).toContain(
      "<w:r><w:t>Name:</w:t><w:tab/><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>"
    );
  });

  it("is undone and discarded back to the markup the file had", async () => {
    const { model, pkg } = await loadDocx(MARKED + p("Last"));
    const original = await savedBody(model, pkg);
    const session = createDocxSession(createDocxMemoryStore(model));
    const review = createDocxReview(session);

    expect(session.apply([EDIT[0]!].map((op) => ({ ...op, find: "30", replace: "60" })) as never).ok).toBe(true);
    expect(review.pending).toEqual([
      {
        block: model.nodes[0]!.blockId,
        change: "changed",
        before: "Payment is due within 30 days.",
        after: "Payment is due within 60 days.",
      },
    ]);
    expect(review.discard()).toBe(true);
    expect(await savedBody(session.getModel(), pkg)).toBe(original);

    session.undo();
    expect(bodyTexts(session.getModel())[0]).toBe("Payment is due within 60 days.");
    session.undo();
    expect(session.getModel()).toBe(model);
    review.close();
  });

  it("reaches into table cells: a bookmark there is kept, and the table's own markup with it", async () => {
    const cell = (inner: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const marked = `<w:p><w:bookmarkStart w:id="1" w:name="cellmark"/><w:r><w:t>Cell alpha</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;
    const rowMark =
      '<w:trPr><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>';
    const { model, pkg } = await loadDocx(
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${rowMark}${cell(
        marked
      )}</w:tr></w:tbl>` + p("Last")
    );
    const inCell = readDocx(model).blocks[1]!;
    expect(inCell.text).toBe("Cell alpha");
    expect(inCell.locked).toBeUndefined();
    const result = applyDocxOps(model, [
      { op: "replaceText", block: inCell.id, find: "alpha", replace: "beta" },
    ]);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.rewritten).toEqual([]);
    const body = await savedBody(result.model, pkg);
    expect(body).toContain(marked.replace("alpha", "beta"));
    expect(body).toContain(rowMark);
  });
});

describe("content that survives an edit", () => {
  it("keeps a section break when the paragraph can be patched in place", async () => {
    const { model, pkg } = await loadDocx(
      p("Ends alpha section", PORTRAIT) + p("Last"),
      { sectionProperties: LANDSCAPE }
    );
    expect(readDocx(model).blocks[0]!.locked).toBeUndefined();

    const result = applyDocxOps(model, EDIT);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const body = await savedBody(result.model, pkg);
    expect(body).toContain("Ends beta section");
    expect(body).toContain('w:w="12240" w:h="15840"');
  });

  it("keeps a hyperlink", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p><w:r><w:t xml:space="preserve">Link alpha </w:t></w:r><w:hyperlink w:anchor="target"><w:r><w:t>here</w:t></w:r></w:hyperlink></w:p>`
    );
    const result = applyDocxOps(model, EDIT);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(await savedBody(result.model, pkg)).toContain(
      '<w:hyperlink w:anchor="target"><w:r><w:t>here</w:t></w:r></w:hyperlink>'
    );
  });

  it("does not protect the bookmark Word leaves at the last edit", async () => {
    const { model } = await loadDocx(
      `<w:p><w:bookmarkStart w:id="7" w:name="_GoBack"/><w:bookmarkEnd w:id="7"/><w:r><w:t>Plain alpha</w:t></w:r></w:p>`
    );
    expect(applyDocxOps(model, EDIT).ok).toBe(true);
  });

  it("keeps an image, and will not edit through it", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p><w:r><w:t xml:space="preserve">Image alpha </w:t></w:r><w:r>${DRAWING}</w:r><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>`,
      IMAGE
    );
    const view = readDocx(model).blocks[0]!;
    expect(view.text).toBe("Image alpha  tail");
    expect(view.images).toBe(1);
    expect(view.locked).toBeUndefined();

    const beside = applyDocxOps(model, EDIT);
    expect(beside.ok).toBe(true);
    if (!beside.ok) return;
    const body = await savedBody(beside.model, pkg);
    expect(body).toContain("Image beta ");
    expect(body).toContain(DRAWING);

    const across = applyDocxOps(model, [
      { op: "replaceText", block: "body/0", find: "alpha  tail", replace: "x" },
    ]);
    expect(!across.ok && across.error.code).toBe("unsupported_target");
    expect(!across.ok && across.error.message).toContain("across an image");

    const whole = applyDocxOps(model, [
      { op: "setText", block: "body/0", text: "No image" },
    ]);
    expect(!whole.ok && whole.error.code).toBe("unsupported_target");
  });

  it("keeps a footnote reference", async () => {
    const { model, pkg } = await loadDocx(
      `<w:p><w:r><w:t>Note alpha text</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>`,
      FOOTNOTES
    );
    const result = applyDocxOps(model, EDIT);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const body = await savedBody(result.model, pkg);
    expect(body).toContain("Note beta text");
    expect(body).toContain('<w:footnoteReference w:id="2"/>');
  });
});

describe("deleting a block", () => {
  it("is refused when it would leave half of a range behind", async () => {
    const { model } = await loadDocx(
      `<w:p><w:bookmarkStart w:id="1" w:name="span"/><w:r><w:t>Starts here</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Ends here</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>` +
        `<w:p><w:bookmarkStart w:id="2" w:name="whole"/><w:r><w:t>All inside</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>` +
        p("Last")
    );
    for (const block of ["body/0", "body/1"]) {
      const result = applyDocxOps(model, [{ op: "deleteBlock", block }]);
      expect(!result.ok && result.error.code).toBe("protected_content");
      expect(!result.ok && result.error.protected).toEqual(["bookmark"]);
    }
    // A range that starts and ends in the block goes with it, as intended.
    const whole = applyDocxOps(model, [{ op: "deleteBlock", block: "body/2" }]);
    expect(whole.ok).toBe(true);
  });
});

describe("a table", () => {
  const cell = (inner: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
  const table = (
    rowExtras: string,
    cells = [p("Plain alpha"), tabbed("Tabbed alpha")]
  ) =>
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${rowExtras}${cells.map(cell).join("")}</w:tr></w:tbl>`;
  const ROW_MARK =
    '<w:trPr><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>';
  // Two paragraphs of one table that read exactly the same: which of them the
  // table's markup means cannot be told, so the table is written out afresh
  // when one of them changes.
  const TWINS = [tabbed("Tabbed alpha"), tabbed("Tabbed alpha")];

  it("keeps its own markup when a cell is patched in place", async () => {
    const { model, pkg } = await loadDocx(table(ROW_MARK) + p("Last"));
    const tableNode = model.nodes[0]!;
    if (tableNode.type !== "table") throw new Error("expected a table");
    const plain = tableNode.rows[0]!.cells[0]!.nodes[0]!.blockId!;
    const result = applyDocxOps(model, [
      { op: "replaceText", block: plain, find: "alpha", replace: "beta" },
    ]);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.rewritten).toEqual([]);
    const body = await savedBody(result.model, pkg);
    expect(body).toContain("Plain beta");
    expect(body).toContain('<w:ins w:id="3"');
  });

  it("keeps its own markup when a cell that cannot be patched is edited inside its markup", async () => {
    const { model, pkg } = await loadDocx(table(ROW_MARK) + p("Last"));
    const tableNode = model.nodes[0]!;
    if (tableNode.type !== "table") throw new Error("expected a table");
    const tabbedCell = tableNode.rows[0]!.cells[1]!.nodes[0]!.blockId!;
    const result = applyDocxOps(model, [
      { op: "replaceText", block: tabbedCell, find: "alpha", replace: "beta" },
    ]);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.rewritten).toEqual([]);
    const body = await savedBody(result.model, pkg);
    expect(body).toContain("<w:t>Tabbed beta</w:t><w:tab/>");
    expect(body).toContain("Plain alpha");
    expect(body).toContain('<w:ins w:id="3"');
  });

  it("is not rewritten when that would drop something from its own markup", async () => {
    const { model } = await loadDocx(table(ROW_MARK, TWINS) + p("Last"));
    const tableNode = model.nodes[0]!;
    if (tableNode.type !== "table") throw new Error("expected a table");
    const second = tableNode.rows[0]!.cells[1]!.nodes[0]!.blockId!;
    // Blocks: the table, then the paragraph in each of its two cells.
    expect(readDocx(model).blocks[1]!.locked).toEqual(["trackedChange"]);
    expect(readDocx(model).blocks[2]!.locked).toEqual(["trackedChange"]);
    const result = applyDocxOps(model, [
      { op: "replaceText", block: second, find: "alpha", replace: "beta" },
    ]);
    expect(!result.ok && result.error.code).toBe("protected_content");
    expect(!result.ok && result.error.protected).toEqual(["trackedChange"]);
  });

  it("can be rewritten when nothing would be lost", async () => {
    const { model, pkg } = await loadDocx(table("", TWINS) + p("Last"));
    const tableNode = model.nodes[0]!;
    if (tableNode.type !== "table") throw new Error("expected a table");
    const second = tableNode.rows[0]!.cells[1]!.nodes[0]!.blockId!;
    const result = applyDocxOps(model, [
      { op: "replaceText", block: second, find: "alpha", replace: "beta" },
    ]);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    // The paragraph keeps its markup; the table around it is written afresh.
    expect(result.rewritten).toEqual([tableNode.blockId]);
    const later = await reopen(result.model, pkg);
    const reread = later.model.nodes[0]!;
    if (reread.type !== "table") throw new Error("expected a table");
    expect(
      reread.rows[0]!.cells.map((each) =>
        each.nodes.map((node) =>
          node.type === "paragraph"
            ? node.children
                .map((child) => (child.type === "text" ? child.text : ""))
                .join("")
            : "<table>"
        )
      )
    ).toEqual([["Tabbed alpha\tx"], ["Tabbed beta\tx"]]);
  });
});
