# @extend-ai/react-docx

JavaScript and React viewing and editing components for rendering `.docx` files in a browser. Legacy Word files also open. OpenDocument text (`.odt`) has **experimental, view-only support**; see [Supported formats](#supported-formats).

`@extend-ai/react-docx` gives you:

- A shared viewer for read-only previews and editable documents
- A controller API for import/export and custom DOCX editing UIs
- Pagination, page layout, theme, tracked-change, form-field, and thumbnail hooks
- Configurable page surface and inter-page background colors
- A dark read-only night-reader mode that inverts document content while preserving image hues
- Lower-level OOXML, model, layout, and serialization exports for custom pipelines

## Install

```bash
pnpm add @extend-ai/react-docx
```

For the React entry, install `react` and `react-dom` as well. The vanilla entry bundles Preact and does not require React.

## Benchmarks and chart accuracy

See [Duke Office](https://github.com/extend-hq/duke-office#packages-benchmarks-and-chart-accuracy) for parser benchmarks, accuracy results, and chart comparisons with Microsoft Word.

## WebAssembly Asset

DOCX parsing and serialization run in a Rust/WebAssembly module that ships inside this package as `dist/docx_wasm_bg.wasm` (~2.5 MB raw, ~1 MB over the wire with gzip). It is **not** part of the JavaScript bundle:

- It loads lazily, on the first call that parses or serializes a document.
- The loader references it as `new URL("./docx_wasm_bg.wasm", import.meta.url)`, which most Vite, webpack 5, Rollup, and Next.js builds emit as a hashed static asset.
- In Node (SSR, tests, scripts) the binary is read from `node_modules` on disk.

If your deployed app returns 404 for the `.wasm` file, or if you need to host the binary somewhere else (e.g. a CDN), override the source before the first parse:

```ts
import { setWasmSource } from "@extend-ai/react-docx";

setWasmSource("https://cdn.example.com/docx_wasm_bg.wasm");
// or pass a URL, Response, ArrayBuffer/TypedArray, or compiled WebAssembly.Module
```

The binary is also exposed as a package subpath, so with Vite you can do:

```ts
import wasmUrl from "@extend-ai/react-docx/docx_wasm_bg.wasm?url";
import { setWasmSource } from "@extend-ai/react-docx";

setWasmSource(wasmUrl);
```

Configured string, URL, Request URL, bytes, and `WebAssembly.Module` sources are forwarded into the DOCX import worker. `Response` sources are supported on the main thread; imports automatically avoid the worker for those.

You can also call `initWasm()` (optionally with a source) ahead of time to warm the module before the first document is opened.
Vanilla applications can import `setWasmSource` and `initWasm` from `@extend-ai/react-docx/vanilla`. The React and vanilla entries share the same WASM configuration.

In Vite development, exclude the vanilla entry from dependency optimization so Vite can resolve the import worker asset. Production builds do not need this setting:

```ts
import { defineConfig } from "vite";

export default defineConfig({
  optimizeDeps: { exclude: ["@extend-ai/react-docx/vanilla"] },
});
```

## Import Worker

File imports run in a Web Worker that ships as `dist/docx-import-worker.js`. The loader references it as `new URL("./docx-import-worker.js", import.meta.url)`, so bundlers emit it next to your other assets.

`editor.importDocxFile`, `useDocxModel`, and the vanilla viewer require that worker by default. If it cannot start, they report an import error instead of parsing on the main thread. Browsers refuse a worker script from another origin, whatever CORS headers it is served with, so the default fails when the script is served from a different origin than the page, such as a CDN or a micro-frontend remote. Set `useWorker` to choose another mode:

```tsx
const editor = useDocxEditor({ useWorker: false });
const { model } = useDocxModel(buffer, { useWorker: false });
const viewer = createDocxViewer(container, { src, useWorker: false });
```

| `useWorker` | Behavior |
| --- | --- |
| `"required"` | Import in the worker and report an error if it cannot start. Default for the hooks and the vanilla viewer. |
| `true` | Import in the worker, and parse on the main thread when the worker cannot start. Default for `parseDocxForViewer`. |
| `false` | Always parse on the main thread. |

`true` falls back when the worker cannot start: the browser refuses to construct it, or its script cannot be fetched or evaluated. A parse failure or crash in a worker that did load is reported as an import error and is not retried on the main thread. Use `false` when you know the worker is unreachable, to skip the failed attempt. Main-thread parsing blocks input while a large document loads.

## Main Entry Points

`@extend-ai/react-docx/vanilla` exports `createDocxViewer`, the `DocxViewer` instance class, and utilities for JavaScript applications.

Use `useDocxEditor` + `DocxEditorViewer` for both read-only and editable
experiences. The hook manages document state, import/export, and editing
commands; the component renders the document. Set `mode="read-only"` for
view-only use or `mode="edit"` for editing.

It also re-exports lower-level document/model/layout/serializer APIs, so you can work below the UI layer when needed.

## Agent tools and streaming

Use `@extend-ai/react-docx/agent` with your own tool-calling harness. It runs independently of React and provider SDKs. Open the document once per editing session. For a live editor, use `getDocxEditorStore(editor)` from the main package in place of `openDocxAgentDocument(bytes)`.

```ts
import { createDocxAgent, openDocxAgentDocument } from "@extend-ai/react-docx/agent";

const store = await openDocxAgentDocument(bytes);

async function turn(prompt: string) {
  const agent = createDocxAgent(store, { edits: "propose" });
  await runTurn({
    prompt,
    instructions: agent.instructions,
    tools: agent.listTools().tools,
    execute: (id, name, input) => agent.callTool(name, input, id),
  });
  return agent.getProposal();
}
```

`runTurn` represents your harness. Pass the model the instructions and JSON Schema tools, then forward each completed call with its original ID and parsed arguments. Results include text `content`, optional `structuredContent`, and `isError` for failures. Harnesses that accept executable tools can use `agent.tools` directly.

Create a fresh agent each turn on the same store. Choose `edits: "propose"` for human review, `"apply"` for immediate changes (the default), or `"off"` for read-only access. Call `await store.getDocxBytes()` to export. Check [which proposals require acceptance before export](#reviewing-proposed-edits).

### Editing operations

Use `docx_read` or `docx_find` to get block IDs, then send `docx_edit({ ops })`. IDs belong to the open document. Read again after reopening. Operations run in order. Check `isError` and `structuredContent.refused` because a batch can succeed in part.

Both read and find default to the body, including table cells. To target another part of the document, set `story` to `"header"`, `"footer"`, `"footnote"`, `"endnote"` or `"textBox"`. Use `"all"` for a document-wide search. Pass the returned ID unchanged as `block`, `before` or `after`. The ID selects the story for editing. An insertion without an anchor appends to the body.

| What to inspect | Tool input |
| --- | --- |
| Header wording across sections | `docx_find({ story: "header", query: "Draft" })` |
| A footer's styles, pictures and fields | `docx_read({ story: "footer", formatting: true })` |
| Footnote text and numeric note IDs | `docx_read({ story: "footnote" })` |
| Available paragraph style names and IDs | `docx_read({ styles: true })` |
| Section layout and page numbering | `docx_read({ pageSetup: true })` |
| Existing Word review items | `docx_read({ comments: true })` or `docx_read({ revisions: true })` |

Use `formatting: true` to include styling and object details in the read text and `structuredContent.blocks`. A property marked `mixed` varies within the paragraph. Additional tags count toward the read limit. The `pictures` array numbers images and drawings together, starting at one in each paragraph. The `fields` array does the same for fields, bookmarks and controls. Read again after inserting or removing items.

#### Text, formatting and rich content

| Operation | What it changes |
| --- | --- |
| `replaceText`, `setText` | Replace a quote or rewrite an entire paragraph, including text in table cells. |
| `insertParagraphs`, `deleteBlock` | Insert paragraphs before or after a block, or remove a paragraph or table. |
| `splitParagraph`, `joinParagraphs` | Split before a quote, or join adjacent paragraphs in the same story by `block` and `next`. Optional `text` separates the joined runs. The first paragraph supplies the paragraph style. |
| `formatText` | Apply a partial `style` to a quote or whole paragraph. Supports fonts, size, emphasis, caps, character spacing, color, highlight, superscript, subscript and hyperlinks. |
| `setParagraphStyle` | Set `heading`, `align` or `layout`. Layout covers spacing, indents, background, lists, page breaks before a paragraph, and keeping lines or paragraphs together. |
| `applyParagraphStyle` | Apply an existing `paragraph.styleId`, replace `paragraph.tabStops` or update individual `paragraph.borders`. Tab positions use twips. Pass an empty array to reset direct tab stops. |
| `insertHtml`, `insertOoxml` | Convert `rich.html` or `rich.ooxml` into editable paragraphs, runs and simple rectangular tables. HTML also supports headings and simple lists. The schema describes the supported markup. Unsupported elements, embedded resources and relationships are refused. |

```ts
const agent = createDocxAgent(store, {
  edits: "propose",
  trackChanges: { author: "Editorial assistant" },
  operations: ["formatText", "setParagraphStyle", "formatTableCells"],
});

await agent.callTool("docx_edit", {
  ops: [
    { op: "formatText", block, find: phrase, style: { bold: true, color: "#004488" } },
    { op: "setParagraphStyle", block, layout: { afterPt: 6, lineSpacing: 1.5, keepNext: true } },
  ],
});
```

Omit `operations` to expose every operation. An empty array disables writing. Restricting operations also removes unused schema fields and descriptions. Restricted calls are checked before execution, including streaming previews. Page insertion requires `insertParagraphs`. A batch containing a disabled operation is refused as a whole.

Use `occurrence` to disambiguate repeated quotes. Style keys you omit keep their current values. Clear emphasis with `false`, a highlight with `"none"`, a raised or lowered baseline with `"baseline"`, and a link with `""`. Use `layout.list` with `"bullet"`, `"decimal"` or `"none"`. List levels start at zero. A negative `firstLinePt` creates a hanging indent.

`formatText` and `setParagraphStyle` can format bookmarked paragraphs and visible tracked insertions in place, including paragraphs inside tables. Deleted content stays untouched. A text replacement lock still permits formatting when the editor can preserve the original markup. For a page-wide highlight, target each visible body paragraph and cell paragraph returned by the page read. Use the visible quote for a paragraph that spans pages.

#### Tables

Use the table ID for structure and formatting. Use a cell paragraph's ID to edit its text, split or join paragraphs within the cell, or insert paragraphs and nested tables. Each cell must end with a paragraph. To empty the last one, use `setText` with `text: ""`.

Ranges use the one-based positions shown in reads. Use `"all"` for a whole table, `"r1"` for a row, `"c2"` for a column, or `"r1c2"` for a cell. Two endpoints form an inclusive range such as `"r2:r5"`, `"c1:c3"` or `"r2c1:r5c3"`.

| Operation | What it changes |
| --- | --- |
| `insertTable` | Insert rectangular `rows` of text cells before or after a block. New tables default to a full-width grid with half-point borders. Use `table` to override the defaults. |
| `editTable` | Use `action` with `insertRow`, `deleteRow`, `insertColumn` or `deleteColumn`. The one-based `index` selects the position. Insert at count plus one to append. Optional `values` supplies one string per new cell. |
| `formatTableCells` | Shade a `range` with `backgroundColor` (`#RRGGBB` or `"none"` to clear). Formatted reads show this as `cellFill`. |
| `formatTable`, `formatTableRows`, `formatTableColumns` | Use `table` for alignment, width, margins, borders and layout. On imported tables, edit accessible text with `table.caption` or `table.description`. An empty string clears that property. Include `range` for row height, repeated headers, row splitting or column widths. There are 20 twips per point. |
| `setTableCellStyle` | Set vertical alignment, text direction, wrapping, margins or borders for a `range` using `table`. |
| `mergeTableCells`, `splitTableCell` | Merge a rectangle of unmerged cells in reading order. Select one cell to unmerge, or specify `table.rows` or `table.columns` to subdivide an ordinary cell. Content stays in the first cell. |

`formatTableColumns` uses physical grid columns and sets a fixed layout. Specify one `table.widthTwips` for each selected column or an ordered array of `table.columnWidthsTwips`.

```ts
await agent.callTool("docx_edit", {
  ops: [
    { op: "formatTable", block: tableId, table: {
      borders: { all: { type: "single", sizeEighthPt: 4, color: "#334155" } },
    } },
    { op: "formatTableCells", block: tableId, range: "r1", backgroundColor: "#C6EFCE" },
  ],
});
```

A formatted read with `{ tables: true, formatting: true }` shows grid lines and cell border overrides. Use `table.borders.all` for a full grid, or specify individual `top`, `right`, `bottom`, `left`, `insideH` and `insideV` lines. Individual lines override `all`. The line weight is in eighths of a point. Set `type` to `"none"` to remove a line. Use `setTableCellStyle` to change borders on selected cells.

To apply a named style from the open document, read `docx_read` with `{ tableStyles: true }` and pass a returned ID as `table.styleId`. Set it to `"none"` to clear the style. Directly formatted cells keep their overrides. Toggle a style’s conditional formatting with `table.look` using `firstRow`, `lastRow`, `firstColumn`, `lastColumn`, `bandedRows` and `bandedColumns`.

Inserting or deleting rows and columns requires a rectangular table without merged cells, nested tables or pending structural revisions. A cell with a pending property revision requires review before its shading can change. The default loss policy refuses edits that would discard protected markup.

#### Headers, footers, sections and notes

To edit a phrase in an existing header, find it with `story: "header"` and use `replaceText` with that paragraph's ID. A shared header appears once. Editing it affects all linked sections. To stop inheriting a previous section's header, use `setHeaderFooter` with `headerFooter.action: "unlink"` and a **body** block in the target section. Read the header again and check which later sections still inherit it.

| Operation | What it changes |
| --- | --- |
| `setHeaderFooter` | Set `headerFooter.type` to `"header"` or `"footer"`, and `variant` to `"default"`, `"first"` or `"even"`. Actions include `set` (replace that variant), `append`, `remove`, `link`, `unlink` and `configure`. The first section is the default. Different first pages apply per section. Even and odd pages apply document-wide. |
| `setPageSetup` | Use `pageSetup` for paper size, orientation, margins, column widths or page numbering. Dimensions are in points. Supply a body block in the target section. Add `pageSetup.allSections: true` to apply the settings throughout the document. |
| `insertBreak`, `removeBreak` | Set `pageSetup.breakType` to `"line"`, `"page"` or `"column"` at a UTF-16 `offset`, or `"section"` after a body paragraph. Removing a section break keeps the following section's layout. |
| `insertNote`, `deleteNote` | Use `note.kind` (`"footnote"` or `"endnote"`) and `text` to add a reference after `find` or at paragraph end. To reference an existing note, supply its `note.id` and omit `text`. Edit note text by its story block ID. To remove a note and its references, pass `note.kind` and `note.id` from the story's `noteId`. |

Append a centered page counter to the first section's default footer. The tokens create live fields.

```ts
const agent = createDocxAgent(store, { operations: ["setHeaderFooter"] });
await agent.callTool("docx_edit", {
  ops: [{
    op: "setHeaderFooter",
    headerFooter: { type: "footer", action: "append", align: "center" },
    text: "Page {PAGE} of {NUMPAGES}",
  }],
});
```

#### Pictures, drawings and charts

Pass images through `imageAssets` to give the model a choice of IDs while keeping image bytes out of the tool schema. This function inserts a logo into an existing header paragraph and returns the edited DOCX.

```ts
import { createDocxAgent, openDocxAgentDocument, readDocx } from "@extend-ai/react-docx/agent";

export async function addLogo(bytes: Uint8Array, dataBase64: string) {
  const store = await openDocxAgentDocument(bytes);
  const { blocks } = readDocx(store.getModel(), { story: "header" });
  const header = blocks.find(b => b.type === "paragraph" && !b.cell);
  if (!header) throw new Error("Expected a header paragraph.");

  const agent = createDocxAgent(store, {
    operations: ["insertImage"],
    imageAssets: { logo: { dataBase64, alt: "Logo" } },
  });
  const result = await agent.callTool("docx_edit", {
    ops: [{
      op: "insertImage",
      block: header.id,
      image: { assetId: "logo", widthPx: 96, placement: "before" },
    }],
  });
  if (result.isError) throw new Error(JSON.stringify(result.content));
  return store.getDocxBytes();
}
```

| Operation | What it changes |
| --- | --- |
| `insertImage`, `replaceImage`, `deleteImage` | Supply `image.assetId` or `image.dataBase64` to insert or replace a PNG, JPEG, GIF or BMP up to 16 MiB. Insert after a quote or at paragraph end by default. Use `image.index` from `pictures` to replace or delete. |
| `moveImage` | Move `image.index` from `block` to the paragraph named by `next` in the same story. An optional `find` targets a quote in the destination. Set `image.placement` to `"before"` to place it before the quote. |
| `resizeImage`, `formatImage` | Supply `image.index` and `widthPx` or `heightPx` to preserve proportions, or both to change them. `formatImage` also supports alt text, wrapping, position and crop fractions such as `crop: { leftFraction: 0.1 }`. |
| `insertDrawing`, `replaceDrawing`, `deleteDrawing` | Set `drawing.kind` to `"textBox"`, `"shape"`, `"chart"` or `"equation"`. Replace with a complete drawing at `drawing.index`, or delete by index alone. Edit the wording in an existing text box through its story. |
| `formatDrawing` | Target `drawing.index` to change the frame size, wrapping, position or alt text. Supported ungrouped shapes also accept fill, stroke and rotation. |

Deleting or replacing an image or chart may leave unused media or embedded workbook data in the exported package. Use a dedicated redaction process for sensitive content.

For a chart, pass `drawing.chart` with `chartType`, `categories` and `series` of `{ name, values }`. Supported types are column, bar, line, pie, area and doughnut. Equations accept Unicode math, scripts, fractions and square roots. The tool schema lists available shape presets. Notes and text boxes reject new media or hyperlink relationships.

#### Fields, forms and Word review

| Operation | What it changes |
| --- | --- |
| `insertField`, `editField`, `deleteField` | Set `field.code` for page counts, dates, a `TOC`, a cross-reference such as `REF` with `field.name`, or another supported instruction. Optional `text` supplies a cached result. Update fields in Word to recalculate generated content. |
| `addBookmark`, `deleteBookmark` | Use `field.name` to bookmark a quote or paragraph. Removing a bookmark keeps its text. |
| `insertControl`, `editControl`, `deleteControl` | Set `field.kind` to `"text"`, `"richText"`, `"checkbox"`, `"dropdown"` or `"date"`. Provide a value in `text`, checkbox state in `field.checked` or choices in `field.options`. |
| `addComment` | Anchor a Word comment to a quote or nonempty body paragraph, including one inside a table cell. The host controls comment and reply authors through `commentAuthor`, which defaults to `trackChanges.author` or `Assistant`. |
| `review` | Use `review.action` with `review.revisionId` to `accept` or `reject` a change, or use `acceptAll` or `rejectAll` without an ID. With a numeric `review.commentId`, use `reply`, `edit`, `resolve`, `reopen` or `delete`. Replies and edits take top-level `text`. Replying reopens a resolved thread. Deleting its root also removes replies. |

For fields and controls, insertion with `find` replaces the quote by default. Use `field.position` to place it before or after the quote instead. Use `field.index` from `fields` for edits and deletions. Set `field.keepText` to `true` to keep the displayed result when removing a field or control.

The `review` operation addresses Word annotations in the document. Copy `id` from the corresponding revision or comment read into `review.revisionId` or `review.commentId`. Use the proposal methods below to decide pending app suggestions. Complex overlaps, section revisions and merged-cell revisions can prevent a bulk decision. Check the tool result before reporting that a review is complete.

### Reading and streaming

Use `docx_read({ tables: true })` to locate tables by ID, dimensions and a short first-row preview. Pass `limit` to bound the number of blocks in a read or the number of matches in a search. For a single block, use `docx_read({ from: block, limit: 1 })`. Send only the result's text `content` to the model and keep `structuredContent` for the app.

For large documents, start with `docx_read({ outline: true })` or locate a phrase with `docx_find({ query })`, which returns up to 50 matches. Read from a matching block ID with `docx_read({ from })`. Each read has a default budget of 24,000 characters, configurable with `createDocxAgent(store, { readLimit })`. Long paragraphs and table cells can span pages. Pass the result’s `next` cursor back as `from` with the same story and read options to continue. Your harness controls how much conversation history to retain across calls.

With a mounted editor, `docx_read({ page: 2 })` reads body text on the second physical page in the current layout. Each returned paragraph includes its `start` and `end` UTF-16 offsets. For a long page, send the same `page` number with the continuation cursor. The layout covers pages outside the viewport.

Use `docx_insert_at_page({ page: 2, edge: "top", text: "Note: " })` to insert inline, or `{ page: 2, edge: "end", paragraphs: [{ text: "Closing note." }] }` to insert a standalone paragraph. A boundary inside a body paragraph splits it around the new paragraphs. Text may reflow onto another page. Insertions use the configured direct, tracked, or proposal mode. The tool checks the current layout again before editing. Table cells support inline text edits, and the normal protected-content rules apply.

A headless host can pass `getPage(page, model)` to `createDocxAgent`. Return `{ totalPages, ranges: [{ block, start, end }] }` in body reading order from the layout shown to the user. Page-aware tools use this resolver independently of the model harness.

For direct edits with tracking off, `streaming: true` writes new paragraphs, quoted replacements (`replaceText`), and paragraph rewrites (`setText`) progressively into the document. Forward argument deltas to start showing words during generation. If your harness supplies only complete calls, just call `agent.callTool`. The same option paces the available words into the document once the call arrives. Omit `streaming` for immediate backend execution, or call `agent.stream.flush()` to show all currently available text at once.

To stream a turn, forward the same tool-call ID through each callback and settle the stream on exit.

Use a fresh ID for each new call. Retrying a completed ID returns the cached result. After `tool-abandoned`, the same ID cannot start an edit. Calling `settle()` closes the turn to further calls.

```ts
const agent = createDocxAgent(store, { streaming: true, signal });

try {
  await runTurn({
    prompt,
    instructions: agent.instructions,
    tools: agent.listTools().tools,
    onToolStart: (id, name) => agent.stream?.handle({ type: "tool-start", id, name }),
    onToolInputDelta: (id, delta) => agent.stream?.handle({ type: "tool-input-delta", id, delta }),
    onToolAbandoned: (id) => agent.stream?.handle({ type: "tool-abandoned", id }),
    execute: (id, name, input) => agent.callTool(name, input, id),
  });
} finally {
  agent.stream?.settle();
}
```

Use `onStreamText` for transient visual feedback. Each callback identifies the block, the starting UTF-16 offset and the new text. Completion preserves inserted block IDs and groups consecutive edits from the turn into one undo step. Aborting the signal or settling a disconnected turn rolls back unfinished previews.

With a live editor, `agent.getContext()` provides the current selection and visible blocks.

### Reviewing proposed edits

For a table translation, edit each visible cell paragraph in place. The read and find tools return `continues` and `continuedBy` when adjacent tables have matching columns and a repeated header marked deleted. These hints leave both tables intact.

Text beside an earlier Word revision is editable. If a replacement would overwrite a pending insertion, the tool returns a refusal with `block`, `insertions` and `replacement`. Show the earlier wording, author and requested replacement to the reviewer. Only after their explicit decision, call `resolveDocxInsertionConflict(store, conflict, options)` from the host. Pass the same `edits` and `trackChanges` settings as the turn. The call returns `undefined` if the change no longer fits. In proposal mode it accepts the earlier insertion immediately and returns the new edit in `proposal` for separate review. Keeping the original requires no call.

Each proposal turn reads and edits the pending document. `agent.getProposal()` returns the same open review while the store, author metadata, comment author, allowed operations and loss policy match. A follow-up can revise an earlier suggestion. Accepting the review takes one undo step. Accepting or discarding closes it.

**Check `proposal.requiresAcceptance` before exporting.** If true, the viewer can preview the edits, but the entire proposal stays out of DOCX downloads until accepted. This includes mixed proposals, such as a text replacement and a new picture. Accepted changes become regular document content.

| Edit | Pending proposal export | Direct edits with `trackChanges` |
| --- | --- | --- |
| Supported text, formatting, table properties, rich insertions and line, page or column breaks | Word revisions | Word revisions |
| New comments | Word comments | Word comments |
| Images, drawings, fields, controls, bookmarks, page setup, section breaks, merging or splitting cells, creating or removing notes, `setHeaderFooter` and new links outside the body | Requires acceptance | Applied without a Word revision |
| `review` decisions on existing annotations | Requires acceptance | Applies the decision immediately |

To track changes to wording in an existing header, footer, note or text box, target its paragraph ID. Direct edits use best-effort tracking. When Word cannot represent an edit as a revision, the tool reports it as `untracked: true` in the corresponding result. Rejecting revisions leaves those edits in place. Use Undo to reverse the whole turn. The same validation and protected-content checks still apply.

All edits start selected. Use `proposal.setSelected(index, false)` to uncheck an edit. Call `proposal.accept()` to apply the checked edits and discard the rest, or `proposal.discard()` to reject everything. An explicit `proposal.accept({ only: indices })` overrides the checkboxes. Indices are zero-based and each edit runs once in its original order.

Check the return value of `accept()`. An empty or invalid selection returns `ok: false` without applying anything. If reviewed content changed or a selection depends on an omitted edit, it returns `ok: false` and leaves the review open. Show the error and current `proposal.getSnapshot()` for another decision. Only set `matchReview: false` if you intend to replay edits without that check.

In React, pass a state setter to `onProposal` and render `DocxProposalReview` from `@extend-ai/react-docx` once the turn finishes. Its default controls let the user accept all, accept a selection, or reject all.

Use `renderReview` to provide your own design-system components. The callback receives the edit descriptions, before and after values, selection, status, errors, and decision handlers. An app can review all pending edits together.

```tsx
<DocxProposalReview
  proposal={proposal}
  renderReview={({ edits, status, canAccept, accept, reject, error }) => {
    if (status !== "open") return <span>{status}</span>;
    return (
      <section aria-label="Proposed edits">
        {edits.map((edit, i) => (
          <p key={i}>{edit.label} <del>{edit.before}</del> <ins>{edit.after}</ins></p>
        ))}
        {error && <p role="alert">{error}</p>}
        <Button onClick={reject}>Reject</Button>
        <Button disabled={!canAccept} onClick={accept}>Accept</Button>
      </section>
    );
  }}
/>
```

Pass `readOnly` to disable acceptance while the editor is read-only. Apps using another UI framework can subscribe with `proposal.subscribe(listener)`. By default, the viewer shows proposed text revisions inline with green underlines for insertions and red strikethroughs for deletions. Checkboxes control which edits **Accept selected** applies. They leave the pending preview and export unchanged.

Set `trackChanges.author` to choose the name Word displays on insertions and deletions. This works for both pending proposals and tracked direct edits. The default name is `Assistant`. Set `trackChanges.date` to an ISO timestamp to use a specific revision time. New comments and replies inherit that timestamp unless the host sets `commentDate` separately.

```ts
const trackChanges = { author: "Editorial assistant" };
const reviewer = createDocxAgent(store, { edits: "propose", trackChanges });
const editor = createDocxAgent(store, { edits: "apply", trackChanges });
```

Direct edits write ordinary content by default. Pass `trackChanges: true` to use the default author. You can also supply an ISO timestamp as `trackChanges.date`. To display tracked direct edits inline, set `showTrackedChanges` and `revisionDisplay="inline"` on `DocxEditorViewer`. Native redlines appear when an edit tool call completes. The same options work with any harness using the document tools.

For substantial plain-text rewrites, the agent records the old and new paragraph text as one deletion and one insertion. Smaller edits retain word-level revisions. Word stores changed paragraph breaks separately. In balloon view, pass `groupParagraphMarks` to display a break with its related text. Use `groupTrackedChanges(editor.trackedChanges).length` for the matching review count. Text insertions remain visible inline. Set `showInsertionBalloons` to repeat them in the margin.

In edit mode, clicking into the document returns you to the underlying text while a proposal is pending. The preview returns when you leave the document. The editor download and `getDocxBytes()` follow the same export rules. If typing conflicts with a proposal, resolve the conflict in the review controls before downloading.

For a custom document store, expose the original package through `store.getPackage` and attach `createDocxAgentRevisions(() => originalPackage)` as `store.agentRevisions`. Use `store.agentRevisions.preview?.(store.getModel())` for display and serialize `store.agentRevisions.project(store.getModel())` when saving. Built-in stores handle this automatically. When creating proposals directly with the lower-level primitives, register each open proposal with `store.agentRevisions.stage(proposal)`.

## Supported formats

The parser decides the format from the file's bytes, not its name. The file name is only checked against the extensions below when a file is opened through `editor.importDocxFile` or dropped on the viewer.

| Format | Extensions | View | Edit and export |
| --- | --- | --- | --- |
| Word (Office Open XML) | `.docx`, `.dotx`, `.docm`, `.dotm` | Yes | Yes |
| Legacy Word | `.doc`, `.dot` | Yes | Yes, saved as DOCX |
| OpenDocument text | `.odt`, `.ott` (template), `.odm` (master), `.otm` (master template), `.oth` (web), `.fodt` (flat XML) | Experimental | No |

Other OpenDocument types (spreadsheets, presentations, drawings), encrypted OpenDocument files and the older OpenOffice.org 1.x formats (`.sxw`) are rejected with an import error.

### OpenDocument text is view-only

**OpenDocument text support is experimental.** Rendering coverage and layout fidelity may vary.

An OpenDocument file is read straight into the document model. There is no Word package behind it, so it cannot be saved as DOCX or written back as OpenDocument:

- `editor.viewOnlyReason` holds a message to show the user; it is `undefined` for Word files. Use it to disable your own save and edit controls.
- `DocxEditorViewer` renders the document read-only even with `mode="edit"`, and editing commands leave the model unchanged.
- `editor.exportDocx()` does nothing except set `editor.status` to that message, and `editor.getDocxBytes()` rejects with it.
- `parseDocxForViewer` returns the model with an empty `package`. `parseDocx`, which returns a Word package, rejects OpenDocument input; use `buildDocModelFromBytes` or `parseDocxForViewer`.
- `isOpenDocumentModel(model)` tells whether a model came from an OpenDocument file.

Displayed: paragraphs and headings with their resolved formatting, hyperlinks, tabs and line breaks, bullet and numbered lists, tables with merged cells, borders and shading, inline and anchored images, text frames (drawn from their own paragraphs, tables and images at the frame's size), footnotes and endnotes, comments with their anchors, page size and margins, headers and footers including first-page and even-page variants, live page number and page count fields, and formulas (from their MathML).

Not displayed:

- Drawing shapes without text. A shape with text shows its text without the outline.
- Text frame backgrounds, borders and padding, and text that overflows a frame is not clipped.
- Embedded objects other than formulas (charts, OLE): the saved preview image is shown, or nothing when the file has none.
- Tracked changes are shown as accepted, and hidden text is left out.
- Bookmarks, image cropping, line spacing given as extra leading, multi-column sections and table default cell styles.
- Fonts embedded in the file; the viewer uses installed or caller-provided fonts.

The parser lists what it skipped in `model.metadata.warnings`. Its side of the import is described in [OpenDocument input](https://github.com/extend-hq/duke-office/blob/main/docs/opendocument.md).

## Quick Start

### Vanilla JavaScript

Mount a viewer in an existing element using a browser bundler such as Vite. The viewer uses a bundled Preact renderer and creates a `div` in the regular DOM.

Run `pnpm dev` from the repository root and open `/vanilla.html` on the local playground URL to try the standalone demo.

#### Open a document from a URL

```html
<div id="viewer" style="height: 600px; overflow: auto"></div>
<script type="module" src="/main.js"></script>
```

```js
import { createDocxViewer } from "@extend-ai/react-docx/vanilla";

const viewer = createDocxViewer(document.getElementById("viewer"), {
  src: "/document.docx",
});
```

The URL must be accessible to the browser. A document on another origin needs appropriate CORS headers. The viewer defaults to `mode: "read-only"`; use `mode: "edit"` to enable editing.

You can also construct an instance directly:

```js
import { DocxViewer } from "@extend-ai/react-docx/vanilla";

const viewer = new DocxViewer(document.getElementById("viewer"), {
  src: "/document.docx",
  mode: "edit",
});
```

#### Open a local document

This example starts with an empty viewer and loads a document selected by the user:

```html
<input id="file" type="file" accept=".docx,.doc" />
<div id="viewer" style="height: 600px; overflow: auto"></div>
<script type="module" src="/main.js"></script>
```

```js
import { createDocxViewer } from "@extend-ai/react-docx/vanilla";

const viewer = createDocxViewer(document.getElementById("viewer"), {
  emptyState: "Choose a document to preview.",
});

document.getElementById("file").addEventListener("change", (event) => {
  const file = event.currentTarget.files?.[0];
  if (file) viewer.setOptions({ file });
});
```

`file` accepts a `File`, `Blob`, or `ArrayBuffer`. A `File` uses its own name by default; a `Blob` or `ArrayBuffer` uses `document.docx` unless `fileName` is supplied. An explicit `fileName` must end in one of the [supported extensions](#supported-formats), such as `.docx`, `.doc` or `.odt`.

#### Read state and control the viewer

Subscribe to loading, errors, pagination, editing, and other controller updates:

```js
const unsubscribe = viewer.subscribe((controller) => {
  if (controller.isLoading) {
    console.log("Loading document");
  } else if (controller.error) {
    console.error(controller.error);
  } else if (controller.hasDocument) {
    console.log(controller.fileName, controller.currentPage, controller.totalPages);
  }
});
```

Read the current controller when invoking commands. For example, after the document has loaded:

```js
viewer.setOptions({ mode: "edit" });

const controller = viewer.getController();
if (controller?.hasDocument && !controller.isLoading) {
  controller.setZoom("fit-width");
  controller.exportDocx();
}
```

`exportDocx()` downloads the current document in the browser, and `getDocxBytes()` resolves to the same bytes as an `ArrayBuffer` for saving elsewhere, such as uploading to your own storage. The controller also exposes commands such as `undo()`, `redo()`, and `setDocumentTheme()`.

Change options or load another document with `setOptions`:

```js
viewer.setOptions({ mode: "read-only", pageGapBackgroundColor: "#f3f4f6" });
viewer.setOptions({ src: "/another-document.docx", fileName: undefined });
```

Supplying `file` clears the previous `src`, and supplying `src` clears the previous `file`. Passing both in the same update throws. An explicit `fileName` remains in effect until changed or cleared with `fileName: undefined`. Changing the source, its name, parsed document, or starter model creates a fresh controller; other viewer options update the existing viewer.

The `initialDocumentTheme` option applies when a controller is created. To change the current document's theme and retain it when loading another source:

```js
viewer.setOptions({ initialDocumentTheme: "dark" });
viewer.getController()?.setDocumentTheme("dark");
```

When the viewer is no longer needed, unsubscribe and release its resources:

```js
unsubscribe();
viewer.destroy();
```

`createDocxViewer` returns an instance with these methods:

- `getController()` returns the latest `DocxVanillaViewerController`, or `null` before it is available and after destruction. The controller includes the editor's commands and state, plus `isLoading`, `error`, and `hasDocument`.
- `subscribe(listener)` reports controller updates and immediately calls the listener when a controller is available. It returns an unsubscribe function; updates can be coalesced.
- `setOptions(options)` merges new options into the current configuration.
- `reload()` discards the current viewer state and reloads the configured source.
- `destroy()` unmounts the viewer, removes its element, and releases listeners. It is safe to call more than once.

`DocxVanillaViewerOptions` supports page virtualization, zoom, themes, page colors, tracked changes, comments, and context menus. `emptyState`, `loadingState`, `errorState`, and custom card and context-menu renderers accept text or DOM nodes. The vanilla entry also exports `parseDocxForViewer`, `setWasmSource`, and `initWasm`.

### Read-only viewer

Starting in v0.10.0, the intended pattern for read-only viewing is
`useDocxEditor` with `DocxEditorViewer mode="read-only"`. Use the same component
with `mode="edit"` when editing is needed.

```tsx
import { DocxEditorViewer, useDocxEditor } from "@extend-ai/react-docx";

export function ReadOnlyDocxExample() {
  const editor = useDocxEditor();

  return (
    <div style={{ display: "grid", gap: 12 }}>
      <input
        type="file"
        accept=".docx"
        onChange={(event) => {
          const file = event.target.files?.[0];
          if (file) {
            void editor.importDocxFile(file);
          }
        }}
      />

      <DocxEditorViewer editor={editor} mode="read-only" />
    </div>
  );
}
```

For an already parsed document, initialize the controller with
`useDocxEditor({ document })`. For a prebuilt document model, use
`useDocxEditor({ starterModel: model })`. To start from a raw buffer, call
`parseDocxForViewer(buffer)` and pass the resulting `document` to the hook.
These options set the initial document; use `editor.importDocxFile(file)` to
load a different document into an existing controller.

### Full editor/viewer

Use `useDocxEditor` when you want import/export controls, document theme state, selection-aware editing commands, pagination state, and a customizable document canvas.

```tsx
import * as React from "react";
import {
  DocxEditorViewer,
  useDocxDocumentTheme,
  useDocxEditor,
  useDocxPagination,
} from "@extend-ai/react-docx";

export function EditorExample() {
  const editor = useDocxEditor({
    initialDocumentTheme: "light",
    initialStatus: "Ready",
  });

  const { documentTheme, toggleDocumentTheme } = useDocxDocumentTheme(editor);
  const { pagination } = useDocxPagination(editor);

  return (
    <div style={{ display: "grid", gap: 12 }}>
      <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
        <input
          type="file"
          accept=".docx"
          onChange={(event) => {
            const file = event.target.files?.[0];
            if (file) {
              void editor.importDocxFile(file);
            }
          }}
        />

        <button type="button" onClick={() => editor.exportDocx()}>
          Export DOCX
        </button>

        <button type="button" onClick={() => toggleDocumentTheme()}>
          Theme: {documentTheme}
        </button>

        <span>
          Page {pagination.currentPage} / {pagination.totalPages}
        </span>

        <span>{editor.status}</span>
      </div>

      <DocxEditorViewer
        editor={editor}
        mode="edit"
        pageBackgroundColor="#ffffff"
        pageGapBackgroundColor="transparent"
      />
    </div>
  );
}
```

## Thumbnail-only rendering

Use the imperative renderer when a cover or page preview is needed before the
full viewer mounts. The parsed document can be passed to `useDocxEditor` later,
so the source is read and parsed only once.

```tsx
import {
  createDocxThumbnailRenderer,
  parseDocxForViewer,
  useDocxEditor,
} from "@extend-ai/react-docx";

const document = await parseDocxForViewer(file, {
  loadEmbeddedFonts: false,
});
const renderer = createDocxThumbnailRenderer(document, {
  scheduling: "immediate",
  pixelRatio: 1,
  pageIndexes: [0],
});
const cover = await renderer.renderPage(0, {
  maxWidth: 240,
  output: "blob",
});

function FullEditor() {
  const editor = useDocxEditor({ document });
  return <DocxEditorViewer editor={editor} />;
}
```

## Responsive zoom

`DocxEditorViewer` accepts numeric percentages and responsive zoom modes.
Responsive modes remain selected while the viewer recalculates their resolved
percentage as its viewport or page layout changes.

```tsx
<DocxEditorViewer
  editor={editor}
  mode="read-only"
  defaultZoom="fit-width"
/>
```

Use `zoom` with `onZoomChange` for a controlled viewer, or `defaultZoom` for an
uncontrolled viewer. The available modes are `"automatic"`, `"fit-page"`, and
`"fit-width"`. Custom editor toolbars can use `editor.setZoom(level)`,
`editor.getZoom()`, and `editor.getResolvedZoom()`. When zooming in or out from
a responsive mode, calculate the next numeric percentage from
`editor.getResolvedZoom()` and pass it to `editor.setZoom()`.

`renderPage` supports `canvas`, `blob`, and `imageBitmap` output. Pass `canvas`
to draw into a caller-owned canvas without an encoding round trip. Its timings
separate pagination, page mounting, rasterization, and encoding; the parsed
document timings separately expose file reading, parsing, model construction,
and embedded-font loading. Use `loadEmbeddedFonts: "defer"` to load fonts later
through `document.loadEmbeddedFonts()`. The renderer also accepts an existing
`DocModel` directly when the OOXML package is not needed.

## Examples

See `@extend-ai/react-docx` in action in these live [Extend UI](https://www.extend.ai/ui) examples. Click a screenshot to open the demo and integration docs.

### [DOCX Viewer](https://www.extend.ai/ui/docs/components/docx-viewer)

Preview paginated documents with zoom and page navigation.

[![DOCX viewer with a paginated document and zoom controls](https://raw.githubusercontent.com/extend-hq/react-docx/main/docs/readme-assets/extend-ui-docx-viewer.png)](https://www.extend.ai/ui/docs/components/docx-viewer)

### [DOCX Editor](https://www.extend.ai/ui/docs/components/docx-editor)

Try the experimental editor with document formatting, tracked changes, and export.

[![DOCX editor with a document and formatting toolbar](https://raw.githubusercontent.com/extend-hq/react-docx/main/docs/readme-assets/extend-ui-docx-editor.png)](https://www.extend.ai/ui/docs/components/docx-editor)

## Caller fonts

The viewer prepares shared fallbacks for Calibri, Arial, Times New Roman, Courier New, Aptos and Aptos Narrow before pagination. It loads only requested families, preserving embedded and installed originals. Chart SVG images embed the supported font families they use because image documents cannot inherit the page's fonts. Font payloads are lazy chunks; deploy them alongside the viewer. Redistribution notices are in `dist/Office-Font-Licenses.txt`.

Fonts embedded in a DOCX load automatically by default. Caller-provided fonts
must be available in `document.fonts` before layout uses them. When adding or
removing fonts after parsing or mounting, call `refreshDocxFontMetrics()` after
the change to refresh cached text measurements and mounted viewers.

```tsx
import { refreshDocxFontMetrics } from "@extend-ai/react-docx";

async function attachViewerFont(face: FontFace) {
  await face.load();
  document.fonts.add(face);
  refreshDocxFontMetrics();

  return () => {
    document.fonts.delete(face);
    refreshDocxFontMetrics();
  };
}
```

Provide matching font data and descriptors for each required weight and style.
If a reference renderer uses different vertical metrics for the same font,
the caller can supply verified `ascentOverride`, `descentOverride`, and
`lineGapOverride` descriptors on the `FontFace`. These affect browser layout
as well as viewer measurements. Bind such a profile to the actual font bytes
and reference environment; a family name or document charset alone does not
establish the correct metrics.
The caller owns loading and cleanup. Load fonts before creating a standalone
`createDocxThumbnailRenderer`; after changing fonts, dispose and recreate that
renderer to refresh its captured pagination.

A font embedded in a DOCX is used only for that document's text. It is
registered in `document.fonts` under a name unique to the document, so a file
that embeds a font called "Calibri" does not change Calibri anywhere else on
your page or in another open document.

## Documents from people you do not trust

A DOCX can link to pictures instead of containing them. They are loaded from
their addresses by default, which tells the server behind each
address that the document was opened, and from where. Set `loadExternalImages`
to `false` to draw an empty frame of the same size instead:

```tsx
const editor = useDocxEditor({ loadExternalImages: false });
const { model } = useDocxModel(buffer, { loadExternalImages: false });
const document = await parseDocxForViewer(file, { loadExternalImages: false });
const viewer = createDocxViewer(container, { src, loadExternalImages: false });
```

Pictures stored in the file are drawn either way, and exporting the document
keeps the links. `useDocxEditor` and the vanilla viewer read the option on each
import, so a change applies to the next document that is opened.

A Content Security Policy is a useful second layer. With
`img-src 'self' data: blob:`, the browser refuses outside pictures whatever the
viewer asks for. Pass `loadEmbeddedFonts: false` as well if you do not want the
browser to load fonts that come from the file.

## Thumbnail Hook

The library can expose page thumbnails so you can build your own page strip, mini-map, or navigation UI. Thumbnail painting can render from the live page surface when it is mounted, or from an offscreen one-page surface when viewer virtualization has unmounted that page.

```tsx
import * as React from "react";
import {
  DocxEditorViewer,
  useDocxEditor,
  useDocxPageThumbnails,
} from "@extend-ai/react-docx";

export function ThumbnailExample() {
  const editor = useDocxEditor();
  const { thumbnails } = useDocxPageThumbnails(editor, {
    maxWidthPx: 160,
    maxHeightPx: 220,
    pixelRatio: 2,
    minRasterIntervalMs: 40,
    pageIndexes: [0, 1, 2, 3, 4, 5],
    renderWindow: {
      visiblePageIndexes: [0, 1, 2],
      prefetchPageIndexes: [3, 4, 5],
    },
  });

  return (
    <div style={{ display: "grid", gridTemplateColumns: "180px 1fr", gap: 16 }}>
      <div style={{ display: "grid", gap: 12, alignContent: "start" }}>
        {thumbnails.map((thumbnail) => (
          <canvas
            key={thumbnail.pageIndex}
            ref={thumbnail.canvasRef}
            width={thumbnail.pixelWidthPx}
            height={thumbnail.pixelHeightPx}
            style={{
              width: thumbnail.widthPx,
              height: thumbnail.heightPx,
              border: "1px solid #ddd",
            }}
          />
        ))}
      </div>

      <DocxEditorViewer editor={editor} />
    </div>
  );
}
```

Notes:

- Thumbnail canvases can stay attached in a virtualized sidebar; only canvases you mount request paint work.
- Use `renderWindow.visiblePageIndexes` for thumbnails currently visible in your sidebar, and `renderWindow.prefetchPageIndexes` to warm nearby pages after visible work.
- Use `pageIndexes` as a hard render set when unlisted pages must remain metadata-only. It is distinct from the priority hints in `renderWindow`.
- Call `thumbnail.renderToCanvas(canvas, { scheduling: "immediate" })` for a visible cover that must bypass idle scheduling.
- `minRasterIntervalMs` controls repeat renders for the same canvas. Lower values are useful when the consumer already limits thumbnail work to a small visible window.
- Thumbnail sizing is bounded by `maxWidthPx` and `maxHeightPx`, so downstream UIs can bias toward portrait thumbnail rails.
- Thumbnails use a direct layout/model canvas renderer first; if a page has no usable snapshot, the hook falls back to an isolated offscreen page surface.

## Useful Hooks

`@extend-ai/react-docx` exports several hooks for wiring custom UI around the viewer:

- `useDocxDocumentTheme(editor)` for light/dark document mode
- `useDocxPagination(editor)` for current page and total page count
- `useDocxPageLayout(editor)` for page size, margins, columns, and viewport defaults
- `useDocxPageThumbnails(editor, options)` for rendering page previews into your own canvases
- `useDocxParagraphStyles(editor)` for available paragraph styles and style selection
- `useDocxLineSpacing(editor)` for selected line spacing state
- `useDocxBorders(editor)` for paragraph/table border presets
- `useDocxFormFields(editor)` for DOCX form-field state and updates
- `useDocxTrackChanges(editor)` for tracked-change state plus safe
  `acceptChange` / `rejectChange` actions
- `useDocxComments(editor)` for comment state, selected-range comment creation,
  and resolve/reopen actions
- `useDocxImageWrapMenu(editor)` for image wrapping controls

In edit mode, `showTrackedChanges` keeps the document editable with either
`revisionDisplay="inline"` or `revisionDisplay="balloons"`. Deleted content
is display-only. Showing markup does not turn on tracking for manual edits.
Use `mode="read-only"` to disable editing.

The viewer hooks have their own review limits. Accept/reject currently
supports a single top-level, text-only `w:ins` or `w:del`; comment creation
supports one non-empty plain-text range in a top-level paragraph. Moves,
formatting revisions, fields, hyperlinks, tables, nested revisions, drawings,
and cross-paragraph ranges return an `unsupported`, `stale`, or `unsafe-xml`
result without changing the document. Successful actions participate in the
editor's normal undo/redo history. Pass the current `DocxTrackedChange` or
`DocxComment` object back to its action; handles are document- and
source-scoped, so a handle retained across an import or conflicting edit
returns `stale` instead of targeting a reused OOXML id.

## Lower-level APIs

The package also re-exports the lower-level internals used by the viewer:

- OOXML parsing from `@extend-ai/react-docx-ooxml-core`
- Document model helpers from `@extend-ai/react-docx-doc-model`
- Editing operations from `@extend-ai/react-docx-editor-ops`
- Layout primitives from `@extend-ai/react-docx-layout-engine`
- Layout/core snapshot helpers from `@extend-ai/react-docx-layout-core`
- DOCX serialization from `@extend-ai/react-docx-serializer`

This means you can build your own pipeline, for example:

```ts
import { buildDocModel, parseDocx, serializeDocx } from "@extend-ai/react-docx";

const pkg = await parseDocx(arrayBuffer);
const model = buildDocModel(pkg);
const output = serializeDocx(model, pkg);
```

## Viewer Notes

- `DocxEditorViewer` supports `mode="edit"` and `mode="read-only"`. A view-only document (OpenDocument text) is rendered read-only in either mode.
- `pageBackgroundColor` controls the page surface color.
- `pageGapBackgroundColor` controls the area between pages and defaults to transparent.
- In read-only dark document mode, the viewer uses an inversion-based night reader path so document content inverts cleanly while images keep their hues.

## License

See the repository license for usage terms.
