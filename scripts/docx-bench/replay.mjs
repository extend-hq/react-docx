import fs from "node:fs";
import {
  openDocxAgentDocument,
  createDocxAgent,
} from "../../packages/react-viewer/dist/agent.js";
const root = "output/docx-bench",
  id = process.argv[2];
if (
  !fs
    .readFileSync("scripts/docx-bench/tasks.txt", "utf8")
    .split("\n")
    .includes(id) ||
  !id
)
  throw Error("Unknown task");
const dir = root + "/replay/" + id;
fs.mkdirSync(dir + "/output", { recursive: true });
const events = fs
  .readFileSync(root + "/runs/" + id + "/events.jsonl", "utf8")
  .trim()
  .split("\n")
  .map(JSON.parse);
const src = root + "/upstream/tasks/" + id + "/environment/files/";
const files = fs.readdirSync(src),
  docs = new Map();
let store, agent;
for (const event of events) {
  for (const { name, args } of event.calls || []) {
    try {
      if (name === "open_document") {
        if (!files.includes(args.file) && args.file !== "blank")
          throw Error("Unknown source");
        if (!docs.has(args.file))
          docs.set(
            args.file,
            await openDocxAgentDocument(
              fs.readFileSync(
                args.file === "blank" ? root + "/blank.docx" : src + args.file
              )
            )
          );
        store = docs.get(args.file);
        agent = createDocxAgent(store, {
          edits: "apply",
          trackChanges: args.author
            ? { author: args.author, date: args.date }
            : false,
          commentAuthor: args.commentAuthor,
          commentDate: args.date,
        });
      } else if (name === "docx_edit") {
        const r = await agent.callTool(name, args);
        console.log(
          JSON.stringify({
            turn: event.turn,
            status: r.content[0].text.slice(0, 220),
          })
        );
      } else if (name === "save_document") {
        if (!/^[^/\\]+\.docx$/i.test(args.name))
          throw Error("Invalid output name");
        fs.writeFileSync(
          dir + "/output/" + args.name,
          new Uint8Array(await store.getDocxBytes())
        );
      } else if (name === "write_answer")
        fs.writeFileSync(dir + "/output/answer.md", args.markdown);
    } catch (e) {
      if (name === "save_document" || name === "write_answer") throw e;
      console.log(JSON.stringify({ turn: event.turn, error: String(e) }));
    }
  }
}
