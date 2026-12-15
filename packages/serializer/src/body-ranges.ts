import { scanBalancedXml, xmlAttribute, type DocModel } from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";

const marker =
  /^w:(?:bookmark(?:Start|End)|(?:comment|moveFrom|moveTo)Range(?:Start|End)|perm(?:Start|End))$/;

function bodyChildren(xml: string) {
  const scan = scanBalancedXml(xml);
  const body = scan.elements.find((el) => el.tagName === "w:body");
  if (scan.malformed || !body) return [];
  return scan.elements.filter((el) => el.parentStart === body.start);
}

const block = (el: { tagName: string }) => el.tagName === "w:p" || el.tagName === "w:tbl";

/** Ranges can start or end between blocks, outside every retained paragraph and table. */
export function bodyRanges(model: DocModel, base?: OoxmlPackage) {
  const name = model.metadata.sourcePartNames?.document ?? "word/document.xml";
  const source = base?.parts.get(name)?.content;
  if (
    !source ||
    !/<w:(?:bookmark|commentRange|moveFromRange|moveToRange|perm)(?:Start|End)\b/.test(source)
  )
    return;
  const children = bodyChildren(source);
  if (!children.some((el) => marker.test(el.tagName))) return;
  const positions = new Map<number, number>();
  model.nodes.forEach((node, index) => {
    const id = node.blockId?.match(/\/body\/(\d+)$/);
    if (id) positions.set(Number(id[1]), index);
  });
  const markers: { position: number; xml: string }[] = [];
  const deleted = new Set(model.metadata.commentEdits?.deletedIds);
  let index = 0;
  for (const child of children) {
    if (block(child)) index++;
    if (!marker.test(child.tagName)) continue;
    if (child.tagName.startsWith("w:commentRange") &&
        deleted.has(Number(xmlAttribute(child.openTag, "w:id")))) continue;
    const before = positions.get(index - 1);
    const after = positions.get(index);
    const position =
      child.tagName.endsWith("End") && before !== undefined
        ? before + 1
        : after ?? (before === undefined ? undefined : before + 1);
    if (position !== undefined)
      markers.push({ position, xml: source.slice(child.start, child.end) });
  }
  if (!markers.length) return;
  markers.sort((a, b) => a.position - b.position);

  function restore(xml: string) {
    const children = bodyChildren(xml);
    const blocks = children.filter(block);
    if (blocks.length !== model.nodes.length) return xml;
    const existing = new Set(
      children.filter((el) => marker.test(el.tagName)).map((el) => xml.slice(el.start, el.end))
    );
    let cursor = 0;
    let restored = "";
    for (const item of markers) {
      if (existing.has(item.xml)) continue;
      const at = blocks[item.position]?.start ?? blocks.at(-1)?.end;
      if (at === undefined) continue;
      restored += xml.slice(cursor, at) + item.xml;
      cursor = at;
    }
    return restored + xml.slice(cursor);
  }
  return { name, restore };
}
