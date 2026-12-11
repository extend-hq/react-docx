import { createDocxMemoryStore, type DocxDocumentStore } from "@extend-ai/react-docx-agent";
import { buildDocModelFromBytes } from "@extend-ai/react-docx-doc-model";
import { serializeDocx } from "@extend-ai/react-docx-serializer";

export * from "@extend-ai/react-docx-agent";

/** Opens a DOCX for server-side editing and retains its package for export. */
export async function openDocxAgentDocument(bytes: ArrayBuffer | Uint8Array): Promise<
  DocxDocumentStore & { getDocxBytes(): Promise<ArrayBuffer> }
> {
  const { model, package: originalPackage } = await buildDocModelFromBytes(bytes);
  const store = createDocxMemoryStore(model, { getPackage: () => originalPackage, serialize: value => serializeDocx(value, originalPackage) });
  return { ...store, getDocxBytes: store.getDocxBytes! };
}
