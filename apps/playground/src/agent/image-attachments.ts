import { decodeImageInput, type DocxToolsOptions } from "@extend-ai/react-docx/agent";

type ImageAsset = NonNullable<DocxToolsOptions["imageAssets"]>[string];
const MAX_IMAGE_BYTES = 16 * 1024 * 1024;
const MAX_TOTAL_BYTES = 32 * 1024 * 1024;
const MAX_IMAGES = 8;

export interface ChatImage {
  id: string;
  name: string;
  status: "loading" | "ready" | "failed";
  error?: string;
}

function encode(bytes: Uint8Array): string {
  const chunks = [];
  // Complete base64 groups let the chunks join without intermediate padding.
  const size = 3 * 8192;
  for (let i = 0; i < bytes.length; i += size) {
    chunks.push(btoa(String.fromCharCode(...bytes.subarray(i, i + size))));
  }
  return chunks.join("");
}

/** Only the local tool receives the image bytes. The transcript keeps the display names. */
export function createImageAttachments(publish: () => void) {
  const images = new Map<string, { info: ChatImage; size: number; asset?: ImageAsset }>();
  let sequence = 0;
  return {
    get items() {
      return Array.from(images.values(), entry => entry.info);
    },
    get assets() {
      const assets: Record<string, ImageAsset> = {};
      for (const [id, entry] of images) {
        if (entry.asset) assets[id] = entry.asset;
      }
      return assets;
    },
    async add(files: readonly File[]) {
      if (images.size > MAX_IMAGES) return;
      const pending = [];
      let bytes = Array.from(images.values()).reduce((sum, image) => sum + image.size, 0);
      for (const file of files) {
        const id = `image-${++sequence}`;
        const name = file.name;
        const error = images.size >= MAX_IMAGES ? "Attach up to 8 images at a time."
          : file.size === 0 ? "This image is empty."
          : file.size > MAX_IMAGE_BYTES ? "Each image must be 16 MiB or smaller."
          : bytes + file.size > MAX_TOTAL_BYTES ? "Attach up to 32 MiB of images at a time."
          : undefined;
        if (error) {
          images.set(id, { info: { id, name, status: "failed", error }, size: 0 });
          if (images.size > MAX_IMAGES) break;
          continue;
        }
        bytes += file.size;
        images.set(id, { info: { id, name, status: "loading" }, size: file.size });
        pending.push({ id, file });
      }
      publish();
      for (const { id, file } of pending) {
        if (!images.has(id)) continue;
        try {
          const buffer = await file.arrayBuffer();
          if (!images.has(id)) continue;
          const dataBase64 = encode(new Uint8Array(buffer));
          const { contentType } = decodeImageInput(dataBase64);
          images.set(id, {
            info: { id, name: file.name, status: "ready" },
            size: file.size,
            asset: { dataBase64, contentType },
          });
        } catch (error) {
          if (!images.has(id)) continue;
          images.set(id, {
            info: {
              id, name: file.name, status: "failed",
              error: error instanceof Error ? error.message : "Could not read image.",
            },
            size: 0,
          });
        }
        publish();
      }
    },
    remove(id: string) {
      if (images.delete(id)) publish();
    },
    clear() {
      images.clear();
    },
  };
}
