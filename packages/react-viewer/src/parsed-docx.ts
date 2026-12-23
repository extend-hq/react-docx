import type { DocModel } from "@extend-ai/react-docx-doc-model";
import type { OoxmlPackage } from "@extend-ai/react-docx-ooxml-core";
import { invalidateFontMetrics } from "./font-metrics";
import { loadEmbeddedFontFaces, nameEmbeddedFonts } from "./embedded-fonts";
import { awaitDocumentFonts } from "./document-fonts";
import {
  importDocxBuffer,
  type DocxImportOptions,
  type DocxImportResult,
} from "./docx-import";

export type DocxViewerSource = ArrayBuffer | ArrayBufferView | Blob;

export interface ParseDocxForViewerOptions extends DocxImportOptions {
  loadEmbeddedFonts?: boolean | "defer";
  fileName?: string;
}

export interface ParsedDocxPerformanceTimings {
  fileReadMs: number;
  parseMs: number;
  modelConstructionMs: number;
  fontLoadingMs: number;
  totalMs: number;
}

export interface ParsedDocxDocument {
  readonly model: DocModel;
  readonly package: OoxmlPackage;
  readonly source: DocxImportResult["source"];
  readonly fileName?: string;
  readonly timings: ParsedDocxPerformanceTimings;
  readonly embeddedFontsLoaded: boolean;
  loadEmbeddedFonts(): Promise<void>;
  dispose(): void;
}

function now(): number {
  return typeof performance !== "undefined" &&
    typeof performance.now === "function"
    ? performance.now()
    : Date.now();
}

async function sourceToArrayBuffer(
  source: DocxViewerSource
): Promise<ArrayBuffer> {
  if (source instanceof ArrayBuffer) {
    return source;
  }
  if (ArrayBuffer.isView(source)) {
    return source.buffer.slice(
      source.byteOffset,
      source.byteOffset + source.byteLength
    ) as ArrayBuffer;
  }
  return source.arrayBuffer();
}

export async function parseDocxForViewer(
  source: DocxViewerSource,
  options: ParseDocxForViewerOptions = {}
): Promise<ParsedDocxDocument> {
  const startedAt = now();
  const readStartedAt = now();
  const buffer = await sourceToArrayBuffer(source);
  const readFinishedAt = now();
  const importResult = await importDocxBuffer(buffer, {
    signal: options.signal,
    transferBuffer: options.transferBuffer ?? !(source instanceof ArrayBuffer),
    useWorker: options.useWorker,
    include3dModels: options.include3dModels,
    loadExternalImages: options.loadExternalImages,
  });
  // The names have to be on the model before anyone copies it, even when the
  // fonts themselves are loaded later.
  nameEmbeddedFonts(importResult.model, importResult.package);
  const importFinishedAt = now();
  let faces: FontFace[] = [];
  let fontLoadingMs = 0;
  let fontLoadingComplete = false;
  let fontLoadPromise: Promise<void> | undefined;

  const dispose = (): void => {
    if (typeof document !== "undefined" && "fonts" in document) {
      faces.forEach((face) => {
        try {
          document.fonts.delete(face);
        } catch {
          // Best-effort cleanup.
        }
      });
    }
    if (faces.length > 0) {
      invalidateFontMetrics();
    }
    faces = [];
  };

  const loadEmbeddedFonts = (): Promise<void> => {
    if (fontLoadPromise) {
      return fontLoadPromise;
    }
    fontLoadPromise = (async () => {
      if (
        typeof document === "undefined" ||
        !("fonts" in document)
      ) {
        fontLoadingComplete = true;
        return;
      }
      const fontStartedAt = now();
      const loaded = await loadEmbeddedFontFaces(
        importResult.model,
        importResult.package
      );
      loaded.faces.forEach((face) => document.fonts.add(face));
      if (loaded.faces.length > 0) {
        invalidateFontMetrics();
      }
      faces = loaded.faces;
      await awaitDocumentFonts(importResult.model, loaded.families);
      fontLoadingMs += now() - fontStartedAt;
      fontLoadingComplete = true;
    })();
    return fontLoadPromise;
  };

  if (options.loadEmbeddedFonts === false || options.loadEmbeddedFonts === "defer") {
    await awaitDocumentFonts(importResult.model);
  }

  if (
    options.loadEmbeddedFonts !== false &&
    options.loadEmbeddedFonts !== "defer"
  ) {
    await loadEmbeddedFonts();
  }

  const nonFontTotalMs = importFinishedAt - startedAt;
  const timings: ParsedDocxPerformanceTimings = {
    fileReadMs: readFinishedAt - readStartedAt,
    parseMs: importResult.timings?.parseMs ?? importFinishedAt - readFinishedAt,
    modelConstructionMs: importResult.timings?.buildModelMs ?? 0,
    get fontLoadingMs() {
      return fontLoadingMs;
    },
    get totalMs() {
      return nonFontTotalMs + fontLoadingMs;
    },
  };

  return {
    model: importResult.model,
    package: importResult.package,
    source: importResult.source,
    fileName:
      options.fileName ??
      (typeof File !== "undefined" && source instanceof File
        ? source.name
        : undefined),
    timings,
    get embeddedFontsLoaded() {
      return fontLoadingComplete;
    },
    loadEmbeddedFonts,
    dispose,
  };
}
