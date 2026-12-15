import { afterEach, describe, expect, it, vi } from "vitest";
import { normalizeDocModel } from "../../packages/doc-model/src/normalize";
import type { DocModel, ImageRunNode } from "../../packages/doc-model/src/types";
import { buildDocumentPageNodeSegments } from "../../packages/react-viewer/src/editor";
import { inlineDrawingEffectMargins } from "../../packages/react-viewer/src/inline-drawing-layout";

const picture = (rotationDegrees: number): ImageRunNode => ({
  type: "image",
  widthPx: 600,
  heightPx: 450,
  src: `data:image/svg+xml;charset=utf-8,${encodeURIComponent('<svg><image href="data:image/jpeg;base64,"/></svg>')}`,
  presentation: { transform: { rotationDegrees }, transformApplied: true },
});

const pageCount = (rotationDegrees: number): number => buildDocumentPageNodeSegments({
  nodes: [{ type: "paragraph", children: [picture(rotationDegrees), picture(rotationDegrees)] }],
  metadata: { sourceParts: 0, warnings: [], headerSections: [], footerSections: [] },
} as DocModel, 930, 605, undefined, undefined, { allowParagraphLineSplitting: true }).length;

describe("rotated inline pictures", () => {
  afterEach(() => vi.unstubAllGlobals());

  it("reserve their rotated box", () => {
    expect(inlineDrawingEffectMargins(picture(90)))
      .toEqual({ marginLeft: -75, marginRight: -75, marginTop: 75, marginBottom: 75 });
    expect(inlineDrawingEffectMargins(picture(180))).toEqual({});
  });

  it("paginate with their rotated height", () => {
    vi.stubGlobal("OffscreenCanvas", class {
      getContext() { return { font: "", measureText: (text: string) => ({ width: text.length * 8 }) }; }
    });
    expect(pageCount(0)).toBe(1);
    expect(pageCount(90)).toBe(2);
  });

  it("ignore the EXIF orientation of the embedded picture", () => {
    const model = normalizeDocModel({
      nodes: [{ type: "paragraph", children: [picture(90)] }],
      metadata: { sourceParts: 0, warnings: [], headerSections: [], footerSections: [] },
    } as DocModel);
    expect(decodeURIComponent(JSON.stringify(model))).toContain("image-orientation:none");
  });
});
