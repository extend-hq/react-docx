import type { DocModel } from "@extend-ai/react-docx";

/** File name shown for the sample document both playgrounds open with. */
export const WELCOME_FILE_NAME = "Welcome.docx";

type SampleRunStyle = {
  fontFamily?: string;
  fontSizePt?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
};

type SampleHeadingLevel = 1 | 2 | 3;

const BODY_RUN_STYLE = {
  fontFamily: "Calibri",
  fontSizePt: 11,
  color: "#111827",
} satisfies SampleRunStyle;

/** How a heading of each level looks, in the sample and in its styles alike. */
const HEADING_RUN_STYLES: Record<SampleHeadingLevel, SampleRunStyle> = {
  1: { fontFamily: "Georgia", fontSizePt: 26, bold: true },
  2: { fontSizePt: 14, bold: true },
  3: { fontSizePt: 12, bold: true },
};

function paragraph(text: string, style: SampleRunStyle = {}) {
  return {
    type: "paragraph" as const,
    children: [
      {
        type: "text" as const,
        text,
        style: { ...BODY_RUN_STYLE, ...style },
      },
    ],
  };
}

/**
 * A heading in more than looks. It carries the heading style, so it is named
 * in the Styles box and listed in an outline, and text added after it starts
 * as body text instead of taking on the heading's size and weight.
 */
function heading(
  level: SampleHeadingLevel,
  text: string,
  style: SampleRunStyle = {}
) {
  return {
    ...paragraph(text, { ...HEADING_RUN_STYLES[level], ...style }),
    style: {
      headingLevel: level,
      styleId: `Heading${level}`,
      styleName: `Heading ${level}`,
    },
  };
}

/** The welcome document shared by the React and vanilla playgrounds. */
export function createWelcomeDocumentModel(): DocModel {
  return {
    nodes: [
      heading(1, "DOCX playground"),
      paragraph(
        "Click the text to edit it, or use Open to load a DOCX."
      ),
      paragraph(""),
      heading(2, "Preview and download"),
      paragraph(
        "Turn on Read only to preview the document. Use Download to save a DOCX."
      ),
    ],
    metadata: {
      sourceParts: 1,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [
        {
          id: "Normal",
          name: "Body",
          isDefault: true,
          runStyle: { fontFamily: "Calibri", fontSizePt: 11 },
        },
        ...([1, 2, 3] as const).map((level) => ({
          id: `Heading${level}`,
          name: `Heading ${level}`,
          headingLevel: level,
          isPrimary: true,
          runStyle: { ...BODY_RUN_STYLE, ...HEADING_RUN_STYLES[level] },
        })),
      ],
      defaultParagraphStyleId: "Normal",
    },
  };
}
