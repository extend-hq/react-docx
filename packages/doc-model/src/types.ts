export type ParagraphAlignment = "left" | "center" | "right" | "justify";
export type HeadingLevel = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9;

export interface TextRunBorderStyle {
  type: string;
  color?: string;
  sizeEighthPt?: number;
  spacePt?: number;
  frame?: boolean;
  shadow?: boolean;
}

export type TextLigatures =
  | "none"
  | "standard"
  | "contextual"
  | "historical"
  | "discretional"
  | "standardContextual"
  | "standardHistorical"
  | "contextualHistorical"
  | "standardDiscretional"
  | "contextualDiscretional"
  | "historicalDiscretional"
  | "standardContextualHistorical"
  | "standardContextualDiscretional"
  | "standardHistoricalDiscretional"
  | "contextualHistoricalDiscretional"
  | "all";

export interface TextStyle {
  textShadow?: TextShadow;
  textOutline?: TextOutline;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  allCaps?: boolean;
  smallCaps?: boolean;
  color?: string;
  highlight?: string;
  backgroundColor?: string;
  fontSizePt?: number;
  fontSizeCsPt?: number;
  /** Resolved single-family fallback retained for backwards compatibility. */
  fontFamily?: string;
  /** @internal Import-time fallback used to detect fontFamily edits. */
  sourceFontFamily?: string;
  /** Explicit OOXML w:rFonts slots. */
  fontFamilyAscii?: string;
  fontFamilyHAnsi?: string;
  fontFamilyEastAsia?: string;
  fontFamilyCs?: string;
  fontThemeAscii?: string;
  fontThemeHAnsi?: string;
  fontThemeEastAsia?: string;
  fontThemeCs?: string;
  /** @internal Concrete families resolved from the document theme per slot. */
  resolvedFontFamilyAscii?: string;
  /** @internal Concrete families resolved from the document theme per slot. */
  resolvedFontFamilyHAnsi?: string;
  /** @internal Concrete families resolved from the document theme per slot. */
  resolvedFontFamilyEastAsia?: string;
  /** @internal Concrete families resolved from the document theme per slot. */
  resolvedFontFamilyCs?: string;
  fontHint?: string;
  /** OOXML w:lang slots and complex-script direction controls. */
  language?: string;
  languageEastAsia?: string;
  languageBidi?: string;
  rightToLeft?: boolean;
  complexScript?: boolean;
  characterSpacingTwips?: number;
  /** Horizontal character width as an integer percentage; 100 is unscaled. */
  characterScalePercent?: number;
  sourceCharacterScale?: string;
  /** Minimum font size in points at which OOXML kerning is enabled. */
  kerningMinFontSizePt?: number;
  ligatures?: TextLigatures;
  contextualAlternates?: boolean;
  verticalAlign?: "superscript" | "subscript";
  runBorder?: TextRunBorderStyle;
}

export interface TextShadow {
  color: string;
  opacity: number;
  offsetXPx: number;
  offsetYPx: number;
  blurRadiusPx: number;
  sourceXml?: string;
  sourceColor?: string;
}

export interface TextOutline {
  color: string;
  opacity: number;
  widthPx: number;
  lineJoin: "round" | "bevel" | "miter";
  sourceXml?: string;
  sourceColor?: string;
}

export interface TextRunNode {
  type: "text";
  /**
   * Run text. For a run with `fieldInstruction`, Word files leave this empty
   * and OpenDocument files store the field's saved result (e.g. "7").
   */
  text: string;
  /**
   * Instruction of a dynamic field such as `PAGE` or `NUMPAGES`. The viewer
   * shows the live value in place of `text` when it can resolve one.
   */
  fieldInstruction?: string;
  style?: TextStyle;
  link?: string;
  noteReference?: {
    kind: "footnote" | "endnote";
    id: number;
  };
}

export interface ImagePaintBounds {
  xPx: number;
  yPx: number;
  widthPx: number;
  heightPx: number;
  layoutWidthPx: number;
  layoutHeightPx: number;
}

export interface ChartPoint {
  index: number;
  categories?: { level: number; label: string }[];
  value?: string;
  x?: string;
  y?: string;
  bubbleSize?: string;
}

export interface ChartData {
  title?: string | null;
  series: { name?: string | null; chartType: string; points: ChartPoint[] }[];
}

export interface ImagePropertyAttribute {
  name: string;
  value: string;
}

export interface ImagePropertyNode {
  name: string;
  attributes?: ImagePropertyAttribute[];
  children?: ImagePropertyNode[];
  text?: string;
}

export interface ImageAssetReference {
  element: string;
  kind: string;
  relationshipId?: string;
  target?: string;
  embeddedAssetAvailable: boolean;
}

export interface ImageTransform {
  rotationDegrees?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
  offsetXEmu?: number;
  offsetYEmu?: number;
  widthEmu?: number;
  heightEmu?: number;
}

export interface ImageTile {
  offsetXEmu?: number;
  offsetYEmu?: number;
  scaleX?: number;
  scaleY?: number;
  alignment?: string;
  flip?: string;
}

export interface ImageCrop {
  leftFraction?: number;
  topFraction?: number;
  rightFraction?: number;
  bottomFraction?: number;
}

export interface ImagePresentation {
  transformApplied?: boolean;
  assets?: ImageAssetReference[];
  transform?: ImageTransform;
  sourceRectangle?: ImageCrop;
  fillRectangle?: ImageCrop;
  tile?: ImageTile;
  properties?: ImagePropertyNode[];
}

export interface OfficeModel3D {
  modelRelationshipId?: string;
  linkedModelRelationshipId?: string;
  asset?: {
    partName: string;
    contentType: string;
    data?: Uint8Array;
  };
  preview?: {
    modelRelationshipId?: string | null;
    rasterRelationshipId: string;
    renderer?: string | null;
    rendererVersion?: string | null;
  };
  sourceXml: string;
}

export interface ImageRunNode {
  model3d?: OfficeModel3D;
  presentation?: ImagePresentation;
  chartData?: ChartData;
  chartPartName?: string;
  paintBounds?: ImagePaintBounds;
  /** MathML of a formula; `semanticKind` is then "formula". */
  mathMl?: string;
  blockId?: string;
  /**
   * Nested story of a text box or text frame. An OpenDocument text frame has
   * no `src` picture and is drawn from these nodes.
   */
  contentNodes?: DocNode[];
  /** Parser classification, e.g. "text_box" or "formula". */
  semanticKind?: string;
  type: "image";
  /**
   * Picture to draw. Images of OpenDocument files arrive with `data` and
   * `contentType` only; `normalizeDocModel` fills this from them.
   */
  src?: string;
  alt?: string;
  widthPx?: number;
  heightPx?: number;
  partName?: string;
  contentType?: string;
  data?: Uint8Array;
  sourceXml?: string;
  crop?: ImageCrop;
  cssFilter?: string;
  cssOpacity?: number;
  floating?: {
    xPx?: number;
    yPx?: number;
    horizontalAlign?: "left" | "center" | "right" | "inside" | "outside";
    verticalAlign?: "top" | "center" | "bottom" | "inside" | "outside";
    horizontalRelativeTo?: string;
    verticalRelativeTo?: string;
    distLPx?: number;
    distRPx?: number;
    distTPx?: number;
    distBPx?: number;
    wrapType?: "none" | "square" | "tight" | "through" | "topAndBottom";
    wrapText?: "bothSides" | "left" | "right" | "largest";
    behindDocument?: boolean;
    zIndex?: number;
  };
  syntheticTextBox?: boolean;
  textBoxText?: string;
}

export type FormFieldType = "checkbox" | "text" | "date" | "dropdown";

export type FormFieldSourceKind = "sdt" | "legacy";

export interface FormFieldOption {
  displayText: string;
  value?: string;
}

export interface FormFieldTextWidgetSettings {
  inputType?:
    | "regular"
    | "number"
    | "date"
    | "currentDate"
    | "currentTime"
    | "calculated"
    | (string & {});
  defaultText?: string;
  maxLength?: number;
  textFormat?: string;
}

export interface FormFieldCheckboxWidgetSettings {
  defaultChecked?: boolean;
  sizeMode?: "auto" | "exact";
  sizePt?: number;
}

export interface FormFieldDropdownWidgetSettings {
  defaultValue?: string;
}

export interface FormFieldWidgetSettings {
  name?: string;
  enabled?: boolean;
  calcOnExit?: boolean;
  text?: FormFieldTextWidgetSettings;
  checkbox?: FormFieldCheckboxWidgetSettings;
  dropdown?: FormFieldDropdownWidgetSettings;
}

export interface FormFieldSourcePreview {
  relationshipId: string;
  shapeId: string;
  checked: boolean;
  image: ImageRunNode;
}

export interface FormFieldRunNode {
  type: "form-field";
  fieldType: FormFieldType;
  sourceKind?: FormFieldSourceKind;
  id?: number;
  tag?: string;
  title?: string;
  placeholder?: string;
  checked?: boolean;
  value?: string;
  options?: FormFieldOption[];
  widget?: FormFieldWidgetSettings;
  checkedSymbol?: string;
  uncheckedSymbol?: string;
  style?: TextStyle;
  link?: string;
  sourceXml?: string;
  sourcePreview?: FormFieldSourcePreview;
}

export type ParagraphChildNode = TextRunNode | ImageRunNode | FormFieldRunNode;

export interface ParagraphNumbering {
  numId: number;
  ilvl: number;
}

export interface ParagraphSpacing {
  beforeTwips?: number;
  afterTwips?: number;
  beforeAutoSpacing?: boolean;
  afterAutoSpacing?: boolean;
  lineTwips?: number;
  lineRule?: "auto" | "exact" | "atLeast";
}

export interface ParagraphIndent {
  leftTwips?: number;
  rightTwips?: number;
  firstLineTwips?: number;
  hangingTwips?: number;
}

export interface ParagraphBorderStyle {
  type: string;
  color?: string;
  sizeEighthPt?: number;
  spacePt?: number;
  frame?: boolean;
  shadow?: boolean;
}

export interface ParagraphBorderSet {
  top?: ParagraphBorderStyle;
  right?: ParagraphBorderStyle;
  bottom?: ParagraphBorderStyle;
  left?: ParagraphBorderStyle;
  between?: ParagraphBorderStyle;
  bar?: ParagraphBorderStyle;
}

export interface ParagraphTabStop {
  alignment?: "clear" | "left" | "center" | "right" | "decimal" | "bar";
  leader?: "none" | "dot" | "hyphen" | "underscore" | "middleDot";
  positionTwips?: number;
}

export type ParagraphTextAlignment = "auto" | "top" | "center" | "baseline" | "bottom";

export interface ParagraphStyle {
  /** @internal Imported effective automatic before-spacing. */
  sourceBeforeAutoSpacing?: boolean;
  /** @internal Imported effective automatic after-spacing. */
  sourceAfterAutoSpacing?: boolean;
  align?: ParagraphAlignment;
  /**
   * The paragraph itself is set to run from right to left (`w:bidi`). `align`
   * is the side it is on either way, where the file counts from its start.
   */
  rightToLeft?: boolean;
  snapToGrid?: boolean;
  /** @internal Imported effective document-grid snapping. */
  sourceSnapToGrid?: boolean;
  /** @internal Whether the imported paragraph had a direct grid property. */
  sourceHasSnapToGrid?: boolean;
  /** @internal Inherited grid setting exposed when a direct override is cleared. */
  sourceInheritedSnapToGrid?: boolean;
  /** @internal Table-style grid setting before paragraph-style overrides. */
  sourceTableSnapToGrid?: boolean;
  textAlignment?: ParagraphTextAlignment;
  /** @internal Imported effective vertical character alignment. */
  sourceTextAlignment?: ParagraphTextAlignment;
  /** @internal Whether the imported paragraph had a direct alignment property. */
  sourceHasTextAlignment?: boolean;
  /** @internal Inherited alignment exposed when a direct override is cleared. */
  sourceInheritedTextAlignment?: ParagraphTextAlignment;
  /** @internal Table-style alignment before paragraph-style overrides. */
  sourceTableTextAlignment?: ParagraphTextAlignment;
  headingLevel?: HeadingLevel;
  /** @internal A heading selected without a matching paragraph style. */
  generatedHeadingStyle?: boolean;
  styleId?: string;
  styleName?: string;
  numbering?: ParagraphNumbering;
  spacing?: ParagraphSpacing;
  indent?: ParagraphIndent;
  backgroundColor?: string;
  borders?: ParagraphBorderSet;
  tabStops?: ParagraphTabStop[];
  contextualSpacing?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  dropCap?: {
    type: "drop" | "margin";
    lines?: number;
    wrap?: string;
    horizontalAnchor?: string;
    verticalAnchor?: string;
    xTwips?: number;
    yTwips?: number;
    horizontalSpaceTwips?: number;
    verticalSpaceTwips?: number;
  };
}

/** @internal Imported mark layers before paragraph-style inheritance. */
export interface ParagraphMarkFormattingSource {
  defaultStyle?: TextStyle;
  characterStyle?: TextStyle;
  directStyle?: TextStyle;
}

/**
 * Part of a paragraph that a comment is anchored to, as a range of the
 * paragraph's children. Present on paragraphs that carry no Word source markup
 * (OpenDocument text); for Word files the anchors are read from `sourceXml`.
 */
export interface ParagraphCommentRange {
  commentId: number;
  /** Index of the first child inside the range. */
  childStart: number;
  /** Index after the last child inside the range. */
  childEnd: number;
  /** True when the comment's anchor ends in this paragraph. */
  endsHere: boolean;
}

export interface ParagraphNode {
  /** Imported bookmark positions in the paragraph child list. */
  bookmarks?: Array<{ childIndex: number; name: string }>;
  reviewContent?: { sourceXml: string; children: ParagraphChildNode[] }[];
  /** Comment anchors of a paragraph without Word source markup. */
  commentRanges?: ParagraphCommentRange[];
  type: "paragraph";
  /** Stable identity for measurement caches; survives edits via cloneParagraph. */
  blockId?: string;
  children: ParagraphChildNode[];
  style?: ParagraphStyle;
  /** Effective formatting of the paragraph-ending mark. */
  paragraphMarkStyle?: TextStyle;
  /** @internal Imported mark formatting used to detect changes. */
  sourceParagraphMarkStyle?: TextStyle;
  /** @internal Presence distinguishes imported mark layers from fresh marks. */
  sourceParagraphMarkFormatting?: ParagraphMarkFormattingSource;
  /** @internal Original paragraph mark properties retained during regeneration. */
  sourceParagraphMarkPropertiesXml?: string;
  paragraphMarkDeleted?: boolean;
  sourceXml?: string;
  /** @internal Validated provenance for a surgical plain-text sourceXml patch. */
  sourceTextPatch?: {
    runs: Array<{
      style?: TextStyle;
      link?: string;
      noteReference?: TextRunNode["noteReference"];
    }>;
  };
  /** @internal Immutable import-time run metadata used by surgical editors. */
  sourceRunProvenance?: {
    runs: Array<{
      style?: TextStyle;
      link?: string;
      noteReference?: TextRunNode["noteReference"];
    }>;
  };
}

export interface TableBoxSpacing {
  topTwips?: number;
  rightTwips?: number;
  bottomTwips?: number;
  leftTwips?: number;
}

export interface TableBorderStyle {
  type: string;
  color?: string;
  sizeEighthPt?: number;
}

export interface TableBorderSet {
  top?: TableBorderStyle;
  right?: TableBorderStyle;
  bottom?: TableBorderStyle;
  left?: TableBorderStyle;
  insideH?: TableBorderStyle;
  insideV?: TableBorderStyle;
  tl2br?: TableBorderStyle;
  tr2bl?: TableBorderStyle;
}

/** dxa values are twips; pct values are ordinary percentages. */
export type TablePreferredWidth =
  | { type: "dxa"; value: number }
  | { type: "pct"; value: number }
  | { type: "auto" }
  | { type: "nil" };

/** @internal Imported baseline for edits through either width API. */
export interface TableWidthSource {
  preferredWidth?: TablePreferredWidth;
  widthTwips?: number;
  inheritedPreferredWidth?: TablePreferredWidth;
}

export type TableAlignment = "left" | "center" | "right";

export interface TableCellStyle {
  backgroundColor?: string;
  /** A direct no-fill setting suppresses inherited shading. */
  noShading?: boolean;
  gridSpan?: number;
  rowSpan?: number;
  vMergeContinuation?: boolean;
  widthTwips?: number;
  preferredWidth?: TablePreferredWidth;
  /** @internal */
  sourceWidth?: TableWidthSource;
  marginTwips?: TableBoxSpacing;
  verticalAlign?: "top" | "center" | "bottom";
  textDirection?: "lrTb" | "tbRl" | "btLr" | "lrTbV" | "tbRlV" | "tbLrV";
  /** @internal */
  sourceTextDirection?: TableCellStyle["textDirection"];
  /** Protects the preferred cell width during automatic table layout. */
  noWrap?: boolean;
  /** @internal */
  sourceNoWrap?: boolean;
  borders?: TableBorderSet;
}

export type TableCellContentNode = ParagraphNode | TableNode;

export interface TableCellNode {
  type: "table-cell";
  nodes: TableCellContentNode[];
  style?: TableCellStyle;
}

/** @internal Imported baseline for row geometry edits and clears. */
export interface TableRowGeometrySource {
  gridBefore?: number;
  gridAfter?: number;
  widthBefore?: TablePreferredWidth;
  widthAfter?: TablePreferredWidth;
}

export interface TableRowStyle {
  gridBefore?: number;
  gridAfter?: number;
  widthBefore?: TablePreferredWidth;
  widthAfter?: TablePreferredWidth;
  /** @internal */
  sourceRowGeometry?: TableRowGeometrySource;
  backgroundColor?: string;
  heightTwips?: number;
  heightRule?: "auto" | "atLeast" | "exact";
  cantSplit?: boolean;
  isHeader?: boolean;
}

export interface TableRowNode {
  type: "table-row";
  cells: TableCellNode[];
  style?: TableRowStyle;
}

export interface TableStyle {
  styleId?: string;
  /** @internal Imported table-style identity used to detect edits and clears. */
  sourceStyleId?: string;
  /** @internal Original conditional formatting flags and band sizes. */
  sourceLook?: {
    firstRow: boolean;
    lastRow: boolean;
    firstCol: boolean;
    lastCol: boolean;
    noHBand: boolean;
    noVBand: boolean;
    rowBandSize: number;
    colBandSize: number;
  };
  widthTwips?: number;
  preferredWidth?: TablePreferredWidth;
  /** @internal */
  sourceWidth?: TableWidthSource;
  alignment?: TableAlignment;
  /** @internal Imported effective alignment before editing. */
  sourceAlignment?: TableAlignment;
  /** @internal Inherited alignment exposed when a direct override is cleared. */
  sourceInheritedAlignment?: TableAlignment;
  bidiVisual?: boolean;
  /** @internal Imported effective table direction before editing. */
  sourceBidiVisual?: boolean;
  /** @internal Inherited direction exposed when a direct override is cleared. */
  sourceInheritedBidiVisual?: boolean;
  indentTwips?: number;
  layout?: "fixed" | "autofit";
  cellSpacingTwips?: number;
  cellMarginTwips?: TableBoxSpacing;
  columnWidthsTwips?: number[];
  /** @internal Validated zero-width logical columns excluded from physical layout. */
  collapsedGridColumns?: number[];
  borders?: TableBorderSet;
  floating?: {
    xTwips?: number;
    yTwips?: number;
    leftFromTextTwips?: number;
    rightFromTextTwips?: number;
    topFromTextTwips?: number;
    bottomFromTextTwips?: number;
    horizontalAnchor?: string;
    verticalAnchor?: string;
    horizontalAlign?: "left" | "center" | "right" | "inside" | "outside";
    verticalAlign?: "top" | "center" | "bottom" | "inside" | "outside";
  };
}

export interface TableNode {
  reviewRows?: { sourceIndex: number; sourceXml: string; row: TableRowNode }[];
  type: "table";
  /** Stable identity for measurement caches; survives edits via cloneTable. */
  blockId?: string;
  rows: TableRowNode[];
  style?: TableStyle;
  sourceXml?: string;
  /** @internal Validated text-only descendant replacements for sourceXml. */
  sourceTextPatches?: Array<{
    sourceParagraphXml: string;
    paragraph: ParagraphNode;
  }>;
}

export type DocNode = ParagraphNode | TableNode;

export interface HeaderSection {
  partName: string;
  referenceType?: string;
  nodes: DocNode[];
}

export interface FooterSection {
  partName: string;
  referenceType?: string;
  nodes: DocNode[];
}

export interface DocumentSection {
  startNodeIndex: number;
  sectionPropertiesXml?: string;
  headerSections: HeaderSection[];
  footerSections: FooterSection[];
}

export interface ParagraphStyleDefinition {
  id: string;
  name: string;
  basedOnId?: string;
  nextStyleId?: string;
  align?: ParagraphAlignment;
  snapToGrid?: boolean;
  /** @internal Whether the style chain owns grid snapping before document defaults. */
  sourceHasSnapToGrid?: boolean;
  textAlignment?: ParagraphTextAlignment;
  /** @internal Whether the style chain owns alignment before document defaults. */
  sourceHasTextAlignment?: boolean;
  headingLevel?: HeadingLevel;
  numbering?: ParagraphNumbering;
  spacing?: ParagraphSpacing;
  indent?: ParagraphIndent;
  backgroundColor?: string;
  borders?: ParagraphBorderSet;
  tabStops?: ParagraphTabStop[];
  contextualSpacing?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  runStyle?: TextStyle;
  uiPriority?: number;
  isDefault?: boolean;
  isPrimary?: boolean;
}

export interface NumberingLevelDefinition {
  ilvl: number;
  start?: number;
  format?: string;
  text?: string;
  suffix?: "tab" | "space" | "nothing";
  /**
   * `w:lvlRestart`: one-based level whose use restarts this level; 0 means the
   * level never restarts. Absent means the OOXML default (restart when any
   * shallower level is used).
   */
  lvlRestart?: number;
  /**
   * `w:isLgl`: legal numbering — every placeholder in this level's text
   * renders as decimal regardless of the referenced levels' formats.
   */
  isLgl?: boolean;
  indent?: ParagraphIndent;
  runStyle?: TextStyle;
  bulletFontFamily?: string;
  bulletColor?: string;
  pictureBulletId?: number;
  pictureBullet?: NumberingPictureBulletDefinition;
}

export interface NumberingAbstractDefinition {
  abstractNumId: number;
  levels: NumberingLevelDefinition[];
}

export interface NumberingInstanceDefinition {
  /** @internal List definition to materialize on export. */
  generatedList?: "bullet" | "decimal";
  numId: number;
  abstractNumId: number;
  levelStartOverrides?: Record<string, number>;
  levelOverrides?: NumberingLevelDefinition[];
}

export interface NumberingDefinitionSet {
  abstracts: NumberingAbstractDefinition[];
  instances: NumberingInstanceDefinition[];
}

export interface NumberingPictureBulletDefinition {
  numPicBulletId: number;
  src?: string;
  widthPx?: number;
  heightPx?: number;
  partName?: string;
  contentType?: string;
}

export interface DocumentNoteDefinition {
  edited?: boolean;
  id: number;
  text: string;
  nodes?: DocNode[];
}

export interface DocumentCommentDefinition {
  nodes?: DocNode[];
  id: number;
  author?: string;
  initials?: string;
  date?: string;
  text: string;
  /** Comment id this comment replies to (from commentsExtended threading). */
  parentId?: number;
  /** True when the comment thread is marked done in commentsExtended. */
  resolved?: boolean;
  /** @internal Original `w:comment` block retained for lossless serialization. */
  sourceXml?: string;
  /** @internal Final comment paragraph id used by `commentsExtended.xml`. */
  extendedParagraphId?: string;
  /** @internal Resolution state read from `commentsExtended.xml`. */
  sourceResolved?: boolean;
  /** @internal True when `resolved` differs from the imported state. */
  resolutionDirty?: boolean;
  /** @internal True for a comment created in the editor rather than imported. */
  isNew?: boolean;
}

export interface DocumentCompatibilitySettings {
  adjustLineHeightInTable?: boolean | null;
  noLeading?: boolean;
  suppressTopSpacingWP?: boolean;
  truncateFontHeightsLikeWP6?: boolean;
  noExtraLineSpacing?: boolean;
  spaceForUL?: boolean;
  suppressBottomSpacing?: boolean;

  compatibilityMode?: number;
  enableOpenTypeFeatures?: boolean;
  suppressSpacingBeforeAfterPageBreak?: boolean;
  usePrinterMetrics?: boolean;
  useFixedHtmlParagraphSpacing?: boolean;
  doNotBreakWrappedTables?: boolean;
  doNotBreakConstrainedForcedTable?: boolean;
  evenAndOddHeaders?: boolean;
  /**
   * @internal The names this document's embedded fonts are registered under in
   * the page, by the lower-case family they stand for.
   */
  embeddedFontNames?: Record<string, string>;
}

export interface DocModel {
  nodes: DocNode[];
  metadata: {
    documentId?: string;
    sourcePartNames?: Record<string, string>;
    /** @internal Relationships referenced by native tracked edits. */
    revisionLinks?: string[];
    sourceParts: number;
    warnings: string[];
    documentPageCount?: number;
    documentOpenTag?: string;
    documentBackgroundColor?: string;
    sectionPropertiesXml?: string;
    sections?: DocumentSection[];
    headerSections: HeaderSection[];
    footerSections: FooterSection[];
    paragraphStyles: ParagraphStyleDefinition[];
    defaultParagraphStyleId?: string;
    defaultTabStopTwips?: number;
    /** @internal Imported settings are authoritative when their values are cleared. */
    documentSettingsImported?: boolean;
    /** @internal Import consumed the line-spacing compatibility fields. */
    lineSpacingCompatibilityImported?: boolean;
    numberingDefinitions?: NumberingDefinitionSet;
    compatibility?: DocumentCompatibilitySettings;
    headerFooterEdits?: {
      partName: string;
      relationshipId: string;
      type: "header" | "footer";
      copyFrom?: string;
      remove?: boolean;
    }[];
    deletedNoteIds?: { footnote?: number[]; endnote?: number[] };
    commentEdits?: { deletedIds: number[]; editedIds: number[] };
    footnotes?: DocumentNoteDefinition[];
    endnotes?: DocumentNoteDefinition[];
    comments?: DocumentCommentDefinition[];
  };
}
