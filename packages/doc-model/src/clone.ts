import type {
  DocModel,
  DocNode,
  FooterSection,
  FormFieldSourcePreview,
  HeaderSection,
  ImagePresentation,
  ImagePropertyNode,
  ImageRunNode,
  NumberingDefinitionSet,
  ParagraphBorderSet,
  ParagraphBorderStyle,
  ParagraphIndent,
  ParagraphMarkFormattingSource,
  ParagraphNode,
  ParagraphNumbering,
  ParagraphSpacing,
  ParagraphStyle,
  ParagraphStyleDefinition,
  TableBorderSet,
  TableBorderStyle,
  TableBoxSpacing,
  TableCellContentNode,
  TableNode,
  TablePreferredWidth,
  TableWidthSource,
  TableRowStyle,
  TableStyle,
  TextStyle,
} from "./types";

function isParagraphCellContent(
  node: TableCellContentNode
): node is ParagraphNode {
  return node.type === "paragraph";
}

function isTableCellContentTable(
  node: TableCellContentNode
): node is TableNode {
  return node.type === "table";
}

function cloneTableCellContent(
  nodes: TableCellContentNode[]
): TableCellContentNode[] {
  return nodes.map((node) => {
    if (isParagraphCellContent(node)) {
      return cloneParagraph(node);
    }

    if (isTableCellContentTable(node)) {
      return cloneTable(node);
    }

    return node;
  });
}

function cloneParagraphNumbering(
  numbering?: ParagraphNumbering
): ParagraphNumbering | undefined {
  return numbering ? { ...numbering } : undefined;
}

function cloneParagraphSpacing(
  spacing?: ParagraphSpacing
): ParagraphSpacing | undefined {
  return spacing ? { ...spacing } : undefined;
}

function cloneParagraphIndent(
  indent?: ParagraphIndent
): ParagraphIndent | undefined {
  return indent ? { ...indent } : undefined;
}

function cloneParagraphBorderStyle(
  border?: ParagraphBorderStyle
): ParagraphBorderStyle | undefined {
  return border ? { ...border } : undefined;
}

function cloneParagraphBorderSet(
  borders?: ParagraphBorderSet
): ParagraphBorderSet | undefined {
  if (!borders) {
    return undefined;
  }

  return {
    top: cloneParagraphBorderStyle(borders.top),
    right: cloneParagraphBorderStyle(borders.right),
    bottom: cloneParagraphBorderStyle(borders.bottom),
    left: cloneParagraphBorderStyle(borders.left),
    between: cloneParagraphBorderStyle(borders.between),
    bar: cloneParagraphBorderStyle(borders.bar),
  };
}

function cloneParagraphStyle(
  style?: ParagraphStyle
): ParagraphStyle | undefined {
  if (!style) {
    return undefined;
  }

  return {
    ...style,
    numbering: cloneParagraphNumbering(style.numbering),
    spacing: cloneParagraphSpacing(style.spacing),
    indent: cloneParagraphIndent(style.indent),
    borders: cloneParagraphBorderSet(style.borders),
    tabStops: style.tabStops?.map((stop) => ({ ...stop })),
    dropCap: style.dropCap
      ? {
          ...style.dropCap,
        }
      : undefined,
  };
}

function cloneTextStyle(style?: TextStyle): TextStyle | undefined {
  return style
    ? {
        ...style,
        runBorder: style.runBorder ? { ...style.runBorder } : undefined,
        textShadow: style.textShadow ? { ...style.textShadow } : undefined,
        textOutline: style.textOutline ? { ...style.textOutline } : undefined,
      }
    : undefined;
}

export function cloneParagraphMarkFormatting(
  formatting?: ParagraphMarkFormattingSource
): ParagraphMarkFormattingSource | undefined {
  return formatting
    ? {
        defaultStyle: cloneTextStyle(formatting.defaultStyle),
        characterStyle: cloneTextStyle(formatting.characterStyle),
        directStyle: cloneTextStyle(formatting.directStyle),
      }
    : undefined;
}

export function cloneParagraphNode(paragraph: ParagraphNode): ParagraphNode {
  return cloneParagraph(paragraph);
}

export function cloneTableNode(table: TableNode): TableNode {
  return cloneTable(table);
}

function cloneImagePropertyNode(node: ImagePropertyNode): ImagePropertyNode {
  return {
    ...node,
    attributes: node.attributes?.map((attribute) => ({ ...attribute })),
    children: node.children?.map(cloneImagePropertyNode),
  };
}

function cloneImagePresentation(presentation: ImagePresentation): ImagePresentation {
  return {
    ...presentation,
    assets: presentation.assets?.map((asset) => ({ ...asset })),
    transform: presentation.transform ? { ...presentation.transform } : undefined,
    sourceRectangle: presentation.sourceRectangle ? { ...presentation.sourceRectangle } : undefined,
    fillRectangle: presentation.fillRectangle ? { ...presentation.fillRectangle } : undefined,
    tile: presentation.tile ? { ...presentation.tile } : undefined,
    properties: presentation.properties?.map(cloneImagePropertyNode),
  };
}

function cloneImageRun(image: ImageRunNode): ImageRunNode {
  return {
    ...image,
    chartData: image.chartData && structuredClone(image.chartData),
    model3d: image.model3d && structuredClone(image.model3d),
    presentation: image.presentation ? cloneImagePresentation(image.presentation) : undefined,
    contentNodes: image.contentNodes?.map(cloneDocNode),
    data: image.data ? new Uint8Array(image.data) : undefined,
    crop: image.crop ? { ...image.crop } : undefined,
    paintBounds: image.paintBounds ? { ...image.paintBounds } : undefined,
    floating: image.floating ? { ...image.floating } : undefined,
  };
}

export function cloneFormFieldSourcePreview(
  preview?: FormFieldSourcePreview
): FormFieldSourcePreview | undefined {
  return preview ? { ...preview, image: cloneImageRun(preview.image) } : undefined;
}

function cloneParagraph(paragraph: ParagraphNode): ParagraphNode {
  return {
    type: "paragraph",
    blockId: paragraph.blockId,
    style: cloneParagraphStyle(paragraph.style),
    paragraphMarkStyle: cloneTextStyle(paragraph.paragraphMarkStyle),
    sourceParagraphMarkStyle: cloneTextStyle(paragraph.sourceParagraphMarkStyle),
    sourceParagraphMarkFormatting: cloneParagraphMarkFormatting(
      paragraph.sourceParagraphMarkFormatting
    ),
    sourceParagraphMarkPropertiesXml: paragraph.sourceParagraphMarkPropertiesXml,
    paragraphMarkDeleted: paragraph.paragraphMarkDeleted,
    sourceXml: paragraph.sourceXml,
    bookmarks: paragraph.bookmarks?.map((bookmark) => ({ ...bookmark })),
    commentRanges: paragraph.commentRanges?.map((range) => ({ ...range })),
    reviewContent: paragraph.reviewContent?.map((fragment) => ({
      sourceXml: fragment.sourceXml,
      children: cloneParagraph({ type: "paragraph", children: fragment.children }).children,
    })),
    sourceTextPatch: paragraph.sourceTextPatch
      ? {
          runs: paragraph.sourceTextPatch.runs.map((run) => ({
            style: cloneTextStyle(run.style),
            link: run.link,
            noteReference: run.noteReference
              ? { ...run.noteReference }
              : undefined,
          })),
        }
      : undefined,
    sourceRunProvenance: paragraph.sourceRunProvenance
      ? {
          runs: paragraph.sourceRunProvenance.runs.map((run) => ({
            style: cloneTextStyle(run.style),
            link: run.link,
            noteReference: run.noteReference
              ? { ...run.noteReference }
              : undefined,
          })),
        }
      : undefined,
    children: paragraph.children.map((child) => {
      if (child.type === "text") {
        return {
          type: "text" as const,
          text: child.text,
          fieldInstruction: child.fieldInstruction,
          style: cloneTextStyle(child.style),
          link: child.link,
          noteReference: child.noteReference
            ? { ...child.noteReference }
            : undefined,
        };
      }

      if (child.type === "form-field") {
        return {
          type: "form-field" as const,
          fieldType: child.fieldType,
          sourceKind: child.sourceKind,
          id: child.id,
          tag: child.tag,
          title: child.title,
          placeholder: child.placeholder,
          checked: child.checked,
          value: child.value,
          options: child.options?.map((option) => ({
            displayText: option.displayText,
            value: option.value,
          })),
          widget: child.widget
            ? {
                name: child.widget.name,
                enabled: child.widget.enabled,
                calcOnExit: child.widget.calcOnExit,
                text: child.widget.text
                  ? {
                      inputType: child.widget.text.inputType,
                      defaultText: child.widget.text.defaultText,
                      maxLength: child.widget.text.maxLength,
                      textFormat: child.widget.text.textFormat,
                    }
                  : undefined,
                checkbox: child.widget.checkbox
                  ? {
                      defaultChecked: child.widget.checkbox.defaultChecked,
                      sizeMode: child.widget.checkbox.sizeMode,
                      sizePt: child.widget.checkbox.sizePt,
                    }
                  : undefined,
                dropdown: child.widget.dropdown
                  ? {
                      defaultValue: child.widget.dropdown.defaultValue,
                    }
                  : undefined,
              }
            : undefined,
          checkedSymbol: child.checkedSymbol,
          uncheckedSymbol: child.uncheckedSymbol,
          style: child.style ? { ...child.style } : undefined,
          link: child.link,
          sourceXml: child.sourceXml,
          sourcePreview: cloneFormFieldSourcePreview(child.sourcePreview),
        };
      }

      return cloneImageRun(child);
    }),
  };
}

function cloneTableBoxSpacing(
  spacing?: TableBoxSpacing
): TableBoxSpacing | undefined {
  if (!spacing) {
    return undefined;
  }

  return {
    topTwips: spacing.topTwips,
    rightTwips: spacing.rightTwips,
    bottomTwips: spacing.bottomTwips,
    leftTwips: spacing.leftTwips,
  };
}

function cloneTableBorderStyle(
  border?: TableBorderStyle
): TableBorderStyle | undefined {
  if (!border) {
    return undefined;
  }

  return {
    type: border.type,
    color: border.color,
    sizeEighthPt: border.sizeEighthPt,
  };
}

function cloneTableBorderSet(
  borders?: TableBorderSet
): TableBorderSet | undefined {
  if (!borders) {
    return undefined;
  }

  return {
    top: cloneTableBorderStyle(borders.top),
    right: cloneTableBorderStyle(borders.right),
    bottom: cloneTableBorderStyle(borders.bottom),
    left: cloneTableBorderStyle(borders.left),
    insideH: cloneTableBorderStyle(borders.insideH),
    insideV: cloneTableBorderStyle(borders.insideV),
    tl2br: cloneTableBorderStyle(borders.tl2br),
    tr2bl: cloneTableBorderStyle(borders.tr2bl),
  };
}

function cloneTableFloatingStyle(
  floating?: NonNullable<TableStyle["floating"]>
): NonNullable<TableStyle["floating"]> | undefined {
  if (!floating) {
    return undefined;
  }

  return {
    xTwips: floating.xTwips,
    yTwips: floating.yTwips,
    leftFromTextTwips: floating.leftFromTextTwips,
    rightFromTextTwips: floating.rightFromTextTwips,
    topFromTextTwips: floating.topFromTextTwips,
    bottomFromTextTwips: floating.bottomFromTextTwips,
    horizontalAnchor: floating.horizontalAnchor,
    verticalAnchor: floating.verticalAnchor,
    horizontalAlign: floating.horizontalAlign,
    verticalAlign: floating.verticalAlign,
  };
}

function cloneTablePreferredWidth(
  width?: TablePreferredWidth
): TablePreferredWidth | undefined {
  return width ? { ...width } : undefined;
}

function cloneTableWidthSource(
  source?: TableWidthSource
): TableWidthSource | undefined {
  return source ? {
    ...source,
    preferredWidth: cloneTablePreferredWidth(source.preferredWidth),
    inheritedPreferredWidth: cloneTablePreferredWidth(source.inheritedPreferredWidth),
  } : undefined;
}

function cloneTableRowStyle(style?: TableRowStyle): TableRowStyle | undefined {
  return style ? {
    ...style,
    widthBefore: cloneTablePreferredWidth(style.widthBefore),
    widthAfter: cloneTablePreferredWidth(style.widthAfter),
    sourceRowGeometry: style.sourceRowGeometry ? {
      ...style.sourceRowGeometry,
      widthBefore: cloneTablePreferredWidth(style.sourceRowGeometry.widthBefore),
      widthAfter: cloneTablePreferredWidth(style.sourceRowGeometry.widthAfter),
    } : undefined,
  } : undefined;
}

function cloneTable(table: TableNode): TableNode {
  return {
    type: "table",
    blockId: table.blockId,
    sourceXml: table.sourceXml,
    reviewRows: table.reviewRows?.map((fragment) => ({
      ...fragment,
      row: cloneTable({ type: "table", rows: [fragment.row] }).rows[0],
    })),
    sourceTextPatches: table.sourceTextPatches?.map((patch) => ({
      sourceParagraphXml: patch.sourceParagraphXml,
      paragraph: cloneParagraph(patch.paragraph),
    })),
    style: table.style
      ? {
          styleId: table.style.styleId,
          sourceStyleId: table.style.sourceStyleId,
          sourceLook: table.style.sourceLook ? { ...table.style.sourceLook } : undefined,
          widthTwips: table.style.widthTwips,
          preferredWidth: cloneTablePreferredWidth(table.style.preferredWidth),
          sourceWidth: cloneTableWidthSource(table.style.sourceWidth),
          alignment: table.style.alignment,
          sourceAlignment: table.style.sourceAlignment,
          sourceInheritedAlignment: table.style.sourceInheritedAlignment,
          bidiVisual: table.style.bidiVisual,
          sourceBidiVisual: table.style.sourceBidiVisual,
          sourceInheritedBidiVisual: table.style.sourceInheritedBidiVisual,
          indentTwips: table.style.indentTwips,
          layout: table.style.layout,
          cellSpacingTwips: table.style.cellSpacingTwips,
          floating: cloneTableFloatingStyle(table.style.floating),
          cellMarginTwips: cloneTableBoxSpacing(table.style.cellMarginTwips),
          columnWidthsTwips: table.style.columnWidthsTwips
            ? [...table.style.columnWidthsTwips]
            : undefined,
          collapsedGridColumns: table.style.collapsedGridColumns
            ? [...table.style.collapsedGridColumns]
            : undefined,
          borders: cloneTableBorderSet(table.style.borders),
        }
      : undefined,
    rows: table.rows.map((row) => ({
      type: "table-row",
      style: cloneTableRowStyle(row.style),
      cells: row.cells.map((cell) => ({
        type: "table-cell",
        style: cell.style
          ? {
              ...cell.style,
              preferredWidth: cloneTablePreferredWidth(cell.style.preferredWidth),
              sourceWidth: cloneTableWidthSource(cell.style.sourceWidth),
              marginTwips: cloneTableBoxSpacing(cell.style.marginTwips),
              borders: cloneTableBorderSet(cell.style.borders),
            }
          : undefined,
        nodes: cloneTableCellContent(cell.nodes),
      })),
    })),
  };
}

function cloneDocNode(node: DocNode): DocNode {
  return node.type === "paragraph" ? cloneParagraph(node) : cloneTable(node);
}

function cloneNumberingDefinitions(
  numberingDefinitions?: NumberingDefinitionSet
): NumberingDefinitionSet | undefined {
  if (!numberingDefinitions) {
    return undefined;
  }

  return {
    abstracts: numberingDefinitions.abstracts.map((abstractDefinition) => ({
      abstractNumId: abstractDefinition.abstractNumId,
      levels: abstractDefinition.levels.map((level) => ({
        ...level,
        runStyle: level.runStyle ? { ...level.runStyle } : undefined,
        pictureBullet: level.pictureBullet
          ? { ...level.pictureBullet }
          : undefined,
      })),
    })),
    instances: numberingDefinitions.instances.map((instanceDefinition) => ({
      generatedList: instanceDefinition.generatedList,
      numId: instanceDefinition.numId,
      abstractNumId: instanceDefinition.abstractNumId,
      levelStartOverrides: instanceDefinition.levelStartOverrides
        ? { ...instanceDefinition.levelStartOverrides }
        : undefined,
      levelOverrides: instanceDefinition.levelOverrides
        ? instanceDefinition.levelOverrides.map((level) => ({
            ...level,
            runStyle: level.runStyle ? { ...level.runStyle } : undefined,
            pictureBullet: level.pictureBullet
              ? { ...level.pictureBullet }
              : undefined,
          }))
        : undefined,
    })),
  };
}

export function cloneDocModel(model: DocModel): DocModel {
  return {
    nodes: model.nodes.map(cloneDocNode),
    metadata: {
      documentId: model.metadata.documentId,
      revisionLinks: model.metadata.revisionLinks?.slice(),
      sourcePartNames: model.metadata.sourcePartNames ? { ...model.metadata.sourcePartNames } : undefined,
      sourceParts: model.metadata.sourceParts,
      warnings: [...model.metadata.warnings],
      documentPageCount: model.metadata.documentPageCount,
      documentOpenTag: model.metadata.documentOpenTag,
      documentBackgroundColor: model.metadata.documentBackgroundColor,
      sectionPropertiesXml: model.metadata.sectionPropertiesXml,
      sections: model.metadata.sections?.map((section) => ({
        startNodeIndex: section.startNodeIndex,
        sectionPropertiesXml: section.sectionPropertiesXml,
        headerSections: (section.headerSections ?? []).map((headerSection) => ({
          partName: headerSection.partName,
          referenceType: headerSection.referenceType,
          nodes: headerSection.nodes.map(cloneDocNode),
        })),
        footerSections: (section.footerSections ?? []).map((footerSection) => ({
          partName: footerSection.partName,
          referenceType: footerSection.referenceType,
          nodes: footerSection.nodes.map(cloneDocNode),
        })),
      })),
      headerSections: (model.metadata.headerSections ?? []).map((section) => ({
        partName: section.partName,
        referenceType: section.referenceType,
        nodes: section.nodes.map(cloneDocNode),
      })),
      footerSections: (model.metadata.footerSections ?? []).map((section) => ({
        partName: section.partName,
        referenceType: section.referenceType,
        nodes: section.nodes.map(cloneDocNode),
      })),
      paragraphStyles: (model.metadata.paragraphStyles ?? []).map((style) => ({
        ...style,
        runStyle: style.runStyle ? { ...style.runStyle } : undefined,
        numbering: cloneParagraphNumbering(style.numbering),
        spacing: cloneParagraphSpacing(style.spacing),
        indent: cloneParagraphIndent(style.indent),
        borders: cloneParagraphBorderSet(style.borders),
      })),
      defaultParagraphStyleId: model.metadata.defaultParagraphStyleId,
      defaultTabStopTwips: model.metadata.defaultTabStopTwips,
      documentSettingsImported: model.metadata.documentSettingsImported,
      lineSpacingCompatibilityImported: model.metadata.lineSpacingCompatibilityImported,
      numberingDefinitions: cloneNumberingDefinitions(
        model.metadata.numberingDefinitions
      ),
      compatibility: model.metadata.compatibility
        ? { ...model.metadata.compatibility }
        : undefined,
      headerFooterEdits: model.metadata.headerFooterEdits?.map(edit => ({ ...edit })),
      deletedNoteIds: model.metadata.deletedNoteIds && {
        footnote: model.metadata.deletedNoteIds.footnote?.slice(),
        endnote: model.metadata.deletedNoteIds.endnote?.slice(),
      },
      commentEdits: model.metadata.commentEdits && {
        deletedIds: [...model.metadata.commentEdits.deletedIds],
        editedIds: [...model.metadata.commentEdits.editedIds],
      },
      footnotes: model.metadata.footnotes?.map((note) => ({
        ...note,
        nodes: note.nodes?.map(cloneDocNode),
      })),
      endnotes: model.metadata.endnotes?.map((note) => ({
        ...note,
        nodes: note.nodes?.map(cloneDocNode),
      })),
      comments: model.metadata.comments?.map((comment) => ({ ...comment, nodes: comment.nodes?.map(cloneDocNode) })),
    },
  };
}
