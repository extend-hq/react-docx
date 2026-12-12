import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import type { DocModel } from "@extend-ai/react-docx-doc-model";
import { useDocxEditor, type DocxEditorController } from "../../packages/react-viewer/src/editor";

export function captureEditor(starterModel: DocModel): DocxEditorController {
  let controller: DocxEditorController | undefined;
  renderToStaticMarkup(
    React.createElement(function EditorProbe(): null {
      controller = useDocxEditor({ starterModel });
      return null;
    })
  );
  return controller!;
}
