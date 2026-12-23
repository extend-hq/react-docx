---
"@extend-ai/react-docx": patch
---

Keep a document's formatting and fonts from affecting the page around the viewer. Font names, colors and border styles in a file can no longer add CSS of their own, which text boxes and editable text allowed. Fonts embedded in a file are registered under a name unique to that document, so they no longer replace fonts of the same name elsewhere on the page or in other open documents. Code that looked for an embedded font in `document.fonts` by the name in the file will no longer find it.

Add `loadExternalImages` to `useDocxEditor`, `useDocxModel`, `parseDocxForViewer`, `ReactDocxViewer` and the vanilla viewer. Pass `false` to draw an empty frame instead of loading pictures a document links to. The default is unchanged, and exporting keeps the links.
