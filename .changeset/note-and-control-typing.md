---
"@extend-ai/react-docx": patch
---

Fix typing in paragraphs with footnote marks or form controls. Text typed right after a footnote or endnote mark is no longer superscript. Form controls keep their place while the text around them is typed, and their own text is no longer copied into the paragraph or moved to its end. An edit inside a text or date control changes the control's value; a dropdown or checkbox keeps its choice, and text typed over it goes beside it. Text boxes keep the caret while you type in them, the space after a checkbox is no longer saved as a no-break space, and Home and End move the caret in these paragraphs on every platform.
