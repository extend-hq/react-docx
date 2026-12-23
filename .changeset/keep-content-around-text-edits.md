---
"@extend-ai/react-docx": patch
---

Keep fields, equations, inline content controls, footnote references, and bookmarks when the text around them in the same paragraph is edited. The paragraph's original markup is now changed only where the text changed, instead of the paragraph being rebuilt without them on save. Typing in a paragraph no longer removes an empty content control from it, and typing beside an equation no longer copies the equation's text into the paragraph.
