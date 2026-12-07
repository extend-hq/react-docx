---
"@extend-ai/react-docx": patch
---

Keep justified text before a trailing page break at its natural width instead of stretching it across the line, matching Word. A page break inside a paragraph now only stretches the line before it in compatibility mode, when the paragraph continues after the break; manual line breaks are unchanged.
