---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pptx-to-pdf': patch
---

Text bodies now apply `vertOverflow` and `horzOverflow`, also from layout placeholders and table cells. `clip` cuts the text at the frame edge, and `ellipsis` shows the lines that fit with an ellipsis at the end, in the editor and the PDF export. While you edit the text, all of it shows.
