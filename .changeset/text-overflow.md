---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pptx-to-pdf': patch
---

Text bodies now apply `vertOverflow` and `horzOverflow`, also from layout placeholders and table cells. A shape's own `clip` or `ellipsis` shows the whole lines that fit; `ellipsis` ends them with an ellipsis. An inherited value cuts the text at the frame edge. The editor and the PDF export agree. While you edit the text, all of it shows.
