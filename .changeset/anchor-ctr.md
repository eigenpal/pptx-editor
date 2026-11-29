---
'@pptx-editor.dev/core': patch
---

Text layout now reads `anchorCtr`: it centers the box around the drawn text, and every line moves by the same amount. Justified and distributed anchoring now place text at the bottom, as reference PDFs do. The editor, the PDF export, the vertical alignment control, and `readTextFrame` all follow.
