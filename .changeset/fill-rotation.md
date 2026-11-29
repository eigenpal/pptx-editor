---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pptx-to-pdf': patch
---

Keep a gradient or picture fill with `rotWithShape="0"` square to the slide on a rotated shape, in the editor and in the PDF export. The fill covers the shape's bounding box on the slide. A group's rotation counts. The fill still mirrors with the shape's own flips.
