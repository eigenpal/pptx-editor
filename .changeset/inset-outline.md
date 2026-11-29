---
'@pptx-editor.dev/core': minor
'@pptx-editor.dev/pptx-to-pdf': patch
---

Draw inset outlines (`a:ln/@algn="in"`) inside closed shapes, in the editor and in the PDF export, with dashes, compound lines, and shadows. A line on an open path stays centered, and a picture's border stays outside the picture. `ResolvedLine` has the new optional `align` property.
