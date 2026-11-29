---
'@pptx-editor.dev/core': minor
'@pptx-editor.dev/pptx-to-pdf': patch
---

Draw inset outlines (`a:ln/@algn="in"`) inside closed shapes, in the editor and in the PDF export, with dashes, compound lines, and shadows. On an open path, an inset line moves half its width to the side and has larger line ends. A picture's border stays outside. `ResolvedLine` has the new optional `align` property.
