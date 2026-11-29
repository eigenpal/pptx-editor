---
'@pptx-editor.dev/core': minor
'@pptx-editor.dev/pptx-to-pdf': patch
---

Draw the shape fill of a picture under its image, in the editor and in the PDF export. A picture in a placeholder inherits the fill of the layout placeholder. A picture whose image does not load shows its fill. `ResolvedPicture` has the new optional `shapeFill` property.
