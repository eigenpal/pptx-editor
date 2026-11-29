---
'@pptx-editor.dev/core': minor
'@pptx-editor.dev/pptx-to-pdf': patch
---

Draw the shape fill of a picture under its image, in the editor and in the PDF export. The fill shows behind the transparent areas of the image, and a picture in a placeholder inherits the fill of the layout placeholder. A pattern fill of a turned picture stays on the slide grid, as on a shape. A picture whose image does not load shows its fill instead of the gray placeholder. `ResolvedPicture` has the new optional `shapeFill` property.
