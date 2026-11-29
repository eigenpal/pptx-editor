---
'@pptx-editor.dev/core': minor
'@pptx-editor.dev/editor-api': minor
---

The fill of a picture in the automation API is now its shape fill, behind the image. `Shape.fill` reads the fill that its writes change, also from a layout placeholder or the shape style. `clear` keeps the image. A transparency write on a gradient or pattern fill now refuses with `NotSupported`; it replaced the fill before.
