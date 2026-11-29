---
'@pptx-editor.dev/core': patch
---

A subscript now drops its `baseline` offset rounded to a whole point, less 1 pt, as in the reference PDFs, in the editor and the PDF export. A superscript or subscript offset that is exactly on a half point now rounds half up, with no floating-point error.
