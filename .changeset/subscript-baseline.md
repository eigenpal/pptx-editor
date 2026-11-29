---
'@pptx-editor.dev/core': patch
---

A subscript now drops its `baseline` offset rounded to a whole point, less 1 pt, as in the reference PDFs. It stays on the whole-point grid of the line baselines. The editor and the PDF export both use the rule.

A superscript or subscript offset that is exactly on a half point now rounds half up, with no floating-point error (for example, 29 % of 50 pt).
