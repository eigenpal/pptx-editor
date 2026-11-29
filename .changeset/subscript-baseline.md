---
'@pptx-editor.dev/core': patch
---

A subscript now drops its `baseline` offset rounded to a whole point, less 1 pt, as in the reference PDFs. It stays on the whole-point grid of the line baselines. The editor and the PDF export both use the rule.
