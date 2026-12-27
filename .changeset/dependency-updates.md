---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pptx-to-pdf': patch
---

Update runtime dependencies. PDF export uses `fontkit` 3.1.1, which fixes CVE-2026-151174, CVE-2026-151175, and CVE-2026-151176 in font parsing. Text set in Cambria now uses Caladea 1.002 from `@docx-editor.dev/fonts` 2.46.0, so its line breaks can change. Also update `emf-converter` to 5.0.19 and `fflate` to 0.8.4.
