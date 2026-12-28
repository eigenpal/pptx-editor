---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pro': patch
'@pptx-editor.dev/react': patch
'@pptx-editor.dev/vue': patch
---

Render `PptxEditor` directly from a Next.js Server Component. Constants and font helpers keep their values there. The stylesheet now builds with Turbopack in Next.js 15, 16.0, and 16.1. The Vue declarations compile with `skipLibCheck: false` from Vue 3.5.0.
