---
'@pptx-editor.dev/core': patch
---

Next.js apps that import the editor build again with Turbopack, the default bundler since Next.js 16. In 0.9.0, `next build` failed with `Module not found: Can't resolve '@napi-rs/canvas'`. Update `emf-converter` to 5.0.4, whose Node build marks its optional `@napi-rs/canvas` import so that bundlers leave it alone. The fix needs no change to `next.config`.
