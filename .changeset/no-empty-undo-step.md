---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pro': patch
---

A resize, rotation, adjust, crop, connector end, or grid line drag that ends where it started now leaves no undo step, so the next undo reverts the edit before it. Ops that write the stored values commit nothing. The store adds `returnToGroupStart` and a `returned` flag on changes.
