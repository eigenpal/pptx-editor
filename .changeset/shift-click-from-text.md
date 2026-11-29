---
'@pptx-editor.dev/core': patch
---

Shift+click on another shape while you edit text or a cell range now selects both shapes. Before, the first shape left the selection. Cmd/Ctrl+click on another shape now adds or removes it as Shift+click does, so it selects that shape and does not place a caret in it. Shift+click in the same text or table still extends the text or cell range.
