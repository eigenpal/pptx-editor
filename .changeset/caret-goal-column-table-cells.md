---
'@pptx-editor.dev/core': patch
---

Up and Down now keep the caret's goal column across table cells, so a short cell no longer pulls the caret left. In a cell merged across columns, Down goes to the cell under the caret. Cells with different margins keep one slide x. A move into or out of vertical text starts a new column.
