---
'@pptx-editor.dev/core': patch
---

Up and Down now keep the caret's column through a run of presses, also with Shift. A short line between two long lines no longer moves the caret to the start of the text. Another key, a click, or an edit starts a new column. Shift+Up on the first line extends the selection to the start of the text, and Shift+Down on the last line extends it to the end. Without Shift, the caret stays on those lines, and in a table cell it moves to the cell above or below.
