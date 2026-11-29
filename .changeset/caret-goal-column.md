---
'@pptx-editor.dev/core': patch
---

Up and Down now keep the caret's column through a run of presses, also with Shift, so a short line no longer pulls the caret left. Another key, a click, or an edit starts a new column. On the first or the last line, Up or Down leaves the caret in place, and with Shift it extends to the start or the end of the text. Table cells keep their behavior.
