---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pro': patch
---

A typing burst stays one undo step while the user types where the burst ended, also across a pause, a line break, an arrow-key move, or a format set at the caret. A run of Backspace or Delete is one undo step of its own, and so is a paste or a cut. In a collaboration session, an undo of typing removes only the text of its own step.
