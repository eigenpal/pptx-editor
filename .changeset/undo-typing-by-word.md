---
'@pptx-editor.dev/core': patch
---

Undo removes typed text one word at a time. Before, one undo removed a whole burst of typing in a text body. A word typed after whitespace or punctuation now starts a new undo step, and the spaces and punctuation after a word stay with it.
