---
'@pptx-editor.dev/core': patch
'@pptx-editor.dev/pro': patch
---

Undo removes typed text one word at a time. Before, one undo removed a whole burst of typing in a text body. A word typed after whitespace or punctuation now starts a new undo step, and the spaces and punctuation after a word stay with it. A word with an apostrophe or a decimal point, such as `don't` or `3.14`, stays one word. In a collaboration session, an undo of typing removes only the characters of its own step, also when an older step typed the characters just before them.
