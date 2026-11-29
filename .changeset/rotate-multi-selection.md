---
'@pptx-editor.dev/core': patch
---

A selection of several shapes now shows a rotation handle above its common box. A drag turns each shape about the center of that box, also inside a group, and Shift snaps the turn to 15° steps. The release is one edit and one undo step. A selection that holds a table, or a shape with `noRot` locks, shows no rotation handle.
