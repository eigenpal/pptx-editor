---
'@pptx-editor.dev/core': patch
---

A transparency write now keeps the color. A theme color (`a:schemeClr`) and the other color elements keep their element and transforms, such as `a:lumMod`; only `a:alpha` changes. This applies to automation writes of a shape fill, a line, a cell fill and border, and a background. The write replaces `a:alphaMod` and `a:alphaOff` with one `a:alpha`, so a read gives the written value.
