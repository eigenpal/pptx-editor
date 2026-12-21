---
'@pptx-editor.dev/core': patch
---

Move the outside-slide veil (`.pptx-surface__outside`) into its own normalized `0 0 1 1` SVG layer (`.pptx-surface__veil`) so its coordinates stay out of the EMU overlay and no longer trigger Gecko 32-bit `nscoord` clipping of selection outlines, resize handles, and text highlights.
