---
'@pptx-editor.dev/core': patch
---

Fix slides wider or taller than 16,777,216 EMU, such as 1920 × 1080 px decks, in browsers that paint with the GPU. The background no longer leaves a blank band at the right edge. Large pictures, mirrored tiles, overlay marks, and comment bands stay in place. The slide paint and the editor layers now write such shapes as paths. They write such pictures in points, and such offsets as `matrix()`.
