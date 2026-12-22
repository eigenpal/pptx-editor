---
'@pptx-editor.dev/core': patch
---

Pin painted slide SVGs (`.pptx-surface__slide`, `.pptx-surface__overlay`, thumbnails, and slideshow views, plus the `<svg>` roots produced by `paintSlide` and `SlidePainter`) to `direction: ltr` so embedding inside an RTL (`dir="rtl"`) host page does not reorder pre-positioned SVG text runs.
