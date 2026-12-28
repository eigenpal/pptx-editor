# @pptx-editor.dev/core

## 0.10.0

### Minor Changes

- 3abb9bc: Set `--pptx-ui-scale` or `--doc-ui-scale` to resize editor controls. Use `defaultZoom` for the initial slide zoom and `fitScale` to adjust automatic fit. Core instances expose `setFitScale` for later changes.

### Patch Changes

- af481a7: Update runtime dependencies. PDF export uses `fontkit` 3.1.1, which fixes CVE-2026-151174, CVE-2026-151175, and CVE-2026-151176 in font parsing. Text set in Cambria now uses Caladea 1.002 from `@docx-editor.dev/fonts` 2.46.0, so its line breaks can change. Also update `emf-converter` to 5.0.19 and `fflate` to 0.8.4.
- 487da11: Render `PptxEditor` directly from a Next.js Server Component. Constants and font helpers keep their values there. The stylesheet now builds with Turbopack in Next.js 15, 16.0, and 16.1. The Vue declarations compile with `skipLibCheck: false` from Vue 3.5.0.
- 1b5b2c1: The editor rejects HTTP, HTTPS, and FTP links without a host. It keeps the original targets when you save.
- 2f7ec16: The editor now shows the selection outline, resize handles, and rotation handle near both edges of a widescreen slide. You can drag the handles at fit zoom and at other scales.
- 0e0e618: Keep slide and thumbnail text in place when the host page uses `dir="rtl"`. Right-to-left text keeps its reading order.
- aa56084: Keep focus on the slide when you tap More or open the font list. Tap search to enter a font name. Popovers follow the visible viewport when the on-screen keyboard changes its height.
- Updated dependencies: @pptx-editor.dev/i18n@0.10.0

## 0.9.1

### Patch Changes

- 305e644: Next.js apps that import the editor build again with Turbopack, the default bundler since Next.js 16. In 0.9.0, `next build` failed with `Module not found: Can't resolve '@napi-rs/canvas'`. Update `emf-converter` to 5.0.4, whose Node build marks its optional `@napi-rs/canvas` import so that bundlers leave it alone. The fix needs no change to `next.config`.
- Updated dependencies: @pptx-editor.dev/i18n@0.9.1

## 0.9.0

### Minor Changes

- 3b186fd: Turn slides with the mouse wheel or a trackpad swipe. When the slide canvas has no vertical scroll, as at the fit zoom, a vertical scroll moves through the slides, one slide for each mouse notch or 100 px of a swipe. A zoomed canvas that scrolls keeps the wheel for its scroll.
- aaac4ed: Ctrl+drag (Option+drag on macOS) of selected shapes places copies and leaves the originals. The key can go down or up during the drag, and one undo removes the copies. Alt+drag (Cmd+drag on macOS) turns smart guides off. The `duplicate` command takes optional `items` boxes for the copies.
- f9f071c: The fill of a picture in the automation API is now its shape fill, behind the image. `Shape.fill` reads the fill that its writes change, also from a layout placeholder or the shape style. `clear` keeps the image. A transparency write on a gradient or pattern fill now refuses with `NotSupported`; it replaced the fill before.
- a9c40ce: Draw inset outlines (`a:ln/@algn="in"`) inside closed shapes, in the editor and in the PDF export, with dashes, compound lines, and shadows. On an open path, an inset line moves half its width to the side and has larger line ends. A picture's border stays outside. `ResolvedLine` has the new optional `align` property.
- 566321e: Draw the shape fill of a picture under its image, in the editor and in the PDF export. A picture in a placeholder inherits the fill of the layout placeholder. A picture whose image does not load shows its fill. `ResolvedPicture` has the new optional `shapeFill` property.

### Patch Changes

- d12e6e0: Text layout now reads `anchorCtr`: it centers the box around the drawn text, and every line moves by the same amount. Justified and distributed anchoring now place text at the bottom, as reference PDFs do. The editor, the PDF export, the vertical alignment control, and `readTextFrame` all follow.
- e2d745a: Up and Down now keep the caret's goal column across table cells, so a short cell no longer pulls the caret left. In a cell merged across columns, Down goes to the cell under the caret. Cells with different margins keep one slide x. A move into or out of vertical text starts a new column.
- d52e66c: Up and Down now keep the caret's column through a run of presses, also with Shift, so a short line no longer pulls the caret left. Another key, a click, or an edit starts a new column. On the first or the last line, Up or Down leaves the caret in place, and with Shift it extends to the start or the end of the text. Table cells keep their behavior.
- 086808c: Keep centered bidirectional text and its caret positions in place when a line starts with spaces.
- 1d5b47c: Make shapes that lie partly outside the slide fully editable. The canvas grows by how far shapes, group members, overflowing text, and tables reach past the slide edge, so you can scroll to them and all their handles. The slide keeps its size, its place on screen, and its fit zoom, also with scroll bars that take space.
- 1d5b47c: Fix slides wider or taller than 16,777,216 EMU, such as 1920 × 1080 px decks, in browsers that paint with the GPU. The background no longer leaves a blank band at the right edge. Large pictures, mirrored tiles, overlay marks, and comment bands stay in place. The slide paint and the editor layers now write such shapes as paths. They write such pictures in points, and such offsets as `matrix()`.
- 4975bd2: Keep the slide steady while you edit shapes outside it. At a scroll limit, a drag, a crop, or an undo no longer moves the slide under the pointer. At the fit zoom, the slide centers again after a slide change, a window resize, or Fit. Handles clear the scroll bars, a handle drag focuses the canvas, and the caret shows past the slide edge.
- 2b8d99a: Keep a gradient or picture fill with `rotWithShape="0"` square to the slide on a rotated or flipped shape, in the editor and in the PDF export. The fill covers the bounds of the shape's geometry on the slide and does not mirror. A group's rotation and flips count.
- 086808c: Calculate rotated fill bounds incrementally so detailed shapes render in the editor and PDF export.
- da78076: A resize, rotation, adjust, crop, connector end, or grid line drag that ends where it started now leaves no undo step, so the next undo reverts the edit before it. Ops that write the stored values commit nothing. The store adds `returnToGroupStart` and a `returned` flag on changes.
- 14ea7de: Rotate right 90°, Rotate left 90°, and the Format panel's Rotation field no longer turn a shape with `noRot` locks, as the canvas shows no rotation handle for it. The menu commands also refuse a selection with a table. The rows are off with the reason, and flips stay on.
- 25fc32e: A selection of several shapes now shows a rotation handle above its common box. A drag turns each shape about the center of that box, also inside a group, and Shift snaps the turn to 15° steps. The release is one edit and one undo step. A selection that holds a table, or a shape with `noRot` locks, shows no rotation handle.
- 2771074: Shift+click on another shape while you edit text or a cell range now selects both shapes. Before, the first shape left the selection. Cmd/Ctrl+click on another shape now adds or removes it as Shift+click does, so it selects that shape and does not place a caret in it. Shift+click in the same text or table still extends the text or cell range.
- f1af08c: A subscript now drops its `baseline` offset rounded to a whole point, less 1 pt, as in the reference PDFs, in the editor and the PDF export. A superscript or subscript offset that is exactly on a half point now rounds half up, with no floating-point error.
- 85448d5: Text bodies now apply `vertOverflow` and `horzOverflow`, also from layout placeholders and table cells. A shape's own `clip` or `ellipsis` shows the whole lines that fit; `ellipsis` ends them with an ellipsis. An inherited value cuts the text at the frame edge. The editor and the PDF export agree. While you edit the text, all of it shows.
- a908f79: A transparency write now keeps the color. A theme color (`a:schemeClr`) and the other color elements keep their element and transforms, such as `a:lumMod`; only `a:alpha` changes. This applies to automation writes of a shape fill, a line, a cell fill and border, and a background. The write replaces `a:alphaMod` and `a:alphaOff` with one `a:alpha`, so a read gives the written value.
- 1932daa: A typing burst stays one undo step while the user types where the burst ended, also across a pause, a line break, an arrow-key move, or a format set at the caret. A run of Backspace or Delete is one undo step of its own, and so is a paste or a cut. In a collaboration session, an undo of typing removes only the text of its own step.
- 086808c: Keep the remaining scroll distance after a wheel gesture turns a slide. A continuous 300 px swipe can now turn three slides.
- Updated dependencies: @pptx-editor.dev/i18n@0.9.0

## 0.8.0

### Minor Changes

- eb5a5b9: Add the SDK extension `ShapeCollection.addChart(type, data, options?)`. It adds a chart with an embedded workbook and returns the new shape. The automation `addShape` operation takes a `chart` kind. A chart edit now refuses a chart part over 16 MiB before it writes. `Chart.setData` now refuses a store rejection with `NotSupported`, not `InvalidArgument`.
- 74e6cf7: Add `ShapeCollection.addPicture` to the editing API, an SDK extension. It adds a picture shape from PNG, JPEG, or GIF bytes of at most 50 MiB. It returns the new `Shape`. The automation operation `addShape` takes a new `picture` kind. Picture bytes over 50 MiB now refuse with `InvalidArgument` in every picture write.
- 894ae1f: Add `Shape.chart` to the editing API, an SDK extension. `Chart` reads the type, title, categories, series, and workbook state of a chart, and `setData` replaces its data. The new automation operations `readChart` and `setChartData` use the editor's chart edit, so the caches and an embedded workbook change together.
- face20e: Add `Slide.comments` to the editing API, an SDK extension. It reads, adds, replies to, edits, resolves, and deletes slide comments in both formats, through `Comment`, `CommentReply`, and their collections. The new `author` option of `createServer` and `createBrowser` signs new comments. The automation host adds the comment operations, `BrowserAutomationOptions`, and `commentAuthorName`.
- c5ed475: Add `Slide.headerFooter` and `Presentation.applyHeaderFooter()` to the editing API, as SDK extensions. They show or hide the slide number, the date, and the footer on one slide or on all slides, and can skip title slides. The automation protocol adds `readHeaderFooter` and `setHeaderFooter`.
- d06ae7b: Add `Presentation.replaceAll(searchText, replacementText, options)` and `Slide.replaceAll` to the editing API, with `SearchOptions` (`matchCase`, `matchWholeWord`). It replaces text in shapes, table cells, and notes. It keeps the font and returns the count. The automation host adds the `replaceText` operation. Find no longer matches a field through U+FFFC.
- 477012a: Add the SDK extension `Presentation.sections`. Read each section's id, name, position, and slide ids. Add a section at a slide, rename it, move it with its slides, and delete it with or without its slides. Each sync is one undo step. The core automation protocol adds section operations and the `section` handle kind.
- bdfeefb: Add the SDK extension `Slide.duplicate()`. It copies a slide directly after its source in the same presentation and returns the new `Slide`, which works in the same batch. The copy keeps the layout, master, and pictures, and gets its own notes, charts, and tags. The core automation protocol adds the `duplicateSlide` operation.
- 8a1753a: Add the SDK extension `Slide.speakerNotes`. Load it to read the notes as plain text, and set it to replace them, one paragraph for each line. A write to a slide with no notes creates the notes slide from the notes master. The core automation protocol adds the `readSlideNotes` and `setSlideNotes` operations.
- 07fefab: Add the SDK extension `TextRange.search(searchText, options?)`, in the shape of `Range.search` of the DOCX Editor API. It returns a `TextRangeCollection` of the matches inside the range, with `items`, `getCount`, `getItemAt`, `getFirst`, `getFirstOrNullObject`, and `getLast`. It uses the rules of `replaceAll`. The automation protocol adds the `findText` operation.
- 658f45e: Add SDK extensions on `ParagraphFormat` for line spacing, space before and after, and indents. Add the `ParagraphLineSpacingRule` enum and `TableCell.paragraphFormat`. A `150%` spacing value now reads as 1.5 lines. Reads return the value in force, or `null` for a mixed range. The automation `setParagraph` and `readParagraph` operations add the matching fields.
- 15de8f2: Add `ShapeFont.highlightColor` to the editing API, an SDK extension. It reads the text highlight as `#RRGGBB`, or `null` for no highlight and for a mixed range. A color write sets `a:highlight`, and `null` removes it. It works on text ranges, text frames, and table cells. The automation `setFont` and `readFont` operations add the `highlightColor` field.
- 26fff35: Add `Slide.hidden` to the editing API, an SDK extension. Load it to read whether a slide is hidden, and set it to hide or show the slide. The write changes `p:sld/@show` through the new automation operation `setSlideHidden`, which the `setSlidesHidden` editor command also uses.
- c03c16c: Add `Slide.transition` to the editing API, an SDK extension. `SlideTransition` reads and writes the effect, `durationMs`, the advance settings, `direction`, and `throughBlack`. `set()` writes several in one step, and `remove()` clears the transition. The new automation operations `readTransition` and `setTransition` use the engine's transition edit.
- ae05398: Add the `TextFrame.getTextFit()` SDK extension. It reports whether text overflows its shape, from the layout that `getImageAsBase64()` draws, with `overflows`, `textHeight`, `availableHeight`, and `substitutedFonts`. It works on a server runtime with no canvas. The automation protocol adds the `readTextFit` operation.

### Patch Changes

- 94620b7: `insertSlidesFromBase64` with `UseDestinationTheme` picks a better layout when several layouts share a type. It prefers the same layout name, then the same master name, then the same layout when both names match. Thus a slide from `Slide.exportAsBase64` keeps its layout in the same presentation, when its layout and master have names.
- Updated dependencies: @pptx-editor.dev/i18n@0.8.0

## 0.7.0

### Patch Changes

- 95106bb: Side-panel fields apply each valid entry while you type, as one undo step per edit, and Escape restores the start value. The Transparency slider writes while it moves. The outline **Width** row has an exact field and a preset weights menu.
- 194c9fe: A click in a text placeholder that has no `p:txBody` places the caret, and the placeholder shows its prompt. The first edit that adds text adds the text body, which inherits the body properties of the layout and master placeholders. A click, a read, or a delete key leaves the file unchanged. In a collaboration room, two peers that type into such a placeholder at once both keep their text.
- Updated dependencies: @pptx-editor.dev/i18n@0.7.0

## 0.6.0

### Minor Changes

- 4d97642: Add the document refresh API, as in DOCX Editor: `createDocumentRefresh(editor)` shows updated `.pptx` files from your server without the loading screen and flashes what changed. Add the `replaceDocument` command, `getDocumentHandle()`, and `DocumentChange.source` on the `change` event. With `reviewModule()`, results get computed changes; `comparePresentations()` lists them on a server.
- e0ac835: A deck shows its first slide sooner because the editor first loads only the font faces that the slide's text uses, and loads the other faces in the background. Font resolvers receive these faces in the new `faces` field of the request, so `packagedFonts()` and `googleFonts()` from `@docx-editor.dev/fonts` 2.38 or later load the same way.

### Patch Changes

- 3f0ad32: Improve rendering fidelity. Underlines and superscripts sit on the whole-point baseline grid, equation arrays center their baselines on the math axis, and superscripts in equations rise 0.365 em. The PDF export slants synthetic italic text and draws tiled pictures without seams between the tiles.
- 31be6ab: A deck that opens waits only for the fonts of the slide it shows, and the fonts of the other slides install afterward without a flash of fallback text. The loading sheet has the size and place of the slide that replaces it.
- e22f3f3: Shapes with `useBgFill="1"` fill with the slide background instead of their style fill. A gradient or stretched picture background keeps its place on the slide. Save keeps the attribute.
- 31be6ab: A deck that opens waits up to 3 seconds for its fonts, and then shows slide text in the browser's own faces at the right character positions until its fonts arrive or when they fail to load, instead of with estimated widths that spread or overlap the letters.
- Updated dependencies: @pptx-editor.dev/i18n@0.6.0

## 0.5.0

### Minor Changes

- ef380c0: Set the transparency of a shape's solid fill from the Format pane, with a slider and a percent field under Fill color. `ShapeFormatDetail.solid` reads the fill color and opacity, and the `{ kind: 'solid', opacity }` patch writes it. A new fill color now keeps the current transparency.
- 14256cd: Draw group effects (`p:grpSpPr/a:effectLst`) on the whole group: one outer shadow, and with the Pro drawing renderers, glow, soft edge, reflection, and blur. Text under a group soft edge paints once, sharp, and a later opaque shape hides it. Inner shadows, effects nested in two effect groups, and effects of groups over 1,000 elements do not draw. `ResolvedGroup` has a new `effects` field.

### Patch Changes

- 14256cd: Improve the vertical placement of equations. Percent and exact line spacing apply to a line that holds an equation as they do to text. Fractions inside fractions, superscripts over tall bases, and radicals get more accurate shifts and room above them.
- 14256cd: Improve the horizontal spacing of equations: scripts use the script-style advances of a math font, and radicals widen with their height. `TextMeasurer.advances` takes a new `mathScript` option, and `ResolvedFace` has a new `hasMathTable` flag for faces with a `MATH` table.
- 526d3b2: Apply a picked font family to East Asian and complex script text too: the font picker and automation `setFont` write `a:ea` and `a:cs` with `a:latin`.
- 526d3b2: Show text an input method composes in place on the slide, in the run's own font, with the text after it reflowed. Delete every character a mobile keyboard names in one deletion. A right-click outside the edited text selection moves the caret there, and Shift+F10 opens the menu below the caret.
- 14256cd: Draw tiled picture fills and picture color effects (grayscale, duotone, brightness and contrast, and black and white) in PDF export, with the tile placement and colors of the editor.
- 14256cd: Draw picture borders with round dots, line caps, and joins, in the editor and in PDF export. Dashes with round or square caps on closed outlines start at the closing segment, so their pattern sits correctly. Picture brightness combined with contrast is more accurate.
- ef380c0: Show the rotation handle as a green circle, with a rotate arrow as its pointer and during a rotation drag.
- 14256cd: End right-to-left lines on whole points, so they sit up to half a point more accurately. In PDF export, draw upright vertical characters upright, and write subscript and superscript runs as their own text items, so text extraction reads them apart.
- d96753a: Restructure the incremental slide painter internally. Painted output and the public API do not change.
- 14256cd: Read simple SVG pictures without a DOM, with bounds on their size and structure, so PDF export can draw them as vectors.
- 14256cd: Improve 3-D shapes: the scene's light shades the face and the extrusion sides for every camera, bevel presets follow measured profiles, and a turned extrusion casts its shadow and glow from its back. Turned faces in the editor no longer shift by a few pixels. PDF export draws blur as an edge fade with a halo.
- 14256cd: Improve 3-D shapes: plastic and metal materials show stronger highlights, metal shines at its edges, lower bevels catch a soft highlight, and the top-left light and bevel profiles are more accurate. Bevels in exported PDFs no longer show seams. Skewed reflections keep their exact transform.
- 14256cd: Fix tiled picture fills in printed slides: each tile prints as an image with no seams between mirrored tiles, and tiles fill the whole shape, up to 4,096 tile images per slide. A PNG or BMP resolution in pixels per meter that rounds to a whole DPI reads as that DPI.
- 14256cd: Draw every underline style, including dotted, dashed, and wavy underlines and their heavy and double forms. An underline outline (`a:uLn`, `a:uLnTx`) strokes the underline, and the new `RunProps.underlineLine` field holds it. Underlined runs on one line share one underline, and small caps in a superscript or subscript keep the script size.
- 14256cd: Place each column of a multi-column text box a whole number of points right of the first column, as each baseline sits a whole number of points below its column top. Text in the second and later columns no longer sits up to 0.4 pt off its place.
- Updated dependencies: @pptx-editor.dev/i18n@0.5.0

## 0.4.0

### Minor Changes

- 8120c72: Accept font configurations, promises, and ordered resolvers in PDF export. Replace `googleFonts: true` with `fonts: googleFonts({ cjk: true })`. Raw font arrays now require `createFontSource` and `{ sources }`. Export waits for deferred fonts and shares the editor's font validation.
- 3246ed4: Preserve contextual RTL glyphs, Arabic marks, and searchable words in PDF export. Add opt-in Google Fonts resolution with Arabic and CJK fallbacks. Enable network font fallback in demo PDF exports.
- 91482da: Add customizable selection-aware inspectors for React and Vue, with safe drafts and matching automation APIs. Edit line widths, endpoints, gradients, shadows, and reflections while preserving unedited XML. Keep picture pickers bound to their original document and selection. Line endpoint commands now refuse mixed line and non-line selections without changing any object.

### Patch Changes

- 25628fb: Improve keyboard focus and form field contrast in both themes. Saved presentations omit unused picture data while the live document retains images for undo and collaboration. Preserve image targets of shared and unknown relationships.
- 1742572: Add `readCollaborationFormatVersion()` and `COLLABORATION_FORMAT_VERSION` to `@pptx-editor.dev/pro`, so a participant who joins can wait until the Y.Doc holds the room and never seeds a second copy. `CollaborationFailureCode` gains `not-initialized`, for a Y.Doc that holds no room yet; an exhaustive switch over the codes needs a case for it.
- 58af1e4: Keep shapes that a cut cannot copy. Ctrl/Cmd+X deleted every selected shape even when the clipboard could not carry one of them, such as a chart whose parts cannot travel. A cut now deletes only a selection that its copy carries in full; otherwise it is refused with a reason, and the clipboard stays as it was.
- 1742572: Show the name on a collaborator's caret and selection at a readable size. The label text was drawn too small to read.
- 58af1e4: Fix collaborative table edits that lost text no peer removed. Merged text now survives concurrent row and column deletes, undo of an insert, and merges that overlap, and a covered cell shows text that a peer typed into it. A table command no longer adds a text body to a cell that has none, so its undo keeps a peer's typing.
- Updated dependencies: @pptx-editor.dev/i18n@0.4.0

## 0.3.1

### Patch Changes

- 8fc9345: Draw each dash style in the outline dash and table border style menus, and show the current dash on the button.
- 7a0d4fd: Show real fonts sooner on a slow network. The packaged substitute fonts now download next to the text engine, not after it. The publish that reports a deck as ready now reports late fonts as `resolving`, so a host can keep its loading screen until the text is measured with the real fonts.
- Updated dependencies: @pptx-editor.dev/i18n@0.3.1

## 0.3.0

### Minor Changes

- 8253ddb: Drag the adjust handles of a preset shape, or set adjust values with `setAdjustments`.
- 9d7d60b: Add animation and transition editing with `addAnimation`, `removeAnimation`, `moveAnimation`, `setAnimationTiming`, `setTransition`, `EditorSnapshot.animations`, `showAnimationOrder`, and the **Animations** side panel tab. The editor does not play effects or transitions.
- 9d7d60b: Draw every `a:buAutoNum` numbering scheme, including Hebrew, Arabic, Thai, Hindi, East Asian, and circled numbers.
- 9d7d60b: Move the caret and draw selections correctly in right-to-left and mixed-direction text. Add `TextPoint.affinity` and `Line.bidi`.
- 9d7d60b: Lay out right-to-left and mixed-direction text with the Unicode Bidirectional Algorithm. Add `GlyphRun.rtl`.
- 9d7d60b: Edit the data of bar, column, line, area, pie, doughnut, radar, and scatter charts with `editor.chartData()`, `setChartData`, and the **Chart Data** side panel tab.
- a90b74e: Copy and paste text, pictures, shapes, and slides between the editor and other applications. Add `pasteText`, `textClipboardParagraphs`, and `pasteSlides`.
- 9d7d60b: Add **New comment** to the canvas context menus, with `registerCommentDraft` and `requestCommentDraft`. Comment commands take `expect` and can fail with `errors.commentChanged`, `errors.commentAmbiguous`, or `errors.noComment`. Threads report `identity`; send it in `expect`. Ids of repeated comments, comments with `~`, and some legacy comments change, so read ids from the current snapshot.
- d3545c2: Highlight commented text and elements in each author's color. Add text comments (`range` on `addComment`, the `text` anchor), `getReviewAuthors()`, and `useReviewAuthors()`. Remove `commentAuthorSlot` and `COMMENT_AUTHOR_SLOTS`.
- a90b74e: Glue connector ends to shape connection sites. Glued connectors follow their shapes. Add `connectionSites` and the `connector` route of `TransformItem`.
- 4ae229f: Drag a segment handle of an elbow or curved connector to move the segment. On an end segment, the drag adds a bend.
- 9d7d60b: Type in diagram shapes, and add or delete diagram nodes with `addDiagramShape` and `deleteDiagramShape`. Add `EditorSnapshot.diagram`.
- 7046dbf: Edit diagram text in the **Diagram** side panel tab, opened with **Edit text…**. Add `setDiagramText`, and fix context menu rows that open a side panel tab.
- dfb5df0: Draw EMF and WMF pictures. Add `session.picturesReady`, `session.pictureStatus`, and the `picturesTimeoutMs` option of PNG and ZIP export. Call `session.picturesReady` before `exportSlideSvg()`. On Node.js, PDF export uses `@napi-rs/canvas` when installed. Open and save damaged files more safely.
- 9d7d60b: Draw equations on the canvas and in the PDF export. Insert and edit them with `insertEquation`, `setEquation`, and the Equation dialog.
- c47f5ce: Decks no longer stay on the loading spinner: the open waits at most 2 seconds for fonts. Add `editor.fontMeasurement()`, `openFailureReport()`, and the `showCopy` prop of `PptxEditorOpenFailure`. `DocumentOpenFailureReason` adds `blocked`, so update exhaustive maps of it. Large and damaged decks open faster and more safely.
- 30dc48e: Add the `setFooter` and `setDateTime` commands, and `EditorSnapshot.footer` and `EditorSnapshot.dateTime`. `setSlideNumbers` takes `indices` and `hideOnTitleSlides`, and refuses `show: false` when no slide can have a slide number.
- 8253ddb: Add **Lock aspect ratio** to the Format tab.
- fef01c9: Insert a chart with **Insert** > **Chart** or `insertChart`. Change its type, title, legend, labels, axes, gridlines, and colors in the **Chart** tab or with `setChartType`, `setChartFormat`, and `setChartColor`, and read them with `editor.chartFormat()`. `requestPane` takes `{ focus: false }`.
- 9d7d60b: Copy and paste charts, diagrams, embedded objects, and equations with their parts. `ClipboardRelationship` adds optional `target` and `relationships`. Animation ranges follow text edits.
- 09ddfcc: Show only frequent tasks on the default toolbar. Equation, Layout, picture color and crop options, text direction, and similar controls move to the menus and context menus, and `Toolbar.Slot` still places them. The view switch shows Normal and Slide Sorter; open the slide master view from View > Slide Master.
- 58e17f1: Paste shapes from other presentation applications as editable shapes in desktop hosts with `readClipboardDrawing`. Add `drawingClipboardPayload` and `DRAWING_CLIPBOARD_TYPES`.
- 8253ddb: Fill shapes with preset patterns or pictures with `setShapePattern` and `setShapePicture`, and set pattern or tiled picture slide backgrounds. Add `PatternDialog`.
- 9d7d60b: Draw picture bullets, and set them with `setBulletFormat`. `setLink` links to custom shows and to relative file paths. Add `EditorSnapshot.customShows`.
- 9d7d60b: Place and mirror right-to-left glyphs in reading order in `runGlyphs`, warped text, and the PDF export.
- 8253ddb: Add the selection pane: the **Selection** side panel tab and the `SelectionPane` component. `SidePanel` takes `tab` and `onTabChange` (`v-model:tab` in Vue). Add `requestPane` and `listenPaneRequests`. The Vue adapter requires Vue 3.5 or later.
- 9d7d60b: Add slide comments with the comment commands, `readCommentThreads`, the `pane` option of `reviewModule`, and `PptxEditorReview`, `useReview`, `useReviewOf`, `useReviewItem`, and `useReviewAuthor` from `@pptx-editor.dev/pro/react` and `@pptx-editor.dev/pro/vue`. The room format is now 7, so update every peer of a room together.
- 8253ddb: Link text to a slide or an email address. `setLink` takes `#slide-<n>`, `#first-slide`, `#last-slide`, `#next-slide`, and `#previous-slide`. `HyperLink.Fields` renders a wrapper, so its `className` goes on that wrapper.
- 3d5112e: Add the slide master view (`setPresentationView` with `slideMaster`): edit the shapes, placeholders, and background of layouts and masters, and every slide on them updates. Open it from **View**, the status bar, or **Edit layout** on the slide. `SlideSummary` gains `template`, `name`, `usedBy`, and `masterId`.
- 8253ddb: Change the slide size with `setSlideSize` or **Page setup**.
- 6ddad03: Typing makes no automatic capitals, curly quotes, or dashes of its own, applies the changes of mobile keyboards and systems that offer them, and keeps AutoCorrect for symbols, the ellipsis, fractions, and typed list starts. A peer edit before an input method composition ends it, and its unfinished text is refused with a message.
- 8253ddb: A new table or picture fills an empty placeholder. Empty placeholders show **Table** and **Picture** buttons.
- 9d7d60b: Draw warped text in the editor and the PDF export. Set it with `setTextWarp` or `Toolbar.TextEffects`.
- 9d7d60b: Draw 3-D shapes with `drawingModule` from `@pptx-editor.dev/pro/drawing`, and preset shadows in every edition. Set bevels, 3-D rotation, and blur with `setShapeEffect` or the Shape Effects menu.

### Patch Changes

- f448820: Decks with hostile SVG pictures, very large glow or soft-edge effects, and very long text no longer freeze the editor. Complex SVG pictures draw their raster alternative.
- 30dc48e: Align text on centered, right, and decimal tab stops in the editor and the PDF export.
- 9d7d60b: Keep more of the file and converge in collaboration when you edit animations and transitions. `setTransition` refuses unknown kinds. Add `animationStartLabel`.
- f448820: A font that never loads no longer blocks the page or a PNG or ZIP export for more than 2 seconds.
- f448820: Paint oversized grapheme clusters in bounded pieces so text paint never blocks input.
- f448820: Keep memory level in long sessions: thumbnails and text measurements are bounded.
- f448820: Draw outlines and borders that need more than 100,000 dash segments as solid lines. Save keeps the pattern.
- f448820: Prevent pauses on paragraphs with many tab characters and tab stops.
- a90b74e: Open the Bullets and Numbering dialog on the tab of the selected list. Add `SelectionFormat.bulletFormatMixed`.
- 9d7d60b: Check file links more strictly, keep safe file links through copy and paste, and refuse picture bullets over 25 million pixels.
- 7566504: A click selects the slide shape, not a layout or master shape at the same position in its part. A drag on the canvas around the slide selects the shapes it encloses, and a click or right-click there clears the selection. Each shape's outline shows over the dashed box of a multiple selection.
- 5c0bcca: Clear stale chart drafts without moving focus, and preserve drafts when categories or series are appended. Hide placeholder insert buttons while another object is selected or edited. Show keyboard tooltips immediately and skip entry animation when moving between nearby controls in React and Vue.
- f448820: Paste HTML that contains angle brackets faster.
- f448820: Fix **Copy** in the slide list. A slide copy holds only the selected slides and the parts they use.
- 9d7d60b: Size equation scripts and equation lines more accurately.
- 9d7d60b: Draw normal text in equation scripts at the run's size.
- b0c181d: Improve rendering fidelity: selectable glow text in printed PDFs, measured pattern fills and compound lines, Arabic baselines, vertical and stacked text, and text warp sizes. A path that starts without a move draws nothing, and the PDF export draws pattern fills, compound lines, and smooth enlarged pictures.
- 8253ddb: Fix focus in the pattern and gradient dialogs. `setShapePicture` takes `mime`, and `slideBackground.tile` reports tiled backgrounds.
- 9d7d60b: Keep emoji sequences, flags, combining marks, and Hangul jamo whole at line breaks.
- a90b74e: Highlight every selected line of justified text.
- f448820: Set borders on large tables faster.
- f448820: Delete, duplicate, hide, and show thousands of slides at once without freezing the page.
- 9d7d60b: Take strikethrough position and thickness from the font, and measure missing characters more accurately.
- 5b6ead8: Drag from anywhere on a shape of a multiple selection, including its text, to move all selected shapes.
- a90b74e: Outline each shape of a multiple selection outside its text. Add the `--doc-selection-mark` color. Selection marks no longer use `--doc-primary`.
- f448820: `usePptxSource` stops stalled downloads with a `TimeoutError` and oversized downloads with a `RangeError`. Fonts hold the open for at most 2 seconds, and `registerFontFaces` takes `waitMs`.
- f448820: Open large slides without long main-thread tasks. Add `PaintOptions.view`.
- f448820: Run **Replace All** on long decks in about half the time.
- 9d3e18e: Keep the editor responsive on slides with thousands of shapes. On selections of more than 250 shapes, `can()` checks only the editing mode for some commands, and `exec()` makes the full check.
- f448820: Paste tens of thousands of lines into a text box in about a second.
- 7666155: Show a rotate pointer on the rotation handle.
- f448820: Scale down large pictures on screen so slides with many large pictures no longer freeze the editor. Export and save use the stored pictures.
- cbee759: Show only the dragged slides in the slide drag image.
- 9c48ff4: End the slide show when the browser leaves full screen, so one Escape closes the show.
- 9d7d60b: Draw more warp shapes correctly, and draw text flat when its warp is too complex. Removing an inherited warp writes `textNoShape`.
- 9d7d60b: Fix 3-D shapes with zero height, turned faces, and inherited cameras.
- 30dc48e: Document that `rot` of `setTransform` and `setTransforms` is in degrees.
- Updated dependencies: @pptx-editor.dev/i18n@0.3.0

## 0.2.0

### Minor Changes

- db9407d: Draw diagrams (`dgm:` graphic frames) from their saved drawing in the editor and in PDF export. A diagram stays read-only and selects as one object. A drawing past 512 shapes or 8 group levels, or past 4096 shapes and groups on one slide, shows the placeholder. A diagram with no saved drawing still shows a placeholder, and the PDF export still reports `frame.diagram` for it. `ResolvedShape.textXfrm` gives the text rectangle of a diagram shape, and the layout `frame` item gives the laid-out drawing as `drawing`.
- a3afcdd: Charts now draw from the values cached in their chart parts when `@pptx-editor.dev/pro/drawing` is installed (`drawingModule({ licenseKey })` or `installDrawing()`). Bar, column, line, area, scatter, pie, doughnut, and radar charts draw with titles, legends, axes, gridlines, data labels, and number formats. Other chart types, and every chart without the module, keep the placeholder. `@pptx-editor.dev/pptx-to-pdf` draws charts in its PDFs, and reports `frame.chart` only for the chart types the module leaves out. The core adds the `chart` renderer key to `installDrawingRenderers`, the resolved `chart` part of a chart frame, the laid-out `chart` items of a frame, and `drawingCapabilities().chart`.
- c292536: Glow, inner shadow, reflection, and soft edge now paint through the new `@pptx-editor.dev/pro/drawing` entry, as in DOCX Editor. Register `drawingModule({ licenseKey })` in `modules`, or call `installDrawing()` for headless rendering. Without it, a shape or picture paints without these four effects; outer shadows still paint, and the effect commands and save keep every effect. `@pptx-editor.dev/pptx-to-pdf` always installs the module, and its PDFs now draw reflections with their fade (`effect.reflection-blur` reports the blur that is left out). `@pptx-editor.dev/core/output` no longer exports the internal `glowSpread` and `innerShadowShift`.
- c292536: Without the drawing module of `@pptx-editor.dev/pro`, the chrome no longer offers glow, inner shadow, reflection, or soft edge. Shape Effects shows only the outer shadows, and Picture Styles shows only the frame styles. The effect commands still write every effect, and save keeps it. New `drawingCapabilities()` in `@pptx-editor.dev/core/layout` says what the installed renderers paint, and `chromeOfferedControl(slot, control)` in `@pptx-editor.dev/core/editor` gives the choices a slot offers in this build. The controls and the `useEditorValueCommand` options of React and Vue refresh after an install; `drawingRenderersVersion()` and `subscribeDrawingRenderers(listener)` in `@pptx-editor.dev/core/layout` give the signal.
- 84256e4: Long decks open faster: the slide rail and the Slide Sorter paint the thumbnails in view at once, and the others when they scroll into view or when the browser is idle. `renderThumbnail` still paints at once by default; pass `{ defer: true }` to paint as the rail does, and call the function it returns when the element goes. Shape drags stay smooth because the deck changes once, on release, so collaborators see a drag only when it ends. The preview shows the size and text scale that autofit gives on release, and autofit text in a scaled group now fits at the size the group draws it. Escape, a lost window focus, an undo, or a change to a dragged shape or its group cancels the drag; a change to another shape keeps it. An `Editor` implementation must now return a disposer from `renderThumbnail`.
- aa99dad: Lists and text are faster to edit from the keyboard.

  - Enter starts a new list item at the same level, also on an empty item.
  - Tab and Shift+Tab change the level only at the start of a list item or across paragraphs. Elsewhere, both keys type a tab.
  - Backspace at the start of a list item removes its bullet or number and keeps its level. The text moves to where the bullet was, and the next Backspace joins the item to the paragraph above. The new `removeBullet` command does this step.
  - Ctrl/Cmd+L, E, R, and J align paragraphs. Ctrl/Cmd+Shift+> and < step the font size. Ctrl/Cmd+] and [ step the list level. Shift+F3 steps the case.
  - Alt/Ctrl+Up and Down move to a paragraph start. A word step forward stops at the start of the next word. Cmd+Backspace deletes the word before the caret.
  - Enter on a selected shape selects all its text.
  - AutoCorrect works while you type: curly quotes, symbols, fractions, en dashes, sentence capitals, and lists started by typing `1.`, `1)`, `*`, or `-` and a space. Backspace right after a new list keeps the typed text. The new `autoCorrect` option and prop turn AutoCorrect off.

### Patch Changes

- 4594311: Draw text in Carlito, Caladea, or TeX Gyre Adventor with that font when a deck names it, not with the Liberation Sans fallback.
- 0057839: The editor chrome is easier to use with assistive technology and high contrast themes. `PptxEditor.Viewport` is a landmark region named "Presentation editor"; its new `label` prop gives another name, and `label={false}` removes the region. If your own `header` or `main` is inside the viewport, set `label={false}`, so your landmarks stay at the top level. Slides in the rail and the slide sorter take their name ("Slide 3", "Slide 3 (hidden)") from hidden text, and the thumbnail art is hidden from screen readers. The items have no `aria-label` now, so a test that finds a slide by its label (`getByLabelText('Slide 3')`, `[aria-label="Slide 3"]`) must find it by role and name (`getByRole('option', { name: 'Slide 3' })`). With a forced-colors theme, selected slides, pressed and checked toggles, focus rings, disabled controls, and card edges stay visible in system colors. Color swatches are 24 by 24 pixels, and 20 by 20 pixels in a dialog that is too narrow for them.
- 7d4b0be: Place diagram text lines where the reference PDFs put them: diagram text spaces its lines on the font's ascent plus descent, not on 1.2 times the font size. A font that a deck names now kerns (`kern`) only when it has a `kern` table, so Carlito text draws with its plain advances, as in the reference PDFs. A substitute font, also one from a host substitution, keeps its own kerning pairs.
- 5a11387: Typing and dragging stay fast in large decks, because an edit on one slide no longer makes the toolbar and slide list recheck every slide.
- bfca3d6: The Find and Replace buttons are off in the slide sorter. They turn on again in the Normal view.
- 159eb87: Without the drawing module of `@pptx-editor.dev/pro`, Shape Effects can now remove a reflection, glow, or soft edge from the file. The menu offers No reflection, No glow, or No soft edges when the selected shapes or pictures have that effect, and No shadow also removes an inner shadow. The menu follows the selection. `chromeOfferedControl(slot, control, editor)` takes the editor to give these rows to a custom control.
- 0653436: A keystroke in a deck of 5,000 slides now costs about the same as in a short deck. An edit records only the parts it changes and copies no list of every part. The slide summaries, the font list, and the font notice update from the changed parts only. The slide rail renders only the items whose slide changed, a thumbnail out of view takes no layout or paint, and the canvas reads its fit zoom only when the slide or canvas size changes.
- 5a03952: Published packages no longer ship source maps, so a stack trace points into `dist/`. Every JavaScript file of `pro`, `pptx-to-pdf`, and `editor-api` starts with its license header, and these packages are minified. The preset shape geometry in `core` carries the Ecma copyright notice in a legal comment, so bundlers that keep legal comments carry the notice into your app bundle.
- 136b3b5: Draw dashes and line ends as the reference PDFs show them, in the editor and in PDF export. Line ends on a line thinner than 2 pt take the size of a 2 pt line. Triangles, stealth arrows, open arrows, ovals, and diamonds take their measured sizes, and the line stops under each head at its measured point. A preset dash with square caps keeps its flat length, and only the ends of the line get the cap. The PDF export now draws dashes and line ends, and no longer reports `line.dash` or `line.ends`. The `arrowhead-joins` approximation is gone. A custom dash keeps at most 64 dash and space pairs, a negative length counts as 0, and a pattern with no length draws a solid line.
- 6bed74e: Let a tall menu scroll on a short screen also after it is placed a second time. Before, its last rows could be out of reach.
- 0593988: Load the packaged substitute fonts under Node, so headless layout and PDF export measure and draw text with real font bytes. `fontReport.substituteFailures` and `fontResolution.substituteFailures` list each face that fails to load as `{ family, file, diagnostic }`, and the PDF export reports each one as a document-wide `font.substitute-failed` diagnostic. The PDF export now draws single and double underline and strikethrough, and its `font.missing` diagnostic names the font. The editor also opens a deck in a DOM without the CSS Font Loading API.
- b906153: A screen reader now hears the alt text of a picture on the slide. A described picture is an image named by its description. A screen reader skips a decorative picture and a picture with no description. When Tab selects an object, the screen reader hears its kind, its name, and its description. The selection overlay is hidden from assistive technology. In the slide show, a screen reader reads the slide text and the alt text of its pictures. `PaintOptions` takes an optional `altText` port. Without it, the paint has no ARIA.
- 60ed234: A long deck with a damaged slide or notes slide is refused at once, wherever the slide is read. After edits, the deck stays open read-only with `snapshot().readOnlyReason`, a status bar message says why, its other slides go on opening, and commands, undo, save, and automation writes and exports are refused. `snapshot().isOpening` is true until the first slide shows, `load` accepts any `startSlide` number, and the slide rail mounts in steps of about 8 ms.
- 60ed234: A long deck shows its first slide and takes input before the rest is ready: the other slides open in the background, and `snapshot().pendingSlides` counts them. `load(bytes, { startSlide })` opens another slide first. Edits, undo, Find, and save work before the deck is ready. Decks with up to about 10,000 slides now open, and the slide rail re-renders only the slides that change.
- 0653436: A slide rail thumbnail out of view no longer paints when its slide finishes opening or the rail renders again; only a thumbnail asked for the first time paints at once. The canvas fits the slide again when its surface padding (`--doc-slide-padding`) changes. Moving between slides on one layout no longer checks New Slide again, so a slide switch in a 5,000-slide deck costs about a third of before. `registerFontFaces` takes a `family` option that names each face in the font set.
- 60c621b: Shrink on overflow now ignores empty paragraphs at the end of the text. A new empty line at the end no longer makes the text smaller. At an 85 % font scale, shrink on overflow tries 10 % less line spacing before 20 % less.
- 6bed74e: Keep keyboard focus on the current slide when you leave the slide sorter. Before, a layout that swaps the slide rail and the slide sorter left focus on the page body after a switch back to the Normal view.
- db11b83: The packaged editor keeps the view switch, the zoom, and the font notice above the speaker notes. They no longer cover the notes text. The canvas leaves room under the slide for them, so they also do not cover the slide.
- 14a9bc9: The hidden text input of the slide now has a form field name, so the browser reports no unnamed field.
- 1358a9d: Tables now show editing chrome on the canvas. A handle at the top-left corner selects and moves the table, grid lines drag, and "+" buttons insert rows and columns. Cell ranges copy and paste as tab-separated text, Shift+Arrow extends into a cell range, and the cell menu groups Insert, Delete, and Select in submenus. A table selected as an object has its own context menu kind, `tableFrame`, with the Insert submenu. The Format panel sets row height, column width, and table style options, and the Borders menu draws with a pen color, style, and weight. `insertColumn` now keeps the table width, and the columns narrow in proportion.
- cd341f2: Each package now accepts only the same minor version of `@pptx-editor.dev/core` as a peer, for example `~0.1.0`. The links in the package READMEs now open from npm.
- Updated dependencies [0057839]
- Updated dependencies [ba27037]
- Updated dependencies [5a03952]
- Updated dependencies [b906153]
- Updated dependencies [60ed234]
  - @pptx-editor.dev/i18n@0.2.0

## 0.1.0

### Minor Changes

- 412d750: `PptxEditor` and its root take a `modules` prop for the pro review and collaboration modules, a new `fontFamilies` list updates the font picker in place (`setFontFamilies`), and `save()` returns `Uint8Array<ArrayBuffer>`, so `new Blob([bytes])` type-checks on TypeScript 5.7 and later.
- 412d750: A title shrinks to 90 % at most on overflow, the font size box shows the size the text is drawn at, and a new Text fitting toolbar control (`paragraph.autofit`) switches between no autofit, shrink text on overflow, and resize shape to fit text.
- 412d750: Add `@pptx-editor.dev/editor-api`, an Office.js-shaped API that edits slides, shapes, text, and tables on a server or in an open editor, over the new DOM-free automation host in `@pptx-editor.dev/core/automation`.
- 412d750: Bind shapes by id with `Presentation.bindings`, `BindingCollection`, and `Binding`; the runtime keeps bindings in memory and never saves them in the file.
- 412d750: Draw `getImageAsBase64` pictures on a server with `createServer({ rasterize })`: the engine paints the SVG with the editor's own renderer and your function turns it into a PNG.
- 412d750: A sync that splits before a read is now one undo step on a live editor: automation batches that carry the same `historyGroup` share one history entry.
- 412d750: Read and delete the hyperlinks of a text range through `TextRange.hyperlinks`, a `HyperlinkScopedCollection` of the text links that overlap the range.
- 412d750: Add the Bullets and Numbering galleries (`setBulletFormat`, the `list.bulletStyle` and `list.numberStyle` dropdowns), `PptxEditor.BulletsAndNumberingDialog` for size, color, and start number (with the dialog named parts, `useBulletsAndNumberingDialog`, and Format > Bullets and numbering…), and `useBulletFormat` in React and Vue.
- 412d750: Text lines now follow the measured line spacing, paragraph spacing, and stored-autofit rules (`a:lnSpc`, `a:spcBef`, `a:spcAft`, `a:normAutofit`), and shrink on overflow reduces line spacing before font size. `baselineOffsetPt` takes no spacing argument now; the four-argument form is deprecated.
- 412d750: Tab and Shift+Tab move the selection through the shapes on the slide, a table cell gets its own context menu (`CanvasMenuKind` `table`) with row and column commands, and the canvas keeps the caret in view, places IME input at the caret, shows shapes outside the slide dimmed, and zooms in 10 % wheel steps within one zoom range.
- 929ca86: Build your own chrome with DOCX Editor's hooks. `useZoom` reads and sets the slide zoom, steps it, and fits the slide. `useEditorEvent` subscribes to `change`, `selectionChange`, `rejection`, and `openFailure`, and `onEditorEvent` gives the same events without an adapter. `useEditorSnapshot` follows every editor change, and `useScopeClassName` returns the classes that make the `--doc-*` tokens apply to your own parts. Vue has the same composables.

  More of DOCX Editor's hooks have PPTX twins, in React and Vue: `useChromeTranslate`, `useToolbarContext`, `useToolbarLabel`, and `useToolbarLabelFor` for labels, `useHistoryGroup` to make one gesture on your own control one undo step, `useEditorCaret` for the caret while text is edited, and `useDocumentSearch` for your own find bar. `Toolbar`, `Menu`, `ContextMenu`, `SlideRail`, and `StatusBar` take DOCX Editor's `t` prop. `StatusBar.Action` adds your own button to the status bar. `SlideRail.Expand` changes the Show thumbnails button of the folded rail, `toggle={false}` now also removes a `SlideRail.Collapse` child under `preset={false}`, a Vue `v-if` child no longer counts as a rail action, and the rail keeps the current slide in view when its panel changes size.

  `<PptxEditor>` takes DOCX Editor's part props: `toolbar`, `menu`, `contextMenu`, `hyperlinkPopup`, `slideRail`, and `notesPane` each take `true`, `false`, or the part's props, and `contextMenu` and `hyperlinkPopup` set the same `popups` entries. `useHyperlinkPopup` and `useHyperlinkPopupInstance` give the link popup's state with no UI, and with `popups.hyperlink: false` a mounted host panel opens for the link controls. Named menu rows (`ContextMenu.Cut`, `ContextMenu.MergeCells`, `Menu.PageSetup`, `Menu.Cut`, and more) change or hide one row with `label`, `icon`, `className`, and `hidden`. `FindBar`, `OpenFailure`, `FontNotice`, and `EditNotice` take `t`, and `useOpenFailure` takes `{ t }`. `usePptxSource` fetches a deck and resolves its fonts as DOCX Editor's `useDocxSource`, and `useEditorHostDocument` returns the document that the slide is mounted in. Vue has the same props, parts, and composables.

  The `--doc-slide-padding` token sets the room around the slide in the canvas (default `24px`), and zoom to fit keeps it, so a host can compute the fitted slide height for a width. The slide menu of a horizontal rail says Move left and Move right, with their shortcuts. A link that the open link popup refuses shows its reason once, in the popup, and not again in the edit notice. `useHyperlinkPopup().open(link)` checks `link.url` with `sanitizeHref` again and ignores the given `href`. `useDocumentSearch` reads the matches again when a hook mounts after edits made while none was mounted. Vue `usePptxSource` keeps the deck when a getter returns a new `fonts` value, and keeps the old bytes while a new URL loads, as React does. Vue `useHistoryGroup` binds an element from an iframe.

  `PptxEditor.ContextMenu` placed in the root or the viewport is the canvas menu, as in DOCX Editor, through the same entry as `popups.contextMenu`, which wins over it. It takes `disabled` and `onOpenChange` (Vue: `openChange`). The link popup opens at the selected text and has Cancel. A horizontal rail narrower than 420px keeps New slide and folds the other slide actions into one More menu. A right-to-left horizontal rail names its moves, shortcuts, and icons by its direction, as its arrow keys step. A change of a compound's `t` between set and unset no longer remounts it.

- 929ca86: Match the editor chrome to your app with public API only. `--doc-font-ui` now sets the font of the whole chrome, `--doc-radius-surface`, `--doc-radius-control`, and `--doc-radius-pill` (the zoom pill and chips) set its corners, the dialog panel falls back to `--doc-radius-surface`, dialog controls read `--doc-dialog-control-radius`, then `--doc-radius-control`, and the primary dialog button reads `--doc-primary-hover`. The slide rail's action row has named parts (`SlideRail.AddSlide`, `ChooseLayout`, `Duplicate`, `MoveEarlier`, `MoveLater`, `Delete`, `Collapse`, and `Action`) with `hidden`, `icon`, `className`, `asChild`, and `preset={false}`. A horizontal rail sets its action columns to half the buttons that show, rounded up, so a rail with `toggle={false}` shows its six buttons as three over three. The notes field fills the height that a host gives the notes pane. A focused rail slide rings its thumbnail, and the custom color field is as tall as Apply beside it. A context menu that is too tall for the room above or below the pointer now stays at the pointer and scrolls, so a slide menu opened in a rail at the bottom of a short window no longer covers the toolbar.
- 412d750: Collaboration sessions can own undo and redo, report a status snapshot with typed failure codes, and exchange presence and selections. The canvas shows collaboration peers' selected shapes and text carets. Custom `EditorCollaborationSession` implementations must now provide `statusSnapshot()`, and `subscribeStatus` listeners receive the reason code and detail.
- 412d750: Right-click a slide in the rail or the slide canvas to open a context menu with icons, shortcut hints, and the reason when a command is unavailable.
- 412d750: Add a font substitution notice with local font access, and upright East Asian characters in vertical text.
- 412d750: After you delete slides or shapes, the edit notice says what went and offers Undo for ten seconds; `snapshot.lastRemoval` reports the removal.
- 412d750: Dialogs expose DOCX Editor's named parts (`Header`, `Title`, `Body`, `Footer`, `Field`, `Error`, `Apply`, `Cancel`, `Reset`) over a draft, with `usePageSetupDialog` and `useBackgroundDialog`: Format Background (the menu row is now "Format Background…") applies its choice on OK as one undo step and Cancel discards it, Page setup reports the appearance through `onThemeChange` on OK instead of on each click and has OK and Cancel instead of Close, and the Vue adapter gains the `popups` registry and the Page setup dialog.
- 412d750: Toolbar slot ids now use the DOCX Editor names (`font.family`, `font.size`, `format.clear`, `list.bullet`, `list.numbered`, `list.indent`, `list.outdent`, `list.lineSpacing`, `list.bulletStyle`, `list.numberStyle`), and `Toolbar.FontFamily` has `Trigger`, `Content`, and `Item` parts in React and Vue.
- 457a754: East Asian text measures and draws with each run's `a:ea` font (complex-script text with `a:cs`, symbol characters with `a:sym`), and a theme with an empty `a:ea` uses its script font for the run's language. `eaLnBrk="0"` now breaks East Asian text between any two characters with no kinsoku rule, `latinLnBrk="1"` breaks inside Latin words, Korean text breaks at spaces, `hangingPunct` lets a comma or full stop hang past the line end, the presentation's `p:kinsoku` lists replace the built-in lists, and justified East Asian lines spread between characters, as the reference PDFs show. A missing East Asian font falls back to a host CJK face for the text's language, such as Noto Sans CJK JP, and a character that the run's face lacks uses another loaded face. The canvas shows the text that an input method composes at the caret, and the key that ends a composition runs no shortcut. `@pptx-editor.dev/i18n` adds Japanese (`/ja`), Korean (`/ko`), and Simplified Chinese (`/zh-CN`) catalogs, and `@pptx-editor.dev/pptx-to-pdf` draws East Asian text with Noto Sans CJK JP when the optional `@docx-editor.dev/fonts-cjk` is installed.
- 412d750: Typing and dragging stay fast on large decks: an edit lays out and repaints only the slides it changes, thumbnails repaint when the editor is idle, and two editors on one page no longer share SVG ids or link shortcuts.
- 412d750: Fix lost or misplaced edits: speaker notes stay on their slide, undo and redo return to the edited slide, deleted slides leave no broken links, emoji and fields edit as one character, and refused edits show a reason.
- 412d750: `createPptxEditor` accepts `modules` for review and collaboration, and the store can publish parts that a collaboration replica rebuilt.
- 412d750: Draw scaled, skewed, aligned, and rotating shadows, reflections, and effects on text in shapes without fill, without clipping large blurs.
- 412d750: A click in an empty text placeholder or an empty text box now places a visible caret, so you can type into a new slide's title and body at once. Adds `hasCharacters` and `ResolvedShape.textBox`.
- 412d750: Draw rectangular path gradients, preset patterns, gradient text, tiled pictures at their natural size, and compound lines.
- 412d750: Gradient, tiled-picture, and picture fills render closer to the reference PDFs (gradients gain `tileRect`), fill overlays draw (`ResolvedEffects.fillOverlay`, `BlendMode`), and `DocumentSession.imageSize` uses 72 DPI for an image without a stated resolution.
- 412d750: Find and replace in slide text, tables, and speaker notes (`editor.find`, the `replace` and `replaceAll` commands, and the `FindBar` with Ctrl/Cmd+F and Ctrl/Cmd+H), and export of slides as PNG, a ZIP of PNGs, or standalone SVG (`exportSlidePng`, `exportSlidesPngZip`, `exportSlideSvg`).
- 412d750: Add DOCX Editor's font configuration API: the `fonts` option and prop (a `FontConfiguration`, a fragment, or a `FontResolver` such as `packagedFonts()`), `editor.setFonts()`, `onFontError`, `useFonts`, `loadFonts`, `createFontSource`, `customFonts`, and `deferFonts`, and replace `fontProvider` and `addFonts` with them.
- 412d750: Add `focus()` on the editor, superscript and subscript (`script.super`, `script.sub`, Ctrl/Cmd+Shift+= and Ctrl/Cmd+=), the Character Spacing and Change Case menus, the Font dialog (`setFontFormat`, `PptxEditor.FontDialog` with the dialog named parts and `useFontDialog`), and `useFontFormat` in React and Vue; formatting at a caret now applies to the word around it, or to the text typed next at a word edge.
- 412d750: Add the format painter: the `format.painter` toolbar button, Ctrl/Cmd+Shift+C and Ctrl/Cmd+Shift+V, and the `toggleFormatPainter`, `copyFormat`, and `pasteFormat` commands copy text or shape formatting and paint it as one undo step.
- 412d750: An empty list item shows its bullet or number dimmed while the caret is in it, and the caret starts where the item's text will start.
- 412d750: Edit inside groups, select and transform several shapes together (Shift+click, marquee, Ctrl/Cmd+A), group and ungroup, and copy, cut, and paste shapes within and between decks.
- 412d750: The core package now bundles its text shaper, so Bun and esbuild apps build, and `setHarfBuzzWasmUrl` points the shaper at a self-hosted `@pptx-editor.dev/core/harfbuzz.wasm`.
- 412d750: Group undo steps with `Editor.beginHistoryGroup()` and `exec(command, { historyGroup })`, restore the selection after a step on redo, and commit `projection` or `awareness` transactions that add no undo step; `runToolbarCommand` and `useEditorValueCommand().execute` take `{ historyGroup }` last; `historyGroup` replaces the store's `mergeKey` and `setTableGrid.gesture`, `closeHistoryGroup()` replaces `sealHistory()`, and `redo()` returns the selection after the step.
- 412d750: The slide rail takes `orientation="horizontal"` to run as a row under the slide in a tall, narrow host, and it keeps the current slide in view by scrolling only the rail, so a page around the editor no longer moves.
- 412d750: A click into linked text opens a link popup with Copy, Edit, and Remove (a read-only editor shows only the target and Copy), and `PptxEditor.HyperLink` and `useHyperlinkPopup` let you restyle, replace, or rebuild its parts; a `popups.hyperlink` renderer shows this reading mode only when registered with `definePopup(Component, { reading: true })`.
- 412d750: Add a loading screen (`PptxEditor.Loading` in React, `PptxEditorLoading` in Vue) that shows while a deck opens, and paint it before the engine parses a large deck.
- 412d750: `PptxEditor.Menu` and `PptxEditor.ContextMenu` render the menu bar and the canvas menus from a core registry (`CHROME_MENUS`, `CANVAS_CONTEXT_MENUS`) with `slotId` rows, `Group`, `Separator`, and `Submenu`, the `popups` registry gains `hyperlink`, `find`, `contextMenu`, and `railContextMenu`, `PptxEditor.Root` now hosts the link popup, and `useEditorCommand` runs dialog, clipboard, find, link, and slide show slots (in Vue, the clipboard and pictures; the others show as disabled with the reason).
- 412d750: Speaker notes show their formatting and keep it through every edit, and the notes pane sets bold, italic, and underline (Ctrl/Cmd+B, I, U, its buttons, or the toolbar while the notes have the cursor) through the new `formatNotes` command.
- 412d750: `PptxEditor` now shows a notice that says why a file did not open, with `PptxEditor.OpenFailure`, `useOpenFailure`, the `openFailure` option, and `renderOpenFailureActions` (the Vue `openFailureActions` slot) to change it.
- 412d750: The slide rail and the notes pane take DOCX Editor's pane props (`open`, `defaultOpen`, `onOpenChange`, `className`, and `paneWidth` and `toggle` on the rail), the side panel takes `className` and `paneWidth`, `useNotesPane` and `useEditorColorMode` give the notes state and the resolved theme, and `PptxEditor.Root` takes `colorMode` (`'light'`, `'dark'`, or `'system'`) for the chrome, with `colorMode` and `useEditorColorMode` in Vue too.
- 412d750: Add the Paragraph dialog: `setParagraphFormat` sets alignment, indents, space before and after, and line spacing as one undo step, `PptxEditor.ParagraphDialog` (with the dialog named parts and `useParagraphDialog`) opens from Format > Paragraph…, Line spacing options…, and the text context menu, `useParagraphFormat` reads and writes the same fields in React and Vue, with its `ParagraphFormatRead` and `ParagraphFormatCommand` types, and `setLineSpacing` now refuses a multiple below 0.01 or above 9.99, as the dialog does.
- 412d750: Pictures can be cropped, changed, reset, adjusted, styled, sized, and given alt text through new commands, the toolbar's `image` group, and the `imageAltText` and `imageProperties` popups, and picture borders now draw outside the picture.
- 412d750: Empty placeholders show their prompt text ("Click to add title", or the layout's custom prompt) in the editor in the style typed text takes; thumbnails, exports, and saved files never hold it.
- 412d750: Add PPTX Editor v0.1: standards-based slide rendering (ECMA-376), a minimal editing slice, and the React adapter.
- 412d750: The Vue adapter, the pro modules for review and collaboration, and PDF export are now published with the other packages.
- 412d750: Add links, clear formatting, slide backgrounds, line end point editing, a searchable font picker with host-loaded families, zoom that scrolls to every edge, and slide rail shortcuts.
- 412d750: Add `PptxEditor.Ribbon` and `PptxEditor.StatusBar` (Vue: `PptxEditorRibbon` and `PptxEditorStatusBar`), so your editor can show its commands on tabs, with contextual Format and Table tabs, and slide x of y, notes, views, and zoom under the slide.
- 412d750: `moveSlides` and `moveSlide` take an optional `section`, so a drop below a section header or a Ctrl/Cmd+Arrow step across one puts the slides into that section, and the saved file keeps one slide list with a valid id for every slide after two collaborators add the first slide at the same time. Behavior change: `moveSlide` now follows the rule of `moveSlides`, so a slide moved up to the first place of a section joins the section before it instead of that section; pass the section's id as `section` to keep the earlier result.
- 412d750: Sections show in the rail and the slide sorter and can be added, renamed, removed, moved, and collapsed (`addSection`, `renameSection`, `removeSection`, `removeAllSections`, `moveSection`, `setSectionsCollapsed`, the `section.*` slots), and the new Slide Sorter view (`setPresentationView`, `PptxEditor.SlideSorter`, the `view.presentationView` slot) shows every slide by section. The `railContextMenu` popup entry covers the slide sorter, and the new `sectionContextMenu` entry (`SectionContextMenu`) replaces or turns off the section menu. A slide entry that repeats a slide id of another slide keeps its slide with a fresh id, so the slide list that the editor shows, the commands, and the saved file agree. In the Vue adapter, the `section.*` slots draw as buttons and `view.presentationView` works through `useEditorCommand`. The default editor's zoom pill moved into the status bar, next to the view switch.
- 412d750: The toolbar shows only the controls for the selection (set `contextual={false}` to show every group), and superscript, subscript, character spacing, and columns leave the default bar and `formattingBarChromeGroups()`.
- 412d750: Add shadow, reflection, glow, and soft edge presets, Quick Styles, and commands to distribute, flip, rotate, lock, hide, and rename objects, with toolbar parts that a host places and a typed `useEditorValueCommand` hook.
- 412d750: Add a visual shape gallery, gradient fills with a custom gradient dialog, a line tool with editable line ends, vertical text alignment, single-click text editing, and a toolbar overflow menu.
- 412d750: Add shape fill, border color, border weight, border dash, and text fitting commands and controls, an editable Format panel, and a Page setup dialog that replaces the Settings tab.
- 412d750: Add change layout, reset slide, hide slide, and New slide with a layout gallery, through the new `applyLayout`, `resetSlides`, and `setSlidesHidden` commands, the `slide.*` slots, the rail's context menu, `LayoutGallery`, and the `useSlideLayouts` hook in React and Vue.
- 412d750: Select several slides in the rail with Shift+click (a range) and Ctrl/Cmd+click (one more or one less), then delete, duplicate, or move them together as one undo step.
- 412d750: The `setSlideNumbers` command shows or hides slide numbers on every slide through the layout's slide-number placeholder (`p:ph type="sldNum"`).
- 412d750: Present a deck full screen with `PptxEditor.Slideshow` and `useSlideshow()`, or F5 and Ctrl/Cmd+Enter, with the standard slide show navigation keys, hidden slides skipped, and the editor's own slide painting.
- 412d750: Shapes snap to smart guides while you move or resize them (edges, centers, the slide, and equal spacing), Alt turns snapping off, and View > Smart guides switches it.
- 412d750: The document store now refuses a transaction that breaks a table grid, a merge, a shape id, the slide list, a relationship target, or a content type, with a typed `tree-invariant` or `package-invariant` rejection that names the part and the rule.
- 412d750: Tables are editable: type in cells, insert tables, rows, and columns, merge and split cells, and format cells and table styles with new commands and the toolbar's `table` group.
- 412d750: Render tables with their styles, merged cells, borders, and rows that fit their text, and draw text in styled shapes in the style's font color.
- 412d750: Add font and underline color to the Font dialog (`setFontFormat` `underlineColor`, drawn from `a:uFill`), `PptxEditor.ColumnsDialog` (Format > Columns… and "More columns…") for the column count and spacing, and a custom bullet character and font in the Bullets and Numbering dialog.
- 412d750: Add Text Direction and Columns (`setTextDirection` with Office.js orientation words (`TextOrientation`), `setColumns` with `count` and `gapEmu`, and the `paragraph.textDirection` and `paragraph.columns` menus in the React toolbar), and resize-to-fit and shrink-on-overflow that follow rotated text, columns, and the text rectangle of shapes that are not rectangles; `mongolianVertical` and `wordArtVerticalRtl` are refused and listed as approximations.
- 412d750: Apply the Font, Paragraph, and Bullets and Numbering formats, superscript, subscript, Change Case, and character spacing to table cells, type the text slots in `ToolbarValueMap` (`font.size` steps with `{ step: 1 }` or `{ step: -1 }`), and export `TextFormatCommand`, `BulletGalleryKey`, and `NumberGalleryKey`.
- 412d750: Color menus show the deck's theme colors with their lighter and darker variants and write them as theme colors, and every toolbar menu works with the keyboard.
- 412d750: `PptxEditor.Toolbar` takes `preset`, `Toolbar.Slot`, and `Toolbar.Group` for customization, and `PptxEditor.Root` takes a `popups` registry with `definePopup` and `useEditorDialog`.
- 412d750: The toolbar gains DOCX Editor's named parts (`Toolbar.Bold`, `Toolbar.FontFamily`, …), `Toolbar.Action` and `Toolbar.Separator`, group `priority`, `pinned`, `after`, `className`, and `overflowContent`, and `overflow={false}` to wrap the bar instead of using a More menu; the Vue toolbar gets the named parts, `ToolbarAction`, `ToolbarSeparator`, `after`, and `className`, and its bar wraps until it has a More menu.
- 412d750: The React adapter exports its stylesheet as `@pptx-editor.dev/react/styles.css`, and the logic it shares with the Vue adapter now lives in core.
- 412d750: A literal tab, line feed, or carriage return in an XML attribute value now reads as a space, as XML 1.0 attribute-value normalization requires; if you kept attribute values from an earlier build, read the deck again.
- 412d750: In a collaboration session, two collaborators who change the same fill, outline, effect list, background, or text property at once now get one valid element, and the saved file opens without a repair prompt.

### Patch Changes

- 412d750: The React and Vue adapters add `useFontFamily()` for a host font picker, export the core types their props and hooks use (such as `PptxEditorInstance`, `EditorCommand`, and `ChromeSlotId`), warn in development when `modules` changes after mount, and no longer export the deprecated `WORD_DEFAULT_FONT`.
- 412d750: A slide draws the `mc:Choice` branch of `mc:AlternateContent` that requires only namespaces the engine reads, such as `p14`, and an edit of that branch leaves no out-of-date copy in `mc:Fallback`.
- 412d750: A binding whose shape or slide is deleted no longer binds a new shape that takes the same id; an undo that restores the shape makes it work again.
- 412d750: New shapes, slides, and copied comments get ids inside their schema range and unique on the slide, also when the file holds ids such as `4294967295` or `1e400`.
- 412d750: The canvas context menu's **New slide** row is the `slide.add` registry row, so `ContextMenu.Slot slotId="slide.add"` hides or replaces it.
- 412d750: The text caret takes the color of the text it sits in, so it reads as one solid line on dark and light slides alike.
- 412d750: Controls show a styled tooltip with the reason a control is off, the font picker groups the theme, deck, and other fonts and applies a theme font as a theme reference (`SelectionFormat.fontFamilyTheme`), color menus take a custom hex color, menus close on any press outside, a menu opens on its checked row, a selected section shows its first slide, Change case and Insert link act on the word at the caret, and undo, find, notes formatting, and keyboard focus work as expected.
- 412d750: Two peers who type at once into a table cell with no text body both keep their text, a blank second text body in a cell no longer adds an empty line, and the automation API reads and edits the text of every text body of such a cell.
- 412d750: Include component copyright and permission notices for the bundled HarfBuzz binary and runtime. Check dependency versions, binary hashes, and notice hashes before generating release notices.
- 412d750: Install `@pptx-editor.dev/core` from npm with a resolvable `@pptx-editor.dev/i18n` dependency.
- 412d750: A server picture now sends the rasterizer only the faces that may leave the engine, as the SVG export does.
- 412d750: An automation selection read now answers the selection that the selection writes before it in the same batch leave.
- 412d750: Font face ids are now unique for each open presentation, so a rasterizer's font registry never mixes the faces of two presentations.
- 412d750: A custom geometry path draws nothing before its first `a:moveTo`, so a path that starts with `a:lnTo` or `a:arcTo` no longer draws from the top-left corner.
- 412d750: Deleting, cutting, or ungrouping shapes, deleting a table, and turning slide numbers off now remove the animations and connector ends that name the removed shapes, so a saved slide never names a missing shape.
- 412d750: Every argument refusal now says what to pass, for example "Use '#RRGGBB' or a named color" or "Use a font size from 1 to 4000 points".
- 412d750: `PptxEditor` and its root now take a ref to a `PptxEditorRef` with `load`, `save`, `exec`, `snapshot`, `focus`, and `getEditor`, the same members in React and Vue.
- 3bf89a8: Menus, popovers, and tooltips now open at their controls in a transformed, scaled, or clipping host container. A host CSS reset no longer changes the chrome, and Ctrl/Cmd+F and the link popup now stay with their own editor.
- 412d750: Text lines take each font's OS/2 line metrics and its own ascent share, and a missing Japanese, Chinese, Korean, or common Latin font keeps its line positions.
- 412d750: When a deck embeds no regular face of a font, regular text now uses an upright face instead of the italic one.
- 412d750: Find counts and highlights each match in the speaker notes, Redo shows ⇧⌘Z on macOS, the custom color field shows the current color, and the slide sorter shows no zoom percentage.
- 412d750: The font notice drops the result of an earlier local font request when another presentation opens, and dialog buttons get a destructive style and press feedback.
- 412d750: Text now shapes with HarfBuzz 15.0.0, and `HARFBUZZ_VERSION` reports the new runtime.
- 412d750: Draw colors with the `a:inv` and `a:gray` transforms in the correct shade: `a:inv` inverts linear RGB components, and `a:gray` weights the sRGB components by the Rec. 709 primaries.
- 412d750: The core package now carries the full Ecma copyright notice for its preset geometry data, and every toolbar icon is an official Material Symbol.
- 412d750: Enter starts a new paragraph, so bullets apply to single paragraphs; Tab and Shift+Tab change the list level and move the text; Backspace or Enter on an empty item leaves a list; and bullets in placeholders keep the master's style.
- 412d750: The embedded font decoder's LZCOMP stage is a new implementation, written from its specification, that decodes every font exactly as before.
- 412d750: Draw shadow blur, glow, and soft edges at their measured size, put an inner shadow on the side its direction names, and keep a shape's outline inside its effects.
- 412d750: Escape in a menu bar menu now returns focus to its menu bar item, the open find bar no longer covers the slide, and a disabled control's reason is read once.
- 412d750: Describe every feature by its ECMA-376 behavior in docs and labels: the export menu item reads "Presentation (.pptx)", the diagram placeholder labels read "Diagram", and the diagram placeholder prompt now uses the i18n key `canvas.prompts.diagram`.
- 412d750: An embedded OLE object now shows the PNG, JPEG, GIF, or BMP picture of its `p:oleObj/p:pic` in the frame's box, in place of a labeled placeholder.
- 412d750: The package reader and writer now come from a shared internal OOXML module, with no change in behavior or public API.
- 412d750: A deck that inflates past 8 MiB at more than 200 times its file size is now refused, as in DOCX Editor (the threshold was 64 MiB), and a save stays within that cap, so a deck that opened opens again.
- 412d750: Each package now ships its Apache-2.0 `LICENSE` file and a README, and the `core` third-party notices name the Material Symbols and ECMA-376 geometry data it contains.
- 412d750: Pattern fills (`a:pattFill`) now draw 1 pt preset pixels on 8 pt tiles aligned to the slide, with measured bitmaps for twelve presets.
- 412d750: The PDF export draws scaled linear gradients, circle path gradients, and two-stop gradient colors with the same rules as the editor.
- 412d750: The picture Corrections control shows its brightness and contrast presets as a grid of preview samples instead of a long list.
- 412d750: `pptx-to-pdf` now draws cropped pictures, linear and path gradients (gradient text too), tables, outer and inner shadows, and glow, and reports each approximation with a diagnostic code; the codes `effects`, `picture.crop`, `path.fill-mode`, `fill.linear`, `fill.path`, and `fill.group` are no longer emitted, and `frame.table` only for a table frame without a grid. Many effects or gradients on one page now stay inside the paint budget and `timeoutMs`.
- 412d750: API reference comments now state each rule in place, and the developer documentation lives in the public docs pages.
- 412d750: Use available host faces or substitutes for embedded fonts that permit only preview and print. Keep the original font bytes and relationships when saving. Apply the same admission rule in editing and viewer sessions.
- 412d750: Collapse selected text to its start or end with Left or Right before the next edit.
- 412d750: Ctrl/Cmd+Z and redo now work while the slide rail has focus.
- 412d750: Open decks whose custom geometry asks for huge arcs without hanging, and draw text in flipped groups, line ends, trailing line breaks, aligned bullets, numbering restarts, arcs in stretched shapes, and faded text decorations correctly.
- 412d750: In a collaboration session, two peers that add or copy slides, pictures, links, shapes, tables, or comments at the same time no longer save one id twice.
- 412d750: Moving slides refuses an invalid target, the rail selection stays valid when a host deletes the current slide, and Ctrl+click on a Mac opens the context menu without collapsing the text selection.
- 412d750: Add the `menu.openSample` string, and list picture brightness and contrast (`a:lum`) as a known approximation.
- f59eaa3: A click on text that overflows its text box now selects the box and places the caret. Drag selection, double-click, and the text cursor also work on those lines.
- 412d750: Color transforms now read a percentage written with a `%` sign (`lumMod val="50%"`) and an integer with a leading `+`, so the transform draws the value the file states instead of 0.
- 412d750: Preset and custom shape geometry comes from one shared DrawingML geometry evaluator, and every shape draws the same as before.
- 412d750: Step the caret by word with Alt or Ctrl and the Left and Right keys, go to the text edges with Ctrl or Cmd and Home or End, select a Unicode word on double-click or with the format painter, and keep words and character clusters whole across run boundaries and in Thai, Lao, Khmer, Myanmar, and CJK text; the engine now needs `Intl.Segmenter` (see Installation).
- 412d750: The menu bar has **Insert > New slide** (Ctrl+M, ⌃M on a Mac, now also while you edit text or notes) and **Slide Show > Hide slide**, and `Menu.Item` takes `direct` to run a value slot at once or open its choices.
- 412d750: Text typed over a selection is one undo step, a quick drag in the slide rail or sorter reorders slides, the Format menu names its picture row Format picture, and the find bar moves the slide only when it would cover it.
- 412d750: Keep sections and custom shows in step when you add, duplicate, move, or delete slides, give a duplicated slide its own charts, comments, and embedded objects, and remove the parts only a deleted slide used.
- 412d750: A slide show that starts right after another one ends no longer closes at once, and leaving full screen keeps the show running in the window.
- 412d750: Refuse zip bombs, oversized embedded font tables, deep XML, and unsafe names in edits, and open and save decks with SVG media, encoded part names, or large blank bitmaps without data loss.
- 412d750: A table cell that holds two text bodies now shows, finds, and edits the text of both, as the saved file holds it in one body.
- 412d750: In a collaboration session, a table whose last columns or rows two people delete at the same time now leaves the slide and the saved file, so the saved file stays valid.
- 412d750: In a collaboration session, a table whose rows or merged cells two people changed at once, such as a merge while a peer deletes one of its rows, now shows the row below the merge on every replica and saves with valid merge markers; the room format is now 3, so a replica of an earlier build refuses the room.
- 412d750: In a collaboration session, text in a table cell that a peer merges, or that a concurrent row or column delete, insert, split, or merge moves, now shows once on every replica and is no longer lost; the room format is now 4, so a replica of an earlier build refuses the room.
- 412d750: A table cell with an `hMerge` or `vMerge` that no `gridSpan` or `rowSpan` reaches is drawn with its text, and you can select, edit, copy, and duplicate it.
- 412d750: In a collaboration session, a table whose rows concurrent structure edits leave with too few or too many cells now shows on the slide the cells and columns that the saved file holds, and you can type in them.
- 412d750: A drag after a double-click or triple-click extends the selection by whole words or paragraphs, and Home and End go to the edges of the laid-out line.
- 412d750: The toolbar font family field and font size box now rest as bordered surface boxes, take the hover color on hover instead of the pressed-toggle color, show the focus ring, and look dimmed when disabled.
- 412d750: The packages build with tsup 9 and esbuild 0.28, with no change to the public API.
- 412d750: The Vue adapter now has every part of the React adapter under the same names, including the menu bar, context menus, ribbon, status bar, slide rail, slide sorter, notes pane, side panel, find bar, slide show, form dialogs, `Icon`, `MenuRow`, `MenuSubmenu`, and `useNotesPane`, and its parts take `className` and `style` as the React parts do.
- 412d750: A plain `class` on the Vue `PptxEditorToolbar.Slot` now goes on its control, as `className` on the React `Toolbar.Slot` does, and a Vue named part with both `class` and `control-class` now adds both names instead of only `control-class`. Both adapters print a development warning when a slot's own content replaces the control, so its class or icon has nothing to apply to, and when a slot has an attribute that never reaches its control, such as `style`, `id`, or `data-*`.
- 412d750: Text baselines round to whole points from the top of the text body, so each line sits on its measured baseline.
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [457a754]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
- Updated dependencies [412d750]
  - @pptx-editor.dev/i18n@0.1.0
