# presentation-rendering Specification

## Purpose

Created by archiving `pptx-editor-foundation`, `default-font-coverage`, `effects-fidelity`, `fill-and-line-fidelity` on 29 October 2026.

## Requirements

### Requirement: Bounded, lossless open and save

The engine SHALL read a `.pptx` through bounded zip and XML readers and SHALL save it without losing any content the model carries.

#### Scenario: Round trip

- **WHEN** a deck is opened and saved without edits
- **THEN** the reopened package has the same canonical fingerprint, and every binary part is byte-identical

#### Scenario: Hostile package

- **WHEN** a package contains a DTD, a traversal path, or exceeds a size or ratio cap
- **THEN** the open is refused with a typed reason and nothing is rendered

### Requirement: Placeholder and style inheritance

The cascade SHALL resolve placeholders, color maps, style references, theme fonts, and list styles by the PresentationML inheritance chain: master, layout, then slide.

#### Scenario: Placeholder text style

- **WHEN** a slide title placeholder has no run properties
- **THEN** its size, font, and color come from the layout and master placeholders and the master title style

### Requirement: Spec-driven geometry

Preset shapes SHALL be drawn from the ECMA-376 guide formulas, and custom geometry SHALL use the same evaluator.

#### Scenario: Adjusted rounded rectangle

- **WHEN** a `roundRect` has `adj` set
- **THEN** the corner radius follows the preset's guide formulas

### Requirement: Embedded fonts

Embedded fonts SHALL be decoded in memory for the open document. Editing sessions SHALL use only embedded faces with installable or editable embedding permission for measurement and paint. They SHALL refuse restricted, preview-and-print-only, and bitmap-only faces without changing the original package parts.

#### Scenario: MTX-compressed EOT

- **WHEN** a deck embeds MicroType Express compressed fonts with installable or editable embedding permission
- **THEN** text measures and paints with the decoded faces, and no font bytes are written to disk

#### Scenario: Preview-and-print-only face

- **WHEN** a deck embeds a face with preview-and-print-only permission
- **THEN** the session reports the refused face and uses an available host face or substitute
- **AND** editing, save, and reopen preserve the original embedded font bytes and relationship
- **AND** viewer mode uses the same admission rule, so changing modes cannot enable the refused face

### Requirement: Host-provided fonts

The engine SHALL ask a host font provider for every family the deck names that no host or embedded face satisfies, and SHALL use the returned faces for measurement and paint before any substitute.

#### Scenario: Licensed face supplied

- **WHEN** a deck uses Aptos and the host provider returns Aptos faces
- **THEN** text measures and paints with Aptos and Aptos is not reported as substituted

### Requirement: Fonts added after open

The editor SHALL accept extra faces after a deck is open, re-measure and repaint, and keep the document and its undo history unchanged.

#### Scenario: Local fonts granted

- **WHEN** the user grants local font access and the substituted families are added
- **THEN** the slides re-layout with those faces and undo still restores earlier edits

### Requirement: Substitution is visible

The editor SHALL report which named families were substituted, and the React adapter SHALL show a notice listing them.

#### Scenario: Missing family

- **WHEN** a deck names a family that no source provides
- **THEN** the notice lists that family and the substitute is used

### Requirement: Upright East Asian vertical text

In `eaVert` text bodies, East Asian characters SHALL be drawn upright while the line runs top to bottom.

#### Scenario: Japanese title in eaVert

- **WHEN** a text body with `vert="eaVert"` contains Japanese text
- **THEN** each ideograph is drawn upright, stacked top to bottom

### Requirement: Text overflow

The renderer SHALL apply `a:bodyPr@vertOverflow` (`ST_TextVertOverflowType`, ECMA-376 Part 1, 20.1.10.84) and `@horzOverflow` (`ST_TextHorzOverflowType`, 20.1.10.69), with placeholder inheritance, and `a:tcPr@horzOverflow` of a table cell, as reference PDFs show. When the body's own `a:bodyPr` sets `clip` or `ellipsis`, only the first lines whose height fits the text area SHALL paint, whole, as a block placed by `anchor` (in a body with columns or mirrored text, the lines inside the text area SHALL paint in place); `ellipsis` SHALL end the last of them with U+2026 after its last character. A value inherited from a layout or master placeholder SHALL keep the anchor of all lines and cut the text at the frame edge, with no ellipsis. `horzOverflow="clip"` SHALL cut the text at the frame's left and right edges. Autofit shrink SHALL apply first. The SVG paint and the PDF export SHALL draw the same lines and the same clip. The shape whose text is selected (an edit, or a find match or a link click also in viewing mode) SHALL paint all its lines. Text that does not show SHALL take no press and follow no link.

#### Scenario: Own clip

- **WHEN** a middle-anchored shape with its own `vertOverflow="clip"` has more lines than its text area holds
- **THEN** the first lines that fit paint whole, centered as a block, and the other lines do not paint

#### Scenario: Own ellipsis

- **WHEN** a bottom-anchored shape with its own `vertOverflow="ellipsis"` has more lines than its text area holds
- **THEN** the first lines that fit paint at the bottom of the text area, and the last of them ends with an ellipsis

#### Scenario: Inherited clip

- **WHEN** a slide placeholder inherits `vertOverflow="ellipsis"` from its layout placeholder
- **THEN** its lines keep their anchor, the text is cut at the frame edge, and no ellipsis paints

#### Scenario: Editing hidden text

- **WHEN** the caret is in a shape with `vertOverflow="ellipsis"`
- **THEN** every line of the shape paints until the edit ends

### Requirement: Text anchoring

Layout SHALL center the smallest box that holds the text when `a:bodyPr@anchorCtr` or `a:tcPr@anchorCtr` is set, and SHALL place text with `just` or `dist` anchoring as bottom anchoring, as reference PDFs do (ECMA-376 Part 1, 21.1.2.1.1, 21.1.3.17, 20.1.10.60). The caret, selection, and hit-testing SHALL use the same line positions as paint.

#### Scenario: Centered bounds box

- **WHEN** a text body with `anchorCtr="1"` holds lines of one alignment, narrower than the box
- **THEN** every line moves by the same amount, so that the box around the drawn text, bullets included, is centered in the box

#### Scenario: Lines at both insets

- **WHEN** a text body with `anchorCtr="1"` holds a line at each inset, such as a left-aligned and a right-aligned line, or a justified line
- **THEN** no line moves

#### Scenario: Columns

- **WHEN** a text body with `anchorCtr="1"` has more than one column
- **THEN** its lines stay where they are without `anchorCtr`

#### Scenario: Justified and distributed anchoring

- **WHEN** a text body or table cell, horizontal or vertical, has `anchor="just"` or `anchor="dist"`
- **THEN** its lines are where `anchor="b"` puts them

### Requirement: Outer shadows

The renderer SHALL draw `a:outerShdw` as the shape's content scaled by `sx`/`sy` and skewed by `kx`/`ky` about the `algn` point, offset by `dist` at `dir`, blurred by `blurRad`, in the shape's frame when `rotWithShape` is true and in the slide's frame otherwise.

#### Scenario: Perspective shadow

- **WHEN** a shape has `<a:outerShdw sy="23000" kx="800400" algn="br" …/>`
- **THEN** the shadow is 23 % of the shape's height, anchored at its bottom-right corner, and leans by 13.34°

#### Scenario: Text box shadow

- **WHEN** a shape without fill has text and an outer shadow
- **THEN** the text casts the shadow

### Requirement: Reflection

The renderer SHALL draw `a:reflection` as a transformed copy of the shape's content that fades from `stA` at `stPos` to `endA` at `endPos` along `fadeDir`.

#### Scenario: Tight reflection

- **WHEN** a shape has `<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`
- **THEN** a mirrored copy appears directly below the shape, at half opacity at its top, fading out at 55 % of its height

### Requirement: Fills

The renderer SHALL draw rectangular path gradients as concentric rectangles, preset patterns as bitmaps in their two colors, gradient text across the text's bounds, and tiled pictures at the image's natural size. It SHALL draw a shape's gradient or picture fill with `rotWithShape="0"` square to the slide and unmirrored, over the bounding box of the shape's geometry on the slide, when the shape or one of its groups is rotated or flipped.

#### Scenario: Rectangular gradient

- **WHEN** a shape has `<a:path path="rect"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>`
- **THEN** the first stop is at the center, the last stop is on the box edge, and the level lines are rectangles

#### Scenario: Fill that does not rotate with its shape

- **WHEN** a rectangle with `rot="1800000"` has `<a:gradFill rotWithShape="0">` with `<a:lin ang="0"/>`
- **THEN** the colors change from left to right on the slide, from the leftmost corner of the rectangle to its rightmost corner

#### Scenario: Tiled picture

- **WHEN** a 128×96-pixel image without a resolution is tiled with `sx="50000" sy="50000"`
- **THEN** each tile is 64×48 pt, because an image without a resolution reads at 72 DPI

### Requirement: Compound lines

The renderer SHALL draw `dbl`, `thickThin`, `thinThick`, and `tri` lines as separate bands across the line width.

#### Scenario: Double line

- **WHEN** a rectangle has `<a:ln w="38100" cmpd="dbl">`
- **THEN** two lines of 1/3 of the width draw with a gap of 1/3 of the width between them

### Requirement: Inset lines

The editor and the PDF export SHALL draw a line with `algn="in"` (ECMA-376 Part 1, 20.1.2.2.24 ln; 20.1.10.39 ST_PenAlignment) inside a closed path, from the same plan (`layout/line-strokes.ts`, `insetStroke`). On a path that is not closed, the line SHALL draw at its width, half a width to the right of the path's direction, with the line ends of a line twice as wide. A dashed inset line SHALL draw at its own width on the path moved half a width inward. A picture's border SHALL draw outside the picture for every `algn`.

#### Scenario: Inset rectangle outline

- **WHEN** a rectangle has `<a:ln w="228600" algn="in">`
- **THEN** the 18 pt line lies inside the rectangle, its outer edge on the rectangle's edge

#### Scenario: Inset line on an open path

- **WHEN** an arc has `<a:ln w="152400" algn="in">`
- **THEN** the 12 pt line lies 6 pt to the right of the arc's direction, and a line end on it has the size of a line end of a 24 pt line

### Requirement: Line ends and dashes

The editor and the PDF export SHALL draw dashes and line ends from the same geometry (`layout/line-strokes.ts`), as the `line-ends-dashes` reference PDF shows them. A line end SHALL scale with the line width, but never with less than 2 pt.

#### Scenario: Triangle on a thin line

- **WHEN** an open path has `<a:ln w="9525"><a:tailEnd type="triangle" w="sm" len="lg"/></a:ln>`
- **THEN** the triangle is 10 pt long and 4 pt wide with its tip on the end point, and the line stops 9 pt before the end point

#### Scenario: Square caps on a preset dash

- **WHEN** a line has `cap="sq"` and `<a:prstDash val="dot"/>`
- **THEN** each dot is one line width long, and only the ends of the line get a square cap

### Requirement: Equations

The layout SHALL draw an equation (`a14:m`) whose constructs it reads, within its depth and size limits, with the rules of TeX, in the editor canvas and in the PDF export from one layout. It SHALL draw the fallback of the text box for any other equation.

#### Scenario: A supported equation

- **WHEN** a slide holds a fraction in `mc:AlternateContent` with a fallback picture
- **THEN** the numerator, the rule, and the denominator draw, and the fallback picture does not

#### Scenario: An unsupported construct

- **WHEN** an equation holds a construct that the layout does not read
- **THEN** the `mc:Fallback` branch draws

### Requirement: Contextual RTL PDF text

PDF export SHALL use the layout engine's contextual RTL glyphs and mark offsets. Text effects SHALL use the same glyphs. The text layer SHALL retain searchable words and spaces without duplicating combining marks.

#### Scenario: Arabic fallback

- **WHEN** Arabic text names an unavailable font and the host enables Google Fonts
- **THEN** an available Amiri face supplies its glyphs without changing the saved presentation
- **AND** PDF letters join and extracted words retain their spaces

### Requirement: Explicit network fonts

PDF export SHALL accept configurations, configuration promises, and marked resolvers through `fonts`, with earlier origins taking priority. It SHALL make Google Fonts requests only through an explicitly supplied resolver. It SHALL await deferred fonts, enforce cancellation and font admission limits, and reject resolver or admission failures. Direct configured faces SHALL precede embedded faces; configured substitutions SHALL follow embedded faces.

#### Scenario: Offline default

- **WHEN** an export supplies no network font resolver
- **THEN** font resolution makes no Google Fonts requests

#### Scenario: Invalid network bytes

- **WHEN** a returned face fails its pinned hash or structural check
- **THEN** the exporter does not shape or embed those bytes
