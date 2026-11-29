// The frame of a fill that does not turn with its shape (`rotWithShape="0"`). ECMA-376 Part 1,
// 20.1.8.33 gradFill (CT_GradientFillProperties): `rotWithShape` "specifies if a fill rotates
// along with a shape when the shape is rotated". 19.3.1.4 blipFill (CT_BlipFillProperties, also
// the type of 20.1.8.14 blipFill): "when the shape ... is transformed with a rotation then the
// fill is transformed with the same rotation". The attribute names rotation only, so a fill that
// does not turn draws square to the slide, over the shape's bounding box on the slide, and still
// mirrors with the shape's own flips (`a:xfrm/@flipH`, `@flipV`), not with a group's flips. The
// SVG paint and the PDF export draw the fill in this frame and map it into the box with `toBox`;
// both read this copy.

import type { ResolvedFill } from '../cascade/index.ts';
import { apply, invert, multiply, type Matrix } from '../layout/index.ts';

/**
 * A fill's own frame: a `w` × `h` box at its origin that `toBox` maps into the shape's local box.
 * @internal
 */
export interface FillFrame {
  /** The frame's width, EMU: the width of the box's bounding box on the slide. */
  readonly w: number;
  /** The frame's height, EMU: the height of the box's bounding box on the slide. */
  readonly h: number;
  /** Fill frame → the shape's local box. */
  readonly toBox: Matrix;
}

/**
 * Where a shape's box is: `matrix` maps the box to the slide, with the turns and flips of the
 * shape and its groups; `flipH` and `flipV` are the shape's own flips (`a:xfrm`).
 * @internal
 */
export interface FillBox {
  /** Box → slide (EMU), with the turns and flips of the shape and its groups. */
  readonly matrix: Matrix;
  /** The shape's own horizontal flip (`a:xfrm/@flipH`). */
  readonly flipH: boolean;
  /** The shape's own vertical flip (`a:xfrm/@flipV`). */
  readonly flipV: boolean;
}

/** Below this, a matrix entry counts as zero: the box is not turned. */
const EPS = 1e-9;

/** Whether a fill can keep square to the slide: a gradient or a picture with `rotWithShape="0"`. */
export function keepsUnturned(fill: ResolvedFill | undefined): boolean {
  return (
    !!fill &&
    (fill.type === 'linear' || fill.type === 'path' || fill.type === 'picture') &&
    !fill.rotWithShape
  );
}

/** A mirror of a `w` × `h` box about its center. */
const mirror = (flipH: boolean, flipV: boolean, w: number, h: number): Matrix => [
  flipH ? -1 : 1,
  0,
  0,
  flipV ? -1 : 1,
  flipH ? w : 0,
  flipV ? h : 0,
];

/**
 * The frame that a fill with `rotWithShape="0"` draws in, for a `w` × `h` box at `box`. Every
 * rotation counts, the shape's own and its groups' (the box matrix holds both). The frame is the
 * box's bounding box on the slide, square to it, mirrored by the shape's own flips. Undefined
 * when the fill turns with the shape, or when no rotation is left after the shape's own flips:
 * a scale and a group's flip alone keep the box's own frame. A half turn reverses both axes.
 * @internal
 */
export function unturnedFillFrame(
  fill: ResolvedFill | undefined,
  box: FillBox,
  w: number,
  h: number
): FillFrame | undefined {
  if (!keepsUnturned(fill) || !(w > 0) || !(h > 0)) return undefined;
  const m = box.matrix;
  // The box's matrix without its own flips. With no turn left, it is a scale and at most one
  // flip of a group; both axes reversed is a half turn.
  const [a, b, c, d] = multiply(m, mirror(box.flipH, box.flipV, w, h));
  if (Math.abs(b) < EPS && Math.abs(c) < EPS && (a > 0 || d > 0)) return undefined;
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < EPS) return undefined;
  const corners = [apply(m, 0, 0), apply(m, w, 0), apply(m, 0, h), apply(m, w, h)];
  const xs = corners.map((p) => p.x);
  const ys = corners.map((p) => p.y);
  const x0 = Math.min(...xs);
  const y0 = Math.min(...ys);
  const fw = Math.max(...xs) - x0;
  const fh = Math.max(...ys) - y0;
  if (!(fw > 0) || !(fh > 0)) return undefined;
  const toSlide = multiply([1, 0, 0, 1, x0, y0], mirror(box.flipH, box.flipV, fw, fh));
  return { w: fw, h: fh, toBox: multiply(invert(m), toSlide) };
}
