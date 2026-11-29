// The work area around the slide on the editing surface. A shape may lie partly or wholly
// outside the slide (ECMA-376 Part 1, 19.2.1.39 `sldSz`, `CT_SlideSize`; its position is a
// signed `ST_Coordinate`, 20.1.10.16, in `off`, 20.1.7.4 `CT_Point2D`). The work area widens by
// how far the slide's shapes reach, so their outside parts and their handles scroll into view.
// The slide keeps its size and its place on screen. Editing chrome only: thumbnails, the slide
// show, and export clip to the slide.

import { apply, type Matrix } from '../layout/matrix.ts';
import type { LayoutItem, SlideLayout } from '../layout/index.ts';
import { textFrameMatrix } from './surface-geometry.ts';
import { scrollBars, surfacePadding } from './surface-view.ts';

/** How far the shapes of a slide reach past each of its edges, in slide EMU (0 or more). */
export interface SlideReach {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/** The smallest box in the text frame that holds the text's lines, or null for none. */
function textBox(
  item: LayoutItem
): { m: Matrix; x0: number; y0: number; x1: number; y1: number } | null {
  if (item.kind !== 'shape' || !item.text?.lines.length) return null;
  const m = textFrameMatrix(item);
  if (!m) return null;
  let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
  for (const line of item.text.lines) {
    for (const x of line.caretX) {
      x0 = Math.min(x0, x);
      x1 = Math.max(x1, x);
    }
    y0 = Math.min(y0, line.top);
    y1 = Math.max(y1, line.top + line.height);
  }
  return x0 <= x1 && y0 <= y1 ? { m, x0, y0, x1, y1 } : null;
}

/**
 * How far the shapes of `layout` reach past the slide box. Each item's box goes through its
 * matrix, so a rotation or a flip counts. A group's members count on their own: a member may
 * lie outside the group's box. Text that runs out of its shape, and table rows that run past
 * their frame, count too (the surface paints both). Layout and master
 * shapes do not count: the slide cannot select them. @internal
 */
export function slideReach(layout: SlideLayout): SlideReach {
  const { width, height } = layout.slide;
  let [x0, y0, x1, y1] = [0, 0, width, height];
  const corners = (m: Matrix, ax: number, ay: number, bx: number, by: number): void => {
    for (const [x, y] of [
      [ax, ay],
      [bx, ay],
      [ax, by],
      [bx, by],
    ] as const) {
      const p = apply(m, x, y);
      // A hostile matrix (NaN, Infinity) gives no reach: the work area stays finite.
      if (!Number.isFinite(p.x) || !Number.isFinite(p.y)) continue;
      x0 = Math.min(x0, p.x);
      y0 = Math.min(y0, p.y);
      x1 = Math.max(x1, p.x);
      y1 = Math.max(y1, p.y);
    }
  };
  const add = (item: LayoutItem): void => {
    const { cx, cy } = item.element.xfrm;
    corners(item.matrix, 0, 0, cx, cy);
    const text = textBox(item);
    if (text) corners(text.m, text.x0, text.y0, text.x1, text.y1);
    // A table grows past its frame's height when its rows need more room.
    if (item.kind === 'frame' && item.table)
      corners(item.matrix, 0, 0, item.table.width, item.table.height);
    if (item.kind === 'group') for (const child of item.children) add(child);
  };
  for (const item of layout.items) if (item.element.layer === 'slide') add(item);
  return {
    left: Math.max(0, -x0),
    top: Math.max(0, -y0),
    right: Math.max(0, x1 - width),
    bottom: Math.max(0, y1 - height),
  };
}

/** The room past a reaching shape for its handles: the rotation handle stands 22px out. */
const HANDLE_ROOM = 32;

/**
 * A reach under this many CSS pixels takes no room: a picture that bleeds a hair past the edge
 * keeps the fitted view free of scroll bars, and its handles show as an edge shape's do.
 */
const SMALL_REACH = 8;

/**
 * The extra room (CSS pixels, per side) that the work area takes on each axis so the parts of
 * shapes outside the slide, and their handles, scroll into view. `scale` is CSS pixels per EMU,
 * and `padding` is the room each side already has (`--doc-slide-padding`, both sides summed).
 * A reach under `SMALL_REACH` pixels adds none. Both sides of an axis take the larger reach: a
 * slide that fits the view stays centered. The room reaches at most the slide's larger side
 * past the edge: the surface paints text that far at least (`surfaceView`), so no part in reach
 * shows blank. @internal
 */
export function reachRoom(
  reach: SlideReach,
  slide: { readonly width: number; readonly height: number },
  scale: number,
  padding: { readonly x: number; readonly y: number }
): { x: number; y: number } {
  const most = Math.max(slide.width, slide.height);
  const side = (a: number, b: number, pad: number): number => {
    const far = Math.min(Math.max(a, b, 0), most) * scale;
    return far >= SMALL_REACH ? Math.max(0, Math.ceil(far + HANDLE_ROOM - pad)) : 0;
  };
  return {
    x: side(reach.left, reach.right, padding.x / 2),
    y: side(reach.top, reach.bottom, padding.y / 2),
  };
}

/** A zoom's anchor: a client point, and the fraction of the slide box under it. */
export interface ZoomAnchor {
  readonly client: { readonly x: number; readonly y: number };
  readonly fx: number;
  readonly fy: number;
}

/**
 * The work area: the room for shapes past the slide (`reachRoom`), written to the surface as a
 * clear border (`--pptx-reach-x`, `--pptx-reach-y`), and the scroll that keeps the slide in
 * place. The fit zoom leaves the room and the scroll bars out, so the slide keeps its size.
 *
 * A scroll bar that the room adds on one axis takes space on the other. The padding on that
 * other axis gives way by the bar's size (`--pptx-gap-x`, `--pptx-gap-y`), at most all of it, so
 * the fitted slide does not scroll there. @internal
 */
export class WorkArea {
  /** The layout last measured, and how far its shapes reach. */
  #measured: { layout: SlideLayout; reach: SlideReach } | null = null;
  /**
   * The surface padding. A style read lays out the page, so it is read only for a slide whose
   * shapes reach out, and again after the fit changes (`refit`).
   */
  #padding: { x: number; y: number } | null = null;
  /** The room last written, in CSS pixels per side. */
  #room = { x: 0, y: 0 };
  /** The zoom last placed, for the zoom anchor. */
  #zoom: number | null = null;
  readonly #host: HTMLElement;
  readonly #stage: HTMLElement;
  readonly #root: HTMLElement;

  constructor(host: HTMLElement, stage: HTMLElement, root: HTMLElement) {
    this.#host = host;
    this.#stage = stage;
    this.#root = root;
  }

  /**
   * The anchor of a change to `zoom`: the client point `pointer` (else the view center) and the
   * fraction of the slide under it. Null when the zoom is the same or the slide has no box.
   */
  anchor(zoom: number, pointer: { x: number; y: number } | null): ZoomAnchor | null {
    const last = this.#zoom;
    this.#zoom = zoom;
    if (last === null || Math.abs(last - zoom) <= 1e-6) return null;
    const host = this.#host.getBoundingClientRect();
    const client = pointer ?? { x: host.left + host.width / 2, y: host.top + host.height / 2 };
    const st = this.#stage.getBoundingClientRect();
    if (!(st.width > 0 && st.height > 0)) return null;
    return { client, fx: (client.x - st.left) / st.width, fy: (client.y - st.top) / st.height };
  }

  /** The padding or the scroll bars may have changed: read them again. */
  refit(): void {
    this.#padding = null;
    this.#settle();
  }

  /**
   * Size the room for `layout` at `scale` CSS pixels per EMU, and scroll the view. After a zoom,
   * `anchor` keeps its point of the slide under its client point. Otherwise the view scrolls by
   * the change, so the slide stays where it was on screen. Measured once per layout.
   */
  place(layout: SlideLayout, scale: number, anchor: ZoomAnchor | null): void {
    if (this.#measured?.layout !== layout) this.#measured = { layout, reach: slideReach(layout) };
    const { reach } = this.#measured;
    const out = reach.left > 0 || reach.top > 0 || reach.right > 0 || reach.bottom > 0;
    this.#room = out
      ? reachRoom(reach, layout.slide, scale, (this.#padding ??= surfacePadding(this.#root)))
      : { x: 0, y: 0 };
    const changed = this.#write(
      { '--pptx-reach-x': this.#room.x, '--pptx-reach-y': this.#room.y },
      anchor
    );
    if (changed) this.#settle();
  }

  /** Let the padding give way to the scroll bars that the room adds (see the class). */
  #settle(): void {
    const room = this.#room;
    const bars = room.x > 0 || room.y > 0 ? scrollBars(this.#host) : { x: 0, y: 0 };
    const pad = room.x > 0 || room.y > 0 ? (this.#padding ??= surfacePadding(this.#root)) : null;
    // The horizontal bar comes with room on x and takes height; the vertical bar, the reverse.
    const gapY = pad && room.x > 0 ? Math.min(bars.y / 2, pad.y / 2) : 0;
    const gapX = pad && room.y > 0 ? Math.min(bars.x / 2, pad.x / 2) : 0;
    const gap = gapX > 0 || gapY > 0;
    if (gap !== this.#root.hasAttribute('data-bar-gap'))
      this.#root.toggleAttribute('data-bar-gap', gap);
    this.#write({ '--pptx-gap-x': gapX, '--pptx-gap-y': gapY }, null);
  }

  /**
   * Write `px` values to the surface's custom properties and scroll the view (see `place`).
   * True when a value changed. At a scroll limit the view cannot follow all of the change, and
   * the slide moves by the rest: for example, zoomed in at the far left when an undo takes the
   * room away.
   */
  #write(values: Record<string, number>, anchor: ZoomAnchor | null): boolean {
    const style = this.#root.style;
    const next = Object.entries(values).filter(([k, v]) => style.getPropertyValue(k) !== `${v}px`);
    const before = !anchor && next.length ? this.#stage.getBoundingClientRect() : null;
    for (const [k, v] of next) style.setProperty(k, `${v}px`);
    if (anchor) {
      const st = this.#stage.getBoundingClientRect();
      this.#host.scrollLeft += st.left + anchor.fx * st.width - anchor.client.x;
      this.#host.scrollTop += st.top + anchor.fy * st.height - anchor.client.y;
    } else if (before && before.width > 0) {
      const after = this.#stage.getBoundingClientRect();
      this.#host.scrollLeft += after.left - before.left;
      this.#host.scrollTop += after.top - before.top;
    }
    return next.length > 0;
  }
}
