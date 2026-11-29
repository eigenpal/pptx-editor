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

/**
 * The room past a reaching shape for its handles: the rotation handle stands 22px out, and an
 * overlay scroll bar (up to 15px) at the edge of the view must not cover it.
 */
const HANDLE_ROOM = 48;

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
 * shows blank. A `view` (the scroll box's client size, CSS pixels) that shows the reach and the
 * handles beside the centered slide already, as below the fit zoom, needs no room. @internal
 */
export function reachRoom(
  reach: SlideReach,
  slide: { readonly width: number; readonly height: number },
  scale: number,
  padding: { readonly x: number; readonly y: number },
  view?: { readonly x: number; readonly y: number }
): { x: number; y: number } {
  const most = Math.max(slide.width, slide.height);
  const side = (a: number, b: number, pad: number, size: number, shown?: number): number => {
    const far = Math.min(Math.max(a, b, 0), most) * scale;
    if (far < SMALL_REACH) return 0;
    if (shown !== undefined && far + HANDLE_ROOM <= (shown - size * scale) / 2) return 0;
    return Math.max(0, Math.ceil(far + HANDLE_ROOM - pad));
  };
  return {
    x: side(reach.left, reach.right, padding.x / 2, slide.width, view?.x),
    y: side(reach.top, reach.bottom, padding.y / 2, slide.height, view?.y),
  };
}

/** A zoom's anchor: a client point, and the fraction of the slide box under it. */
export interface ZoomAnchor {
  readonly client: { readonly x: number; readonly y: number };
  readonly fx: number;
  readonly fy: number;
}

/**
 * How `place` puts the view: keep a zoom's anchor point in place, center the slide, or (null)
 * keep the slide where it is on screen.
 */
export type ViewPlacement = ZoomAnchor | 'center' | null;

/**
 * The work area: the room for shapes past the slide (`reachRoom`), written to the surface as a
 * clear border (`--pptx-reach-x`, `--pptx-reach-y`), and the scroll that keeps the slide in
 * place. The fit zoom leaves the room and the scroll bars out, so the slide keeps its size.
 *
 * On one slide at one zoom, the room shrinks only as far as the scroll can follow: at a scroll
 * limit, the slide stays under the pointer through a drag, a crop, and an undo. A new slide, a
 * zoom change, and the fit set the room afresh. At the fit zoom, the slide centers again when it
 * opens, when the view resizes, and when the user asks for the fit.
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
  /** The slide part last placed: a new slide sets the room afresh. */
  #slide: string | null = null;
  /** The next `place` centers the slide (`center`). */
  #center = false;
  /** The layout and scale last placed: a resized view places them again (`refit`). */
  #last: { layout: SlideLayout; scale: number } | null = null;
  readonly #host: HTMLElement;
  readonly #stage: HTMLElement;
  readonly #root: HTMLElement;

  constructor(host: HTMLElement, stage: HTMLElement, root: HTMLElement) {
    this.#host = host;
    this.#stage = stage;
    this.#root = root;
  }

  /**
   * The placement for a change to `zoom`: at the fit zoom, the slide centers. Otherwise the
   * anchor is the client point `pointer` (else the view center) and the fraction of the slide
   * under it. Null when the zoom is the same or the slide has no box.
   */
  anchor(zoom: number, pointer: { x: number; y: number } | null, fitting: boolean): ViewPlacement {
    const last = this.#zoom;
    this.#zoom = zoom;
    if (last === null || Math.abs(last - zoom) <= 1e-6) return null;
    if (fitting) return 'center';
    const host = this.#host.getBoundingClientRect();
    const client = pointer ?? { x: host.left + host.width / 2, y: host.top + host.height / 2 };
    const st = this.#stage.getBoundingClientRect();
    if (!(st.width > 0 && st.height > 0)) return null;
    return { client, fx: (client.x - st.left) / st.width, fy: (client.y - st.top) / st.height };
  }

  /** Center the slide at the next `place` (the user asked for the fit). */
  center(): void {
    this.#center = true;
  }

  /**
   * The view, the padding, or the scroll bars may have changed: size the room again. At the fit
   * zoom, the slide centers in the resized view.
   */
  refit(fitting: boolean): void {
    this.#padding = null;
    const last = this.#last;
    if (last) this.place(last.layout, last.scale, fitting ? 'center' : null, fitting);
    else this.#settle();
  }

  /**
   * Size the room for `layout` at `scale` CSS pixels per EMU, and scroll the view by `placement`
   * (see `ViewPlacement`). `fitting` is true at the fit zoom: a new slide centers then. Measured
   * once per layout.
   */
  place(layout: SlideLayout, scale: number, placement: ViewPlacement, fitting: boolean): void {
    this.#last = { layout, scale };
    if (this.#measured?.layout !== layout) this.#measured = { layout, reach: slideReach(layout) };
    const { reach } = this.#measured;
    const fresh = this.#slide !== layout.slide.partName;
    this.#slide = layout.slide.partName;
    const out = reach.left > 0 || reach.top > 0 || reach.right > 0 || reach.bottom > 0;
    const h = this.#host;
    const view = { x: h.clientWidth, y: h.clientHeight };
    const target = out
      ? reachRoom(reach, layout.slide, scale, (this.#padding ??= surfacePadding(this.#root)), view)
      : { x: 0, y: 0 };
    const center = this.#center || placement === 'center' || (fresh && fitting);
    this.#center = false;
    const at: ViewPlacement = center ? 'center' : placement;
    this.#room = fresh || at ? target : this.#held(target);
    const changed = this.#write(
      { '--pptx-reach-x': this.#room.x, '--pptx-reach-y': this.#room.y },
      at
    );
    if (changed) this.#settle();
  }

  /**
   * The room `target`, but shrunk at most as far as the scroll can follow on each axis. A room
   * that shrinks by `d` per side takes `2d` off the scroll range and moves the slide `d` toward
   * the start, so the scroll must stand at least `d` from both of its ends.
   */
  #held(target: { x: number; y: number }): { x: number; y: number } {
    const h = this.#host;
    const axis = (now: number, want: number, pos: number, range: number): number => {
      if (want >= now) return want;
      const free = Math.max(0, Math.min(pos, range - pos));
      return Math.max(want, Math.ceil(now - free));
    };
    return {
      x: axis(this.#room.x, target.x, h.scrollLeft, h.scrollWidth - h.clientWidth),
      y: axis(this.#room.y, target.y, h.scrollTop, h.scrollHeight - h.clientHeight),
    };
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
   * Write `px` values to the surface's custom properties and scroll the view by `at` (see
   * `ViewPlacement`). True when a value changed. A room that grows always lets the slide stay
   * in place; `#held` keeps a shrinking room within what the scroll can follow.
   */
  #write(values: Record<string, number>, at: ViewPlacement): boolean {
    const style = this.#root.style;
    const next = Object.entries(values).filter(([k, v]) => style.getPropertyValue(k) !== `${v}px`);
    const before = !at && next.length ? this.#stage.getBoundingClientRect() : null;
    for (const [k, v] of next) style.setProperty(k, `${v}px`);
    const h = this.#host;
    if (at === 'center') {
      // The room and the padding are the same on both sides: the middle scroll centers the slide.
      h.scrollLeft = (h.scrollWidth - h.clientWidth) / 2;
      h.scrollTop = (h.scrollHeight - h.clientHeight) / 2;
    } else if (at) {
      const st = this.#stage.getBoundingClientRect();
      h.scrollLeft += st.left + at.fx * st.width - at.client.x;
      h.scrollTop += st.top + at.fy * st.height - at.client.y;
    } else if (before && before.width > 0) {
      const after = this.#stage.getBoundingClientRect();
      h.scrollLeft += after.left - before.left;
      h.scrollTop += after.top - before.top;
    }
    return next.length > 0;
  }
}
