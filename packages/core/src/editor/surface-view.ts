// The view of the slide surface: the veil that dims what lies outside the slide, and the scroll
// that keeps the caret in view. Editing chrome only: thumbnails, the slide show, and export
// paint the slide alone, clipped to its box.

import { SVG_NS } from '../output/index.ts';
import { apply } from '../layout/matrix.ts';
import type { LayoutItem, SlideLayout } from '../layout/index.ts';

/** How far the veil reaches past the slide, in slide sizes: farther than any zoom shows. */
const REACH = 50;

/**
 * The veil over the area outside the slide (`.pptx-surface__outside`): the parts of shapes
 * dragged partly off the slide stay visible there, dimmed, as slide editors show them. The
 * slide box itself is a hole in the veil. Slide EMU. @internal
 */
export function outsideVeil(doc: Document, width: number, height: number): Element {
  const path = doc.createElementNS(SVG_NS, 'path');
  const rx = width * REACH;
  const ry = height * REACH;
  path.setAttribute('class', 'pptx-surface__outside');
  path.setAttribute('fill-rule', 'evenodd');
  path.setAttribute(
    'd',
    `M${-rx} ${-ry}H${width + rx}V${height + ry}H${-rx}Z` + `M0 0V${height}H${width}V0Z`
  );
  return path;
}

/** How far the shapes of a slide reach past each of its edges, in slide EMU (0 or more). */
export interface SlideReach {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/**
 * How far the shapes of `layout` reach past the slide box. A shape may lie partly or wholly
 * outside the slide (ECMA-376 Part 1, 19.2.1.39 `sldSz`, `CT_SlideSize`; its position is a
 * signed `ST_Coordinate`, 20.1.10.16, in `off`, 20.1.7.4 `CT_Point2D`). Each top-level item's
 * box goes through its matrix, so a rotation or a flip counts; a group's box holds its members.
 * Layout and master shapes do not count. @internal
 */
export function slideReach(layout: SlideLayout): SlideReach {
  const { width, height } = layout.slide;
  let [x0, y0, x1, y1] = [0, 0, width, height];
  const add = (item: LayoutItem): void => {
    const { cx, cy } = item.element.xfrm;
    for (const [x, y] of [
      [0, 0],
      [cx, 0],
      [0, cy],
      [cx, cy],
    ] as const) {
      const p = apply(item.matrix, x, y);
      // A hostile matrix (NaN, Infinity) gives no reach: the work area stays finite.
      if (!Number.isFinite(p.x) || !Number.isFinite(p.y)) continue;
      x0 = Math.min(x0, p.x);
      y0 = Math.min(y0, p.y);
      x1 = Math.max(x1, p.x);
      y1 = Math.max(y1, p.y);
    }
  };
  // Only the slide's own shapes: layout and master shapes cannot be selected on the slide.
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
 * A reach under `SMALL_REACH` pixels adds none. Both sides of an axis take the larger reach: a slide
 * that fits the view stays centered. The slide keeps its size, because the fit zoom leaves this
 * room out (`surfacePadding`). The room reaches at most the slide's larger side past the edge:
 * the surface paints text that far at least (`surfaceView`), so no part in reach shows blank.
 * @internal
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

/**
 * The work area around the slide: it widens by how far the shapes reach past the slide, so
 * their outside parts and their handles scroll into view (`reachRoom`). The room goes to the
 * surface as `--pptx-reach-x` and `--pptx-reach-y`. @internal
 */
export class WorkArea {
  /** The layout last measured, and how far its shapes reach. */
  #measured: { layout: SlideLayout; reach: SlideReach } | null = null;
  /**
   * The surface padding. A style read lays out the page, so it is read only
   * for a slide whose shapes reach out, and again after the fit changes (`refit`).
   */
  #padding: { x: number; y: number } | null = null;
  readonly #host: HTMLElement;
  readonly #stage: HTMLElement;
  readonly #root: HTMLElement;

  constructor(host: HTMLElement, stage: HTMLElement, root: HTMLElement) {
    this.#host = host;
    this.#stage = stage;
    this.#root = root;
  }

  /** The padding may have changed: read it again on the next `place`. */
  refit(): void {
    this.#padding = null;
  }

  /**
   * Size the room for `layout` at `scale` CSS pixels per EMU, and scroll the view. After a zoom,
   * `anchor` names a client point and the fraction of the slide that was under it, and the view
   * keeps that point of the slide there. Otherwise the view scrolls by the change in room, so
   * the slide stays where it was on screen. Measured once per layout.
   */
  place(layout: SlideLayout, scale: number, anchor: ZoomAnchor | null): void {
    if (this.#measured?.layout !== layout) this.#measured = { layout, reach: slideReach(layout) };
    const { reach } = this.#measured;
    const out = reach.left > 0 || reach.top > 0 || reach.right > 0 || reach.bottom > 0;
    const room = out
      ? reachRoom(reach, layout.slide, scale, (this.#padding ??= surfacePadding(this.#root)))
      : { x: 0, y: 0 };
    const style = this.#root.style;
    const x = `${room.x}px`;
    const y = `${room.y}px`;
    const same =
      style.getPropertyValue('--pptx-reach-x') === x &&
      style.getPropertyValue('--pptx-reach-y') === y;
    const before = !anchor && !same ? this.#stage.getBoundingClientRect() : null;
    if (!same) {
      style.setProperty('--pptx-reach-x', x);
      style.setProperty('--pptx-reach-y', y);
    }
    if (anchor) {
      const st = this.#stage.getBoundingClientRect();
      this.#host.scrollLeft += st.left + anchor.fx * st.width - anchor.client.x;
      this.#host.scrollTop += st.top + anchor.fy * st.height - anchor.client.y;
    } else if (before && before.width > 0) {
      // At a scroll limit the view cannot follow all of the change, and the slide moves by
      // the rest: for example, zoomed in at the far left when an undo takes the room away.
      const after = this.#stage.getBoundingClientRect();
      this.#host.scrollLeft += after.left - before.left;
      this.#host.scrollTop += after.top - before.top;
    }
  }
}

/** A zoom's anchor: a client point, and the fraction of the slide box under it. */
export interface ZoomAnchor {
  readonly client: { readonly x: number; readonly y: number };
  readonly fx: number;
  readonly fy: number;
}

/** A box in client pixels. */
export interface ClientBox {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/**
 * Scroll `scroller` the least distance that brings `box` inside its visible area, `margin`
 * pixels in from each edge. Nothing scrolls while the box is in view. @internal
 */
export function scrollBoxIntoView(scroller: HTMLElement, box: ClientBox, margin: number): void {
  const view = scroller.getBoundingClientRect();
  // The margin shrinks in a view too small to keep it on both sides.
  const mx = Math.max(0, Math.min(margin, (view.width - (box.right - box.left)) / 2));
  const my = Math.max(0, Math.min(margin, (view.height - (box.bottom - box.top)) / 2));
  if (box.left < view.left + mx) scroller.scrollLeft -= view.left + mx - box.left;
  else if (box.right > view.right - mx) scroller.scrollLeft += box.right - (view.right - mx);
  if (box.top < view.top + my) scroller.scrollTop -= view.top + my - box.top;
  else if (box.bottom > view.bottom - my) scroller.scrollTop += box.bottom - (view.bottom - my);
}

/**
 * The surface padding in CSS pixels, including the no-stylesheet default. The room for shapes
 * outside the slide is a border (`WorkArea`), so the fit zoom leaves it out.
 */
export function surfacePadding(root: HTMLElement): { x: number; y: number } {
  const own = root.ownerDocument.defaultView?.getComputedStyle(root);
  const side = (value: string | undefined): number => {
    const px = parseFloat(value ?? '');
    return Number.isFinite(px) ? px : 24;
  };
  return {
    x: side(own?.paddingLeft) + side(own?.paddingRight),
    y: side(own?.paddingTop) + side(own?.paddingBottom),
  };
}

/**
 * The zoom that fits slide `size` (EMU) in `host`, inside the host's own padding (an open find
 * bar reserves its top) and the surface padding of `root` (`--doc-slide-padding`, 24px a side).
 * The host's scroll bars count as space: the room for shapes past the slide (`WorkArea`) can add
 * them, and the slide keeps its size. A bar can then cover up to its width of the padding.
 * @internal
 */
export function fitZoom(
  host: HTMLElement,
  root: HTMLElement,
  size: { readonly width: number; readonly height: number }
): number {
  const pad = host.ownerDocument.defaultView?.getComputedStyle(host);
  const sum = (a?: string, b?: string): number =>
    (parseFloat(a ?? '') || 0) + (parseFloat(b ?? '') || 0);
  const own = surfacePadding(root);
  // The host's size with its scroll bars: the room for shapes past the slide (`WorkArea`) can
  // add scroll bars that take layout space. A fit without them would shrink the slide, and could
  // take the room, and the bars, away again.
  const barX = Math.max(
    0,
    host.offsetWidth - host.clientWidth - sum(pad?.borderLeftWidth, pad?.borderRightWidth)
  );
  const barY = Math.max(
    0,
    host.offsetHeight - host.clientHeight - sum(pad?.borderTopWidth, pad?.borderBottomWidth)
  );
  const w = Math.max(
    100,
    host.clientWidth + barX - sum(pad?.paddingLeft, pad?.paddingRight) - own.x
  );
  const h = Math.max(
    100,
    host.clientHeight + barY - sum(pad?.paddingTop, pad?.paddingBottom) - own.y
  );
  return Math.max(0.1, Math.min(w / (size.width / 9_525), h / (size.height / 9_525)));
}

/** A caret line in slide EMU: the caret's two ends. */
interface CaretLine {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}

/**
 * Scrolls the caret (the focus end of a range) into view when it moves by a key: typing at a
 * high zoom, or an arrow key. A pointer press does not scroll: the caret is under it.
 */
export class CaretScroll {
  /** The caret the view last followed. */
  #key = '';
  /** The caret scroll that waits for the next frame. */
  #pending: { caret: CaretLine; scale: number } | null = null;
  readonly #host: HTMLElement;
  readonly #stage: HTMLElement;
  readonly #root: HTMLElement;

  constructor(host: HTMLElement, stage: HTMLElement, root: HTMLElement) {
    this.#host = host;
    this.#stage = stage;
    this.#root = root;
  }

  /** Follow the caret `key` at `caret`; `pressed` is true while a pointer press is down. */
  follow(key: string, caret: CaretLine, scale: number, pressed: boolean): void {
    if (key === this.#key) return;
    this.#key = key;
    if (pressed) return;
    // Read the stage position at the next frame, where the browser lays out the page anyway. A
    // read here would force a layout of the whole slide on every keystroke.
    const waiting = !!this.#pending;
    this.#pending = { caret, scale };
    if (waiting) return;
    const view = this.#host.ownerDocument.defaultView;
    const scroll = () => {
      const next = this.#pending;
      this.#pending = null;
      if (!next || !this.#root.isConnected) return;
      const c = next.caret;
      const st = this.#stage.getBoundingClientRect();
      const box = {
        left: st.left + Math.min(c.x1, c.x2) * next.scale,
        right: st.left + Math.max(c.x1, c.x2) * next.scale,
        top: st.top + Math.min(c.y1, c.y2) * next.scale,
        bottom: st.top + Math.max(c.y1, c.y2) * next.scale,
      };
      scrollBoxIntoView(this.#host, box, 32);
    };
    if (view?.requestAnimationFrame) view.requestAnimationFrame(scroll);
    else scroll();
  }
}
