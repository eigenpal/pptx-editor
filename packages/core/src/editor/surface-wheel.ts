// The wheel turns the slide when the canvas cannot scroll down or up: at the fit zoom, and at
// any zoom that shows the whole slide height, a vertical wheel or trackpad swipe goes to the
// next or the previous slide, as the slide rail's arrow keys do. A zoom that makes the canvas
// scroll gives the wheel back to the scroll.

/** The pixels one wheel line and one wheel page stand for (`WheelEvent.deltaMode` 1 and 2). */
const LINE_PX = 33;
const PAGE_PX = 100;

/** How far one gesture scrolls before the slide turns: half a mouse notch. */
const TURN_PX = 50;

/**
 * A pause between wheel events this long (ms) ends a gesture. A trackpad keeps sending events
 * through its inertia, so one swipe turns one slide however long it coasts.
 */
const GESTURE_GAP_MS = 250;

/**
 * Turn slides with the wheel on a canvas that has no vertical scroll. One gesture turns at most
 * one slide. @internal
 */
export class WheelPager {
  /** The vertical scroll of this gesture, in pixels: down is positive. */
  #sum = 0;
  /** The time of the last wheel event of this gesture. */
  #last = -Infinity;
  /** This gesture turned a slide already. */
  #turned = false;
  readonly #host: HTMLElement;
  readonly #turn: (step: 1 | -1) => void;

  constructor(host: HTMLElement, turn: (step: 1 | -1) => void) {
    this.#host = host;
    this.#turn = turn;
  }

  /**
   * Take a wheel event without Ctrl or Cmd. True when the pager takes it (the caller prevents
   * the default), false when it is the scroll's: a horizontal or Shift scroll, or a canvas that
   * scrolls vertically.
   */
  wheel(e: WheelEvent): boolean {
    if (e.shiftKey || Math.abs(e.deltaX) > Math.abs(e.deltaY)) return false;
    const h = this.#host;
    if (h.scrollHeight - h.clientHeight > 1) return false;
    if (e.timeStamp - this.#last > GESTURE_GAP_MS) {
      this.#sum = 0;
      this.#turned = false;
    }
    this.#last = e.timeStamp;
    if (this.#turned) return true;
    const px = e.deltaMode === 1 ? LINE_PX : e.deltaMode === 2 ? PAGE_PX : 1;
    this.#sum += e.deltaY * px;
    if (Math.abs(this.#sum) >= TURN_PX) {
      this.#turned = true;
      this.#turn(this.#sum > 0 ? 1 : -1);
    }
    return true;
  }
}
