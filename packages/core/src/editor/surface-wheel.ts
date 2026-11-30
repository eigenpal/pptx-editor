// The wheel turns the slide when the canvas cannot scroll down or up: at the fit zoom, and at
// any zoom that shows the whole slide height, a vertical wheel or trackpad swipe goes through
// the slides, as the slide rail's arrow keys do. A zoom that makes the canvas scroll gives the
// wheel back to the scroll.

/** The pixels one wheel line and one wheel page stand for (`WheelEvent.deltaMode` 1 and 2). */
const LINE_PX = 33;
const PAGE_PX = 100;

/** The scroll that turns one slide: one mouse notch (`deltaY` 100). */
const TURN_PX = 100;

/**
 * The shortest time (ms) between two turns. A fast wheel spin or a trackpad fling turns about
 * ten slides a second at most, so the user sees each slide go by.
 */
const TURN_GAP_MS = 100;

/** A pause between wheel events this long (ms) starts the scroll count again. */
const PAUSE_MS = 250;

/**
 * Follow p:sldIdLst (CT_SlideIdList, ECMA-376 Part 1, 19.2.1.34). On a canvas with
 * no vertical scroll, the editor turns one slide for each
 * `TURN_PX` of scroll, so a long swipe goes through several slides. @internal
 */
export class WheelPager {
  /** The vertical scroll not yet turned, in pixels: down is positive. */
  #sum = 0;
  /** The time of the last wheel event. */
  #last = -Infinity;
  /** The time of the last turn. */
  #turned = -Infinity;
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
    const delta = e.deltaY * (e.deltaMode === 1 ? LINE_PX : e.deltaMode === 2 ? PAGE_PX : 1);
    // A pause, or a scroll the other way, starts the count again.
    if (e.timeStamp - this.#last > PAUSE_MS || delta * this.#sum < 0) this.#sum = 0;
    this.#last = e.timeStamp;
    this.#sum += delta;
    if (e.timeStamp - this.#turned < TURN_GAP_MS) {
      // During the pause, keep at most one pending turn.
      this.#sum = Math.max(-TURN_PX, Math.min(TURN_PX, this.#sum));
    } else if (Math.abs(this.#sum) >= TURN_PX) {
      const step = this.#sum > 0 ? 1 : -1;
      // Carry the partial turn. One large event cannot queue more full turns.
      this.#sum %= TURN_PX;
      this.#turned = e.timeStamp;
      this.#turn(step);
    }
    return true;
  }
}
