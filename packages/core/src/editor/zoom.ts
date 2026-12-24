// The zoom range of the slide canvas: one range for the zoom buttons, the zoom menu, the
// keyboard, Ctrl/Cmd + wheel, and `setZoom`, so no input reaches a level another cannot leave.

/** The smallest zoom, 10 %. @internal */
export const ZOOM_MIN = 0.1;

/** The largest zoom, 400 %. @internal */
export const ZOOM_MAX = 4;

/** A zoom kept in the range. @internal */
export function clampZoom(zoom: number): number {
  return Math.max(ZOOM_MIN, Math.min(ZOOM_MAX, zoom));
}

/**
 * Keep the measured fit separate from the host multiplier, so resizing never compounds it.
 * The displayed zoom drives paint and hit testing. Neither p:sldSz (CT_SlideSize, ECMA-376
 * Part 1 §19.2.1.39) nor a:xfrm (CT_Transform2D, §20.1.7.6) changes. @internal
 */
export class CanvasZoom {
  private fixed: number | null = null;
  private fit = 1;
  private scale = 1;

  constructor(initial: number | 'fit' = 'fit', scale = 1) {
    this.set(initial);
    this.setScale(scale);
  }

  get fitting(): boolean {
    return this.fixed === null;
  }

  value(): number {
    return this.fixed ?? (this.scale === 1 ? this.fit : clampZoom(this.fit * this.scale));
  }

  set(value: number | 'fit'): void {
    this.fixed = typeof value === 'number' && Number.isFinite(value) ? clampZoom(value) : null;
  }

  setScale(value: number): boolean {
    const scale = Number.isFinite(value) && value > 0 ? value : 1;
    if (scale === this.scale) return false;
    this.scale = scale;
    return this.fitting;
  }

  measure(value: number): boolean {
    if (Math.abs(value - this.fit) < 0.001) return false;
    this.fit = value;
    return this.fitting;
  }
}

/**
 * The zoom steps the zoom buttons of the status bar move through, from end to end. `useZoom`
 * returns them as `levels`, so a host's own zoom control shows the same steps. @internal
 */
export const ZOOM_LEVELS: readonly number[] = [
  ZOOM_MIN,
  0.25,
  0.33,
  0.5,
  0.67,
  0.75,
  0.8,
  0.9,
  1,
  1.1,
  1.25,
  1.5,
  1.75,
  2,
  2.5,
  3,
  ZOOM_MAX,
];

/** The zoom one step in from `zoom` (`1`) or out (`-1`), or null at the end of the range. @internal */
export function zoomStep(zoom: number, direction: 1 | -1): number | null {
  const next =
    direction > 0
      ? ZOOM_LEVELS.find((z) => z > zoom + 0.001)
      : [...ZOOM_LEVELS].reverse().find((z) => z < zoom - 0.001);
  return next ?? null;
}

/**
 * Why a zoom button is off at `zoom`: the i18n key of the reason at the end of the range, or
 * null while it can step. @internal
 */
export function zoomLimitReason(
  zoom: number,
  direction: 1 | -1
): 'disabled.zoomMax' | 'disabled.zoomMin' | null {
  if (zoomStep(zoom, direction) !== null) return null;
  return direction > 0 ? 'disabled.zoomMax' : 'disabled.zoomMin';
}

/** The pixels one wheel line and one wheel page stand for (`WheelEvent.deltaMode` 1 and 2). */
const LINE_PX = 33;
const PAGE_PX = 100;

/** The largest scroll of one wheel event that counts: one mouse notch (`deltaY` 100). */
const NOTCH_PX = 100;

/**
 * The zoom factor of one Ctrl/Cmd + wheel event: 10 % for a mouse notch (`deltaY` 100, or 3
 * lines), and in proportion for the small deltas of a trackpad pinch, so the zoom is smooth
 * there. A larger delta counts as one notch. @internal
 */
export function wheelZoomFactor(deltaY: number, deltaMode: number): number {
  const px = deltaMode === 1 ? deltaY * LINE_PX : deltaMode === 2 ? deltaY * PAGE_PX : deltaY;
  const notch = Math.max(-NOTCH_PX, Math.min(NOTCH_PX, px));
  return Math.pow(1.1, -notch / NOTCH_PX);
}

/**
 * The zoom keys: Ctrl/Cmd + = (or +) zooms in by 25 %, Ctrl/Cmd + − (or _) zooms out by 20 %,
 * and Ctrl/Cmd + 0 fits the slide to the window. The factor, `fit`, or null for another key.
 * @internal
 */
export function zoomKeyAction(key: string, mod: boolean): number | 'fit' | null {
  if (!mod) return null;
  if (key === '=' || key === '+') return 1.25;
  if (key === '-' || key === '_') return 0.8;
  return key === '0' ? 'fit' : null;
}
