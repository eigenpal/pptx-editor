// The keys of a shape drag on the slide surface: what the modifier keys do to a drag step
// (`dragModifiers`), and a Shift or Cmd/Ctrl+press on a selected shape, which keeps the shape
// until the release, so a drag from there moves or copies the whole selection (`PressToggle`).

import type { EditorSelection } from '../contracts/index.ts';
import { isApplePlatform } from './platform.ts';
import { dragModifiers, type ModifierState, type StepInput } from './surface-drag.ts';
import { SNAP_PX } from './surface-guides.ts';

const EMU_PER_PX = 9_525;
/** A press that moves less than this, in screen pixels, is a click: it places no copy. */
const CLICK_PX = 4;
/** A drag moves once the pointer moved this far, in slide EMU (`ShapeDrag.move`). */
const DRAG_SLOP = 2 * EMU_PER_PX;

/** What a drag step reads of the editor. */
export interface DragKeysHost {
  zoom(): number;
  smartGuides(): boolean;
  /** Present when a copy drag can write copies (`SurfaceHost.duplicate`). */
  readonly duplicate?: unknown;
  aspectLocked?(nodeId: string): boolean;
}

/** The step input for the modifier keys `e`: Shift, snapping, and the copy modifier. */
export function dragStepInput(host: DragKeysHost, e: ModifierState): StepInput {
  const mods = dragModifiers(e, isApplePlatform());
  const zoom = host.zoom();
  return {
    shift: e.shiftKey,
    snapTo: mods.free || !host.smartGuides() ? null : (SNAP_PX * EMU_PER_PX) / zoom,
    glueTo: mods.free ? null : (2 * SNAP_PX * EMU_PER_PX) / zoom,
    mergeTo: mods.free ? null : (2 * EMU_PER_PX) / zoom,
    copy: mods.copy && !!host.duplicate,
    copyFrom: (CLICK_PX * EMU_PER_PX) / zoom,
    aspectLocked: (id) => !!host.aspectLocked?.(id),
  };
}

/**
 * The shapes a press on `id` selects, from the shapes `current`. Shift or Cmd/Ctrl (`multi`)
 * adds the shape or takes it out; `keep` holds a selected shape until the release
 * (`PressToggle`). A plain press on a selected shape keeps the selection, so it moves all.
 */
export function pressedShapes(
  current: readonly string[],
  id: string,
  multi: boolean,
  keep: boolean
): readonly string[] {
  if (!current.includes(id)) return multi ? [...current, id] : [id];
  return multi && !keep ? current.filter((x) => x !== id) : current;
}

/**
 * A Shift or Cmd/Ctrl+press on a shape that is already selected. The press keeps the
 * selection, and a drag from there moves or copies all of it. A release with no drag takes
 * the shape out. Escape or a canceled pointer takes nothing out (`reset`).
 */
export class PressToggle {
  #off: string | null = null;

  /** A new press on the slide: it toggles nothing on release unless `press` says so. */
  reset(): void {
    this.#off = null;
  }

  /** A Shift or Cmd/Ctrl+press on the selected shape `id`. */
  press(id: string): void {
    this.#off = id;
  }

  /**
   * The slop a shape drag passes before it moves, at `zoom`. While a press waits for its
   * release, it is {@link CLICK_PX} screen pixels: a shaky click moves nothing. The drag
   * resets the press when it starts (`DragHost.started`).
   */
  slop(zoom: number): number {
    return this.#off ? Math.max(DRAG_SLOP, (CLICK_PX * EMU_PER_PX) / zoom) : DRAG_SLOP;
  }

  /** The release: the selection without the pressed shape, or null when it stays. */
  release(sel: EditorSelection): EditorSelection | null {
    const off = this.#off;
    this.#off = null;
    if (!off || sel.kind !== 'shapes' || !sel.nodeIds.includes(off)) return null;
    const rest = sel.nodeIds.filter((x) => x !== off);
    const group = sel.group;
    return rest.length
      ? { kind: 'shapes', nodeIds: rest, ...(group ? { group } : {}) }
      : { kind: 'none' };
  }
}
