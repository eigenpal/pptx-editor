// The history groups of one editor: the handles a host opens with `beginHistoryGroup()`, and the
// gestures the editor groups itself (a typing burst, a drag, repeated nudges). Each one stands for
// a store token (`store/store/history-group.ts`); the store makes the commands that carry one token
// a single undo step. The handle follows DOCX Editor's
// `packages/core/src/contracts/editor-scope.ts` and
// `packages/core/src/editor/editor-history-group-registry.ts`. DOCX Editor commit adf0e178.

import type {
  EditorCommand,
  EditorSelection,
  HistoryGroup,
  TextPoint,
} from '../contracts/index.ts';
import { comparePoints } from '../automation/commands/text-model.ts';
import type { TextInputKind } from './text-input.ts';
import type { PptxPackage, HistoryGroup as StoreHistoryGroup } from '../store/index.ts';

/** One pointer drag: its store token, and the package when it started. */
interface Drag {
  readonly surface: unknown;
  readonly gesture: string;
  readonly token: StoreHistoryGroup;
  readonly base: PptxPackage | null;
}

/**
 * The place of a caret, for the run check: its paragraph and offset only. The side of the
 * caret on a mixed-direction line (`affinity`) is where the caret shows, not where text goes,
 * so a caret that comes back on the other side still continues the run.
 */
const placeKey = (p: TextPoint): string => `${p.paragraph}:${p.offset}`;

/** The text body of a text selection: its shape, table cell, and diagram node. */
const bodyKey = (sel: Extract<EditorSelection, { kind: 'text' }>): string =>
  JSON.stringify([sel.nodeId, sel.cell ?? null, sel.diagramNode ?? null]);

/** A text edit that the editor groups: typing, or deletes in one direction. */
export type TextRunKind = 'typing' | 'deleteBackward' | 'deleteForward';

const NO_DRAG: Drag = { surface: null, gesture: '', token: Symbol('drag'), base: null };

/** The handles and gestures of one editor, and the store token of each. */
export class EditorHistoryGroups {
  // Handles this editor minted, by handle. A handle from another editor is not here.
  readonly #tokens = new WeakMap<HistoryGroup, StoreHistoryGroup>();
  readonly #closers = new Set<() => void>();
  // A typing burst or a run of deletes in one text body, and where its last edit left the
  // caret. The next edit of the same kind that starts there continues it.
  #run: {
    readonly kind: TextRunKind;
    readonly node: string;
    readonly body: string;
    readonly end: string;
    readonly token: StoreHistoryGroup;
  } | null = null;
  #nudge: StoreHistoryGroup | null = null;
  #drag: Drag = NO_DRAG;

  /** Open a host handle. It creates no undo entry. */
  begin(): HistoryGroup {
    const token = Symbol('history-group');
    let state: 'open' | 'closed' = 'open';
    const close = (): void => {
      state = 'closed';
      this.#closers.delete(close);
    };
    const handle = Object.freeze({
      get state() {
        return state;
      },
      end: close,
    }) as unknown as HistoryGroup;
    this.#tokens.set(handle, token);
    this.#closers.add(close);
    return handle;
  }

  /**
   * The store token of a host handle: `undefined` for no handle, `null` for a handle that is
   * closed or that another editor minted.
   */
  token(handle: HistoryGroup | undefined): StoreHistoryGroup | null | undefined {
    if (handle === undefined) return undefined;
    const token = this.#tokens.get(handle);
    return token !== undefined && handle.state === 'open' ? token : null;
  }

  /** Close every host handle: a new document loaded, or the editor was destroyed. */
  closeAll(): void {
    for (const close of [...this.#closers]) close();
    this.#drag = NO_DRAG;
    this.boundary();
  }

  /**
   * The token of a text edit of `kind` in the text body `body` of the shape `node`, from the
   * caret `from` to the caret `to` (keys that compare by value). An edit that starts where the
   * last edit of the same kind in the same body ended continues its run, so the run is one undo
   * step. A pause, a line break, or a caret that moves away and comes back does not end a
   * typing burst. A delete, a typing edit at another place, another text body, or another
   * command does.
   */
  text(kind: TextRunKind, node: string, body: string, from: string, to: string): StoreHistoryGroup {
    const r = this.#run;
    const joins = r !== null && r.kind === kind && r.body === body && r.end === from;
    const token = joins ? r.token : Symbol(kind);
    this.#run = { kind, node, body, end: to, token };
    return token;
  }

  /**
   * The token of a text edit of `kind` at the text selection `sel` that leaves the caret at
   * `at`. Typing and line breaks are one burst, one undo step, while each edit starts where the
   * last one ended: a pause, or a caret that moves away and comes back, does not end it. Text
   * typed over a range starts a new burst that holds the replace. A run of deletes in one
   * direction is one step of its own. An edit that is a step of its own (`own`: a system
   * replacement or a break that starts a list) and a word or line delete get no token.
   */
  textEdit(
    kind: TextInputKind,
    sel: Extract<EditorSelection, { kind: 'text' }>,
    at: TextPoint,
    own: boolean
  ): StoreHistoryGroup | undefined {
    const run: TextRunKind | null = own
      ? null
      : kind === 'deleteBackward' || kind === 'deleteForward'
        ? kind
        : kind === 'text' || kind === 'paragraph' || kind === 'lineBreak'
          ? 'typing'
          : null;
    if (!run || comparePoints(sel.anchor, sel.focus) !== 0) this.boundary();
    if (!run) return undefined;
    return this.text(run, sel.nodeId, bodyKey(sel), placeKey(sel.focus), placeKey(at));
  }

  /**
   * A peer's edit moved the caret from `was` to `now`, with no move by the user. A text run
   * that ended at `was` now ends at `now`, so typing there continues it.
   */
  followed(was: EditorSelection, now: EditorSelection): void {
    const r = this.#run;
    if (!r || was.kind !== 'text' || now.kind !== 'text') return;
    if (bodyKey(was) !== r.body || bodyKey(now) !== r.body || placeKey(was.focus) !== r.end) return;
    this.#run = { ...r, end: placeKey(now.focus) };
  }

  /**
   * The selection changed to `next`. A caret or text range in the run's own shape, or that
   * shape alone, keeps the text run: the next edit continues it when it starts where the run
   * ended. Another selection ends the run. Both end the nudge series.
   */
  selected(next: EditorSelection): void {
    const node = this.#run?.node;
    const keeps =
      (next.kind === 'text' && next.nodeId === node) ||
      (next.kind === 'shapes' && next.nodeIds.length === 1 && next.nodeIds[0] === node);
    if (keeps) this.endNudges();
    else this.boundary();
  }

  /** The token of consecutive nudges of one selection. */
  nudge(): StoreHistoryGroup {
    this.#nudge ??= Symbol('nudge');
    return this.#nudge;
  }

  /**
   * One pointer drag of a surface, by its gesture id: a new drag gets a new token and keeps
   * `pkg` as its base (a table resize scales from it). A new surface (an attach) numbers its
   * gestures from 1 again, so the surface is part of the key.
   */
  drag(surface: unknown, gesture: string, pkg: PptxPackage): Drag {
    const d = this.#drag;
    if (d.surface !== surface || d.gesture !== gesture)
      this.#drag = { surface, gesture, token: Symbol('drag'), base: pkg };
    return this.#drag;
  }

  /** Run `edit` as an undo step of its own: no text run holds it, or continues after it. */
  alone<T>(edit: () => T): T {
    this.boundary();
    try {
      return edit();
    } finally {
      this.boundary();
    }
  }

  /** End the nudge series: the selection moved. A text run continues where it ended. */
  endNudges(): void {
    this.#nudge = null;
  }

  /**
   * End the text run and the nudge series: another command ran, or an undo or a redo.
   * The store closes its open group on its own when a command with another token commits.
   */
  boundary(nudge = true): void {
    this.#run = null;
    if (nudge) this.#nudge = null;
  }
}

/** Repeated pastes of one payload: each one cascades further (`CommandContext.pasteRepeat`). */
export type PasteSeries = { readonly payload: unknown; readonly count: number };

/** The paste series after `command` ran: a paste of the same payload counts one more. */
export function nextPasteSeries(command: EditorCommand, series: PasteSeries): PasteSeries {
  if (command.type !== 'paste') return series;
  const count = command.payload === series.payload ? series.count + 1 : 1;
  return { payload: command.payload, count };
}
