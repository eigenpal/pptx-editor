// The history groups of one editor: the handles a host opens with `beginHistoryGroup()`, and the
// gestures the editor groups itself (a typing burst, a drag, repeated nudges). Each one stands for
// a store token (`store/store/history-group.ts`); the store makes the commands that carry one token
// a single undo step. The handle follows DOCX Editor's
// `packages/core/src/contracts/editor-scope.ts` and
// `packages/core/src/editor/editor-history-group-registry.ts`. DOCX Editor commit adf0e178.

import { segmentWords } from '@eigenpal/ooxml-core';
import type { EditorCommand, HistoryGroup } from '../contracts/index.ts';
import type { PptxPackage, HistoryGroup as StoreHistoryGroup } from '../store/index.ts';

/** One pointer drag: its store token, and the package when it started. */
interface Drag {
  readonly surface: unknown;
  readonly gesture: string;
  readonly token: StoreHistoryGroup;
  readonly base: PptxPackage | null;
}

const NO_DRAG: Drag = { surface: null, gesture: '', token: Symbol('drag'), base: null };

/** The handles and gestures of one editor, and the store token of each. */
export class EditorHistoryGroups {
  // Handles this editor minted, by handle. A handle from another editor is not here.
  readonly #tokens = new WeakMap<HistoryGroup, StoreHistoryGroup>();
  readonly #closers = new Set<() => void>();
  #typing: {
    readonly nodeId: string;
    readonly token: StoreHistoryGroup;
    // Whether the burst holds a word, and the end of the text typed in it: the context that
    // tells whether new text continues the last word (`don` + `'t`, `3.` + `14`).
    readonly hasWord: boolean;
    readonly tail: string;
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
   * The token of the typing burst in `nodeId` that `data` joins. A burst in another text body
   * starts anew, and so does a second word: a word typed after whitespace or punctuation, in a
   * burst that already holds a word. One undo then removes one word with the spaces and
   * punctuation typed after it (the maintained presentation-editing spec, "Undo typing"). The
   * first word joins the burst, so a replace and the word typed over it stay one step. Words
   * are Unicode word segments (`segmentWords`), the same segments a double click selects. They
   * are read with the text typed just before `data`, so a word with an apostrophe or a decimal
   * point (`don't`, `3.14`) stays one word. A word that follows another word with no whitespace
   * or punctuation between them joins it.
   */
  typing(nodeId: string, data = ''): StoreHistoryGroup {
    const t = this.#typing?.nodeId === nodeId ? this.#typing : null;
    const tail = t?.tail ?? '';
    const text = tail + data;
    // The segments of `data`, read with the text typed before it. A word in `data` starts anew
    // only after whitespace or punctuation: scripts without spaces (Thai, Chinese) segment by
    // dictionary, and a word typed half way can read as two words.
    const all = segmentWords(text);
    const segments = all.filter((s) => s.utf16To > tail.length);
    const startsWord = all.some(
      (s, i) => s.wordLike && s.utf16From >= tail.length && i > 0 && !all[i - 1]!.wordLike
    );
    const joins = t !== null && (!startsWord || !t.hasWord);
    const token = joins ? t.token : Symbol('typing');
    const hasWord = (joins && t.hasWord) || segments.some((s) => s.wordLike);
    this.#typing = { nodeId, token, hasWord, tail: tailOf(text) };
    return token;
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

  /**
   * End the typing burst and the nudge series: the selection moved, or another command ran.
   * The store closes its open group on its own when a command with another token commits.
   */
  boundary(nudge = true): void {
    this.#typing = null;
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

// Enough context for the word rules (UAX #29) and for dictionary segmentation of a short phrase.
const TAIL = 32;

/** The last `TAIL` code units of `text`, not starting inside a surrogate pair. */
function tailOf(text: string): string {
  if (text.length <= TAIL) return text;
  let from = text.length - TAIL;
  const unit = text.charCodeAt(from);
  if (unit >= 0xdc00 && unit <= 0xdfff) from += 1;
  return text.slice(from);
}
