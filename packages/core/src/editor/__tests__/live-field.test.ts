// The edit controller of a side-panel field (live-field.ts): Escape restores the start value.

import { describe, expect, test } from 'bun:test';
import type { EditorExecOptions } from '../../contracts/index.ts';
import { createLiveField } from '../live-field.ts';

/** A field over one stored value, with an undo stack of its own. */
function field(refuseSame: boolean) {
  let value = '0.5';
  const undone: string[] = [];
  const host = {
    editor: {
      beginHistoryGroup: () => ({ state: 'open', end() {} }) as never,
      exec: (c: { type: string }) => {
        undone.push(c.type);
        return { ok: true } as never;
      },
    },
    value: () => value,
    write: (text: string, _o: EditorExecOptions) => {
      // A command that refuses a value that changes nothing, as an animation timing does.
      if (refuseSame && text === value) return 'invalidTime';
      value = text;
      return null;
    },
  };
  return {
    f: createLiveField(
      () => host,
      () => {}
    ),
    undone,
    value: () => value,
  };
}

describe('a live field', () => {
  test('Escape after typing back to the start value undoes nothing', () => {
    const { f, undone, value } = field(true);
    f.input('1');
    f.input('0.5');
    f.cancel();
    expect(value()).toBe('0.5');
    // The edit has no undo step: an undo would take an earlier edit.
    expect(undone).toEqual([]);
  });

  test('Escape after a change writes the start value back', () => {
    const { f, undone, value } = field(false);
    f.input('1');
    f.cancel();
    expect(value()).toBe('0.5');
    expect(undone).toEqual([]);
  });
});
