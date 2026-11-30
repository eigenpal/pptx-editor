import { describe, expect, test } from 'bun:test';
import { WheelPager } from '../surface-wheel.ts';

/** A canvas whose content is `content` px tall in a 600 px view. */
function pager(content = 600) {
  const turns: number[] = [];
  const host = { scrollHeight: content, clientHeight: 600 } as unknown as HTMLElement;
  return { turns, p: new WheelPager(host, (step) => turns.push(step)) };
}

const wheel = (deltaY: number, timeStamp: number, more: Partial<WheelEvent> = {}): WheelEvent =>
  ({ deltaY, deltaX: 0, deltaMode: 0, shiftKey: false, timeStamp, ...more }) as WheelEvent;

describe('WheelPager', () => {
  test('each mouse notch turns one slide, down to the next and up to the previous', () => {
    const { turns, p } = pager();
    expect(p.wheel(wheel(100, 0))).toBe(true);
    p.wheel(wheel(100, 150));
    p.wheel(wheel(100, 300));
    p.wheel(wheel(-100, 1000));
    expect(turns).toEqual([1, 1, 1, -1]);
  });

  test('a long trackpad swipe goes through several slides, one for each 100 px', () => {
    const { turns, p } = pager();
    // 500 px in small deltas every 16 ms.
    for (let i = 0; i < 125; i++) p.wheel(wheel(4, i * 16));
    expect(turns).toEqual([1, 1, 1, 1, 1]);
  });

  test.each([1, -1])('a swipe keeps the distance beyond each turn, direction %i', (step) => {
    const { turns, p } = pager();
    for (let i = 0; i < 5; i++) p.wheel(wheel(step * 60, i * 120));
    expect(turns).toEqual([step, step, step]);
  });

  test.each([1, -1])('a pending turn keeps the partial distance, direction %i', (step) => {
    const { turns, p } = pager();
    p.wheel(wheel(step * 100, 0));
    p.wheel(wheel(step * 65, 40));
    p.wheel(wheel(step * 65, 80));
    p.wheel(wheel(step, 120));
    p.wheel(wheel(step * 69, 250));
    expect(turns).toEqual([step, step, step]);
  });

  test('one large delta leaves only a partial turn', () => {
    const { turns, p } = pager();
    p.wheel(wheel(1050, 0));
    p.wheel(wheel(49, 120));
    expect(turns).toEqual([1]);
    p.wheel(wheel(1, 240));
    expect(turns).toEqual([1, 1]);
  });

  test('a fast spin or fling turns at most one slide in 100 ms, and does not bank', () => {
    const { turns, p } = pager();
    // Ten notches in 100 ms: the first turns, the rest fall in the pause after it.
    for (let i = 0; i < 10; i++) p.wheel(wheel(100, i * 10));
    expect(turns).toEqual([1]);
    // The next notch after the pause turns once more, not nine times.
    p.wheel(wheel(100, 150));
    expect(turns).toEqual([1, 1]);
  });

  test('a scroll the other way starts the count again', () => {
    const { turns, p } = pager();
    p.wheel(wheel(90, 0));
    p.wheel(wheel(-20, 16));
    p.wheel(wheel(20, 32));
    expect(turns).toEqual([]);
  });

  test('a small scroll does not turn, and a pause forgets it', () => {
    const { turns, p } = pager();
    p.wheel(wheel(60, 0));
    p.wheel(wheel(60, 1000));
    expect(turns).toEqual([]);
  });

  test('line and page deltas count in pixels', () => {
    const { turns, p } = pager();
    p.wheel(wheel(3, 0, { deltaMode: 1 })); // 99 px: not yet.
    p.wheel(wheel(1, 50, { deltaMode: 1 })); // 132 px: a turn.
    p.wheel(wheel(1, 1000, { deltaMode: 2 })); // 100 px: a turn.
    expect(turns).toEqual([1, 1]);
  });

  test('a canvas that scrolls keeps the wheel for its scroll', () => {
    const { turns, p } = pager(900);
    expect(p.wheel(wheel(100, 0))).toBe(false);
    expect(turns).toEqual([]);
  });

  test('a horizontal or Shift scroll is not a turn', () => {
    const { turns, p } = pager();
    expect(p.wheel(wheel(10, 0, { deltaX: 100 }))).toBe(false);
    expect(p.wheel(wheel(100, 1000, { shiftKey: true }))).toBe(false);
    expect(turns).toEqual([]);
  });
});
