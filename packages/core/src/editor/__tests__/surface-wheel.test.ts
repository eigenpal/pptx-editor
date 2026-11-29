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
  test('a mouse notch down turns to the next slide, and up to the previous one', () => {
    const { turns, p } = pager();
    expect(p.wheel(wheel(100, 0))).toBe(true);
    expect(p.wheel(wheel(-100, 1000))).toBe(true);
    expect(turns).toEqual([1, -1]);
  });

  test('one trackpad swipe turns one slide, through its inertia', () => {
    const { turns, p } = pager();
    // Small deltas every 16 ms: the swipe, then a long coast.
    for (let i = 0; i < 120; i++) p.wheel(wheel(i < 20 ? 8 : 2, i * 16));
    expect(turns).toEqual([1]);
    // After a pause, the next swipe turns again.
    for (let i = 0; i < 10; i++) p.wheel(wheel(-8, 3000 + i * 16));
    expect(turns).toEqual([1, -1]);
  });

  test('a small scroll does not turn', () => {
    const { turns, p } = pager();
    p.wheel(wheel(20, 0));
    p.wheel(wheel(20, 1000));
    expect(turns).toEqual([]);
  });

  test('line and page deltas count in pixels', () => {
    const { turns, p } = pager();
    p.wheel(wheel(3, 0, { deltaMode: 1 }));
    p.wheel(wheel(1, 1000, { deltaMode: 2 }));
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
