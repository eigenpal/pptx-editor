import { expect, test } from 'bun:test';
import { CanvasZoom } from '../zoom.ts';

test('each resize uses the new fit once and preserves the last measurement in fixed mode', () => {
  const zoom = new CanvasZoom('fit', 1.5);
  expect(zoom.measure(0.5)).toBe(true);
  expect(zoom.value()).toBe(0.75);
  expect(zoom.measure(0.5)).toBe(false);
  zoom.set(1.25);
  expect(zoom.measure(0.75)).toBe(false);
  expect(zoom.setScale(2)).toBe(false);
  expect(zoom.value()).toBe(1.25);
  zoom.set('fit');
  expect(zoom.value()).toBe(1.5);
  expect(zoom.setScale(1)).toBe(true);
  expect(zoom.value()).toBe(0.75);
});

test('invalid multipliers reset to ordinary fit and scaled fit stays within zoom limits', () => {
  const zoom = new CanvasZoom();
  zoom.measure(0.5);
  for (const invalid of [0, -1, Infinity, NaN]) {
    zoom.setScale(20);
    expect(zoom.value()).toBe(4);
    zoom.setScale(invalid);
    expect(zoom.value()).toBe(0.5);
  }
  zoom.setScale(0.01);
  expect(zoom.value()).toBe(0.1);
});
