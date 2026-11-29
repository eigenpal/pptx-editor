// A picture's shape fill: ECMA-376 Part 1, 19.3.1.37 pic (CT_Picture) holds a `p:blipFill`
// (19.3.1.4) and a `p:spPr` (19.3.1.44, CT_ShapeProperties). The fill of `p:spPr` resolves
// apart from the image, with placeholder inheritance (19.3.1.36 ph), as a shape's fill does.

import { describe, expect, test } from 'bun:test';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import { pictureShapeFillDeck } from '../../../../../scripts/fixtures/picture-shape-fill.ts';
import { readPptx } from '../../store/index.ts';
import { resolveSlide, type ResolvedPicture } from '../index.ts';

function pictures(index: number): ResolvedPicture[] {
  const opened = readPptx(buildPptx(pictureShapeFillDeck()));
  if (!opened.ok) throw new Error('open failed');
  const slide = resolveSlide(opened.pkg, index);
  return (slide?.elements ?? []).filter((e): e is ResolvedPicture => e.kind === 'picture');
}

const solid = (hex: string, a = 1) => ({
  type: 'solid',
  color: {
    r: parseInt(hex.slice(0, 2), 16),
    g: parseInt(hex.slice(2, 4), 16),
    b: parseInt(hex.slice(4, 6), 16),
    a,
  },
});

describe('picture shape fill', () => {
  test("a picture's own fill resolves next to its image", () => {
    const [own, gradient, half, ellipse, none, noFill] = pictures(0);
    expect(own!.fill.type).toBe('picture');
    expect(own!.shapeFill).toMatchObject(solid('4472C4'));
    expect(gradient!.shapeFill?.type).toBe('linear');
    expect(half!.shapeFill).toMatchObject(solid('7030A0', 0.5));
    expect(ellipse!.shapeFill).toMatchObject(solid('4472C4'));
    expect(none!.shapeFill).toBeUndefined();
    expect(noFill!.shapeFill).toBeUndefined();
  });

  test('a picture in a placeholder inherits the fill of the layout placeholder', () => {
    const [inherited, gradient, overridden, vertical, none, noFill] = pictures(1);
    expect(inherited!.fill.type).toBe('picture');
    expect(inherited!.shapeFill).toMatchObject(solid('4472C4'));
    expect(gradient!.shapeFill?.type).toBe('linear');
    expect(overridden!.shapeFill).toMatchObject(solid('FFC000'));
    expect(vertical!.shapeFill?.type).toBe('linear');
    expect(none!.shapeFill).toBeUndefined();
    // `a:noFill` on the slide wins over the layout's fill.
    expect(noFill!.shapeFill).toBeUndefined();
  });
});
