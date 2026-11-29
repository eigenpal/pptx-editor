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

  test("with no fill in `p:spPr`, the style's `a:fillRef` gives the fill (19.3.1.46 style)", () => {
    const opened = readPptx(
      buildPptx({
        slides: [
          {
            layout: 'blank',
            shapes:
              '<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
              '<p:blipFill><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>' +
              '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
              '<p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>' +
              '<a:fillRef idx="1"><a:srgbClr val="FFC000"/></a:fillRef>' +
              '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>' +
              '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style></p:pic>',
          },
        ],
      })
    );
    if (!opened.ok) throw new Error('open failed');
    const [picture] = resolveSlide(opened.pkg, 0)!.elements as ResolvedPicture[];
    // The theme's first fill style is `a:solidFill` of `phClr`, which takes the reference's color.
    expect(picture!.shapeFill).toMatchObject(solid('FFC000'));
  });
});
