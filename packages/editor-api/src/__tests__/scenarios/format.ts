/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/editor-api/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import type { RequestContext } from '../../runtime/public.ts';
import { check, same, type Json, type Scenario } from './types.ts';

async function gradientRead(context: RequestContext): Promise<Json> {
  const result = context.presentation.slides.getItemAt(0).shapes.getItemAt(0).getFormat();
  await context.sync();
  const gradient = result.value.gradient;
  check(gradient, 'gradient exists');
  return {
    angle: gradient.angle,
    stops: gradient.stops.map((s) => ({ position: s.position, opacity: s.opacity })),
  };
}

async function effectsRead(context: RequestContext): Promise<Json> {
  const shadow = context.presentation.slides.getItemAt(0).shapes.getItemAt(0).getFormat();
  const reflection = context.presentation.slides.getItemAt(1).shapes.getItemAt(0).getFormat();
  await context.sync();
  check(shadow.value.shadow, 'shadow exists');
  check(reflection.value.reflection, 'reflection exists');
  return {
    blur: shadow.value.shadow.blur,
    distance: shadow.value.shadow.distance,
    opacity: shadow.value.shadow.opacity,
    reflectionDistance: reflection.value.reflection.distance,
    reflectionOpacity: reflection.value.reflection.startOpacity,
  };
}

async function endpointsRead(context: RequestContext): Promise<Json> {
  const shapes = context.presentation.slides.getItemAt(0).shapes;
  shapes.load('items/name');
  await context.sync();
  const shape = shapes.items.find((s) => s.name === 'Inspector line');
  check(shape, 'line exists');
  shape.lineFormat.load('beginArrowheadStyle,endArrowheadStyle,weight');
  await context.sync();
  return {
    start: shape.lineFormat.beginArrowheadStyle,
    end: shape.lineFormat.endArrowheadStyle,
    width: shape.lineFormat.weight,
  };
}

/**
 * The shape fill (`p:spPr`, ECMA-376 Part 1, 19.3.1.44) of the first two pictures of the first
 * two slides of `picture-shape-fill`: own fills on slide 1, layout placeholder fills on slide 2.
 */
async function pictureFillsRead(context: RequestContext): Promise<Json> {
  const out: Json[] = [];
  for (const index of [0, 1]) {
    const shapes = context.presentation.slides.getItemAt(index).shapes;
    shapes.load('items/name,items/fill/type,items/fill/foregroundColor,items/fill/transparency');
    await context.sync();
    for (const shape of shapes.items.slice(0, 2))
      out.push({
        name: shape.name,
        type: shape.fill.type,
        color: shape.fill.foregroundColor,
        transparency: shape.fill.transparency,
      });
  }
  return out;
}

export const FORMAT_SCENARIOS: readonly Scenario[] = [
  {
    name: 'shapes.line-endpoint-types',
    area: 'shapes',
    deck: 'slide-layouts',
    writes: true,
    script: async (context) => {
      const line = context.presentation.slides
        .getItemAt(0)
        .shapes.addLine('Straight', { left: 10, top: 20, width: 100, height: 20 });
      line.name = 'Inspector line';
      line.lineFormat.beginArrowheadStyle = 'Open';
      line.lineFormat.endArrowheadStyle = 'Triangle';
      line.lineFormat.weight = 3.125;
      await context.sync();
      return endpointsRead(context);
    },
    readBack: endpointsRead,
  },
  {
    name: 'shapes.patch-gradient',
    area: 'shapes',
    deck: 'gradients',
    writes: true,
    async script(context) {
      const shape = context.presentation.slides.getItemAt(0).shapes.getItemAt(0);
      const read = shape.getFormat();
      await context.sync();
      const gradient = read.value.gradient;
      check(gradient, 'gradient exists before editing');
      shape.patchFormat({
        kind: 'gradient',
        angle: 120,
        stop: { id: gradient.stops[1]!.id, opacity: 0.35 },
      });
      await context.sync();
      const after = await gradientRead(context);
      same(
        after,
        {
          angle: 120,
          stops: [
            { position: 0, opacity: 1 },
            { position: 0.5, opacity: 0.35 },
            { position: 1, opacity: 1 },
          ],
        },
        'partial gradient values'
      );
      return after;
    },
    readBack: gradientRead,
  },
  {
    name: 'shapes.patch-effects',
    area: 'shapes',
    deck: 'shape-effects-presets',
    writes: true,
    async script(context) {
      context.presentation.slides
        .getItemAt(0)
        .shapes.getItemAt(0)
        .patchFormat({ kind: 'shadow', blur: 7, distance: 9, opacity: 0.6 });
      context.presentation.slides
        .getItemAt(1)
        .shapes.getItemAt(0)
        .patchFormat({ kind: 'reflection', distance: 5, startOpacity: 0.75 });
      await context.sync();
      const after = await effectsRead(context);
      same(
        after,
        { blur: 7, distance: 9, opacity: 0.6, reflectionDistance: 5, reflectionOpacity: 0.75 },
        'partial effect values'
      );
      return after;
    },
    readBack: effectsRead,
  },
  {
    // A picture (19.3.1.37 pic) has an image (`p:blipFill`, 19.3.1.4) and a shape fill
    // (`p:spPr`). ShapeFill reads and writes the shape fill; the image stays.
    name: 'shapes.picture-shape-fill',
    area: 'images',
    deck: 'picture-shape-fill',
    writes: true,
    async script(context) {
      const before = await pictureFillsRead(context);
      same(
        before,
        [
          { name: 'Picture 2', type: 'Solid', color: '#4472C4', transparency: 0 },
          { name: 'Picture 3', type: 'Gradient', color: '#FFE699', transparency: 0 },
          { name: 'Picture Placeholder 2', type: 'Solid', color: '#4472C4', transparency: 0 },
          { name: 'Picture Placeholder 3', type: 'Gradient', color: '#FFE699', transparency: 0 },
        ],
        'picture shape fills before editing'
      );
      const own = context.presentation.slides.getItemAt(0).shapes;
      const placed = context.presentation.slides.getItemAt(1).shapes;
      own.getItemAt(0).fill.setSolidColor('#C00000');
      own.getItemAt(0).fill.transparency = 0.25;
      own.getItemAt(1).fill.clear();
      // An inherited fill: the transparency keeps the layout's color, and clear turns it off.
      placed.getItemAt(0).fill.transparency = 0.5;
      placed.getItemAt(1).fill.clear();
      await context.sync();
      const after = await pictureFillsRead(context);
      same(
        after,
        [
          { name: 'Picture 2', type: 'Solid', color: '#C00000', transparency: 0.25 },
          { name: 'Picture 3', type: 'NoFill', color: '', transparency: 0 },
          { name: 'Picture Placeholder 2', type: 'Solid', color: '#4472C4', transparency: 0.5 },
          { name: 'Picture Placeholder 3', type: 'NoFill', color: '', transparency: 0 },
        ],
        'picture shape fills after editing'
      );
      return after;
    },
    readBack: pictureFillsRead,
  },
];
