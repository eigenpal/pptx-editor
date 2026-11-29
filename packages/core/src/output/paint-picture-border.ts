// The outline of a picture, which lies outside the picture, and the dash phase of a stroke.
// Moved out of paint.ts, which keeps under its line cap.

import type { ResolvedLine } from '../cascade/index.ts';
import { pictureBorder, type LayoutItem, type StrokePlan } from '../layout/index.ts';
import type { PaintContext } from './paint-fill.ts';
import { num, svg } from './svg.ts';
import { pathData } from './path-data.ts';

/**
 * A picture's outline. It lies outside the picture, as reference PDFs show: the outline of the
 * geometry grown by the line width, with a shape's dashes, caps, and joins, as in the PDF export
 * (`layout/line-strokes.ts`, `pictureBorder`). A solid border on a geometry other than a
 * rectangle is a stroke twice as wide, of which a mask hides the half inside the geometry.
 * Dashes outside a geometry other than a rectangle are not checked against a reference PDF
 * (approximation `picture-border-dots`).
 */
export function outsideOutline(
  doc: Document,
  ctx: PaintContext,
  item: Extract<LayoutItem, { kind: 'picture' }>,
  d: string,
  stroke: Record<string, string | undefined>,
  line: ResolvedLine,
  groupScale: number
): SVGElement[] {
  const { geometry, xfrm } = item.element;
  const { cx: w, cy: h } = xfrm;
  const rect = geometry.kind === 'preset' && geometry.preset === 'rect';
  const paths = item.geometry.paths.map((path) => path.commands);
  const border = pictureBorder(paths, rect, line, w, h, groupScale);
  const width = Number(stroke['stroke-width']) || 0;
  const mask = (): string => {
    const pad = width * 2 + Math.max(w, h);
    const box = { x: -pad, y: -pad, width: w + 2 * pad, height: h + 2 * pad };
    const id = ctx.defs.id('outside');
    const shapes = [
      svg(doc, 'rect', { ...box, fill: '#fff' }),
      svg(doc, 'path', { d, fill: '#000' }),
    ];
    ctx.defs.add(svg(doc, 'mask', { id, maskUnits: 'userSpaceOnUse', ...box }, shapes));
    return `url(#${id})`;
  };
  if (border.kind === 'doubled')
    return [
      svg(doc, 'path', {
        d,
        fill: 'none',
        ...stroke,
        'stroke-width': num(width * 2),
        mask: mask(),
      }),
    ];
  const clip = border.clip ? mask() : undefined;
  return border.paths.map((plan) =>
    svg(doc, 'path', {
      d: pathData({ commands: plan.commands, fill: 'none', stroke: true }),
      fill: 'none',
      ...withDashPhase(stroke, plan),
      mask: clip,
    })
  );
}

/** The stroke attributes of a path whose dash pattern starts at `plan.dashPhase`. */
export function withDashPhase(
  stroke: Record<string, string | undefined>,
  plan: StrokePlan | undefined
): Record<string, string | undefined> {
  return plan?.dashPhase && stroke['stroke-dasharray']
    ? { ...stroke, 'stroke-dashoffset': num(plan.dashPhase) }
    : stroke;
}
