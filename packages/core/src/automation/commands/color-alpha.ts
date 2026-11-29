// The opacity of one DrawingML color element. A color element (`a:schemeClr`, CT_SchemeColor,
// ECMA-376 Part 1, 20.1.2.3.29; `a:srgbClr`, 20.1.2.3.32; and `a:sysClr`, `a:prstClr`,
// `a:scrgbClr`, `a:hslClr`) carries its opacity as color transform children (EG_ColorTransform):
// `a:alpha` (20.1.2.3.1, CT_PositiveFixedPercentage) sets it, `a:alphaMod` (20.1.2.3.2) and
// `a:alphaOff` (20.1.2.3.3) change it. A transparency write keeps the color element, its theme
// link, and its other transforms (`a:lumMod`, `a:tint`, …), and changes only these children.
// EG_ColorTransform is an unbounded choice, so an `a:alpha` at the end is valid in any order.

import { elements, NS, type Element, type NodeSpec } from '../../store/index.ts';
import type { OpBatch } from './op-batch.ts';

/** The DrawingML color elements (EG_ColorChoice). */
export const COLOR_ELEMENTS: ReadonlySet<string> = new Set([
  'srgbClr',
  'schemeClr',
  'prstClr',
  'scrgbClr',
  'sysClr',
  'hslClr',
]);

const ALPHA_TRANSFORMS: ReadonlySet<string> = new Set(['alpha', 'alphaMod', 'alphaOff']);

/** The color element of a fill element (`a:solidFill` and the like), when it has one. */
export function colorElementOf(fill: Element | undefined): Element | undefined {
  return elements(fill).find((c) => c.ns === NS.a && COLOR_ELEMENTS.has(c.local));
}

const alphaSpec = (opacity: number): NodeSpec => ({
  ns: NS.a,
  local: 'alpha',
  prefix: 'a',
  attrs: [{ ns: '', local: 'val', value: String(Math.round(opacity * 100_000)) }],
});

/**
 * Set the opacity (0 to 1) of a color element in the tree. One `a:alpha` changes in place, so
 * concurrent writes edit the same node. Otherwise the alpha transforms go, and one `a:alpha`
 * takes their place: `a:alphaMod` and `a:alphaOff` would change the written value, so a read
 * gives back exactly what was written. A fully opaque color gets no new `a:alpha`.
 */
export function setColorOpacity(
  batch: OpBatch,
  part: string,
  color: Element,
  opacity: number
): void {
  const transforms = elements(color).filter((c) => c.ns === NS.a && ALPHA_TRANSFORMS.has(c.local));
  const value = String(Math.round(opacity * 100_000));
  if (transforms.length === 1 && transforms[0]!.local === 'alpha') {
    const alpha = transforms[0]!;
    if (alpha.attrs.find((a) => a.ns === '' && a.local === 'val')?.value !== value)
      batch.push({
        op: 'setAttribute',
        part,
        node: alpha.id,
        name: { ns: '', local: 'val' },
        value,
      });
    return;
  }
  for (const c of transforms) batch.push({ op: 'removeNode', part, node: c.id });
  if (opacity === 1) return;
  batch.insert({
    op: 'insertNode',
    part,
    parent: color.id,
    index: batch.element(part, color.id).children.length,
    spec: alphaSpec(opacity),
  });
}

/**
 * A copy of a color element spec with opacity `opacity` (0 to 1): its alpha transforms go, and
 * one `a:alpha` ends it unless the color is fully opaque. Its other children stay in order.
 */
export function withOpacity(color: NodeSpec, opacity: number): NodeSpec {
  const kept = (color.children ?? []).filter(
    (c) => !('local' in c) || c.ns !== NS.a || !ALPHA_TRANSFORMS.has(c.local)
  );
  return { ...color, children: opacity === 1 ? kept : [...kept, alphaSpec(opacity)] };
}
