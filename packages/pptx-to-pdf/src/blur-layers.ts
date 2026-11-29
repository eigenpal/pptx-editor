/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/pptx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The layers of a blurred silhouette (`paint-effects.ts`): the writer has no blur filter, so a
// blur is drawn as the silhouette grown by rings, each layer at an alpha that adds up to the
// Gaussian edge.

/** A blur below half a point is drawn as a hard edge: it is under one output pixel. */
export const MIN_SIGMA = 6_350;

/** The standard normal distribution function (Abramowitz and Stegun 7.1.26 for erf). */
export function phi(x: number): number {
  const z = Math.abs(x) / Math.SQRT2;
  const t = 1 / (1 + 0.3275911 * z);
  const erf =
    1 -
    ((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) *
      t *
      Math.exp(-z * z);
  return x >= 0 ? (1 + erf) / 2 : (1 - erf) / 2;
}

/** One point: a ring narrower than this is under one output pixel. */
const MIN_RING = 12_700;
/** At most this many rings, so a large blur stays a bounded number of layers. */
const MAX_RINGS = 12;

/** Ring widths from 0 to `extent`, about `step` apart, at least a point apart: at most 13 layers. */
export function rings(extent: number, step: number): number[] {
  const count = Math.max(1, Math.min(MAX_RINGS, Math.round(extent / Math.max(step, MIN_RING))));
  return Array.from({ length: count + 1 }, (_, i) => (extent * i) / count);
}

/**
 * Layers that approximate an alpha profile across the silhouette edge. Layer `k` covers the
 * silhouette grown by `rings[k]` (the first ring is 0). Painted in order, the layers give the
 * alpha `profile(d)` at the middle of each band between rings, and `inside` within the edge.
 */
export function layers(
  rings: readonly number[],
  inside: number,
  profile: (d: number) => number
): { grow: number; alpha: number }[] {
  const n = rings.length;
  // Wanted coverage of each band: band 0 is inside the edge, band j lies between rings j-1 and j.
  const want = rings.map((r, j) =>
    j === 0 ? inside : Math.max(0, Math.min(1, profile((rings[j - 1] + r) / 2)))
  );
  const alpha = new Array<number>(n).fill(0);
  let outer = 0;
  for (let j = n - 1; j >= 0; j -= 1) {
    const covered = Math.max(want[j], outer);
    alpha[j] = outer >= 1 ? 0 : 1 - (1 - covered) / (1 - outer);
    outer = covered;
  }
  return rings.map((grow, j) => ({ grow, alpha: alpha[j] })).filter((l) => l.alpha > 0.002);
}

/**
 * The layers of a blurred silhouette with alpha `a`, Gaussian σ `sigma`, and part width `width`
 * (Infinity for a filled area). Outside the edge, the profile is the blurred band's; inside, the
 * level is the profile at half the shadow's `offset`, where the part that shows beside the shape
 * lies (the centre of a band).
 */
export function blurLayers(
  a: number,
  sigma: number,
  width: number,
  offset: number
): { grow: number; alpha: number }[] {
  if (sigma < MIN_SIGMA) return [{ grow: 0, alpha: a }];
  const wide = !Number.isFinite(width);
  // Distance d outside the edge: a half-plane gives a(1 − Φ(d/σ)); a band of width W gives
  // a(Φ((W + d)/σ) − Φ(d/σ)).
  const profile = (d: number): number =>
    wide ? a * (1 - phi(d / sigma)) : a * (phi((width + d) / sigma) - phi(d / sigma));
  const inside = wide
    ? a * phi(Math.min(offset, 4 * sigma) / (2 * sigma))
    : a * (2 * phi(width / (2 * sigma)) - 1);
  return layers(rings(2.5 * sigma, sigma / 4), inside, profile);
}
