/**
 * Beeswarm-constrained overlap relief: separate circles along ONE axis, leaving
 * the cross axis exact.
 *
 * Free 2D repulsion is deliberately not offered: both axes encode data, so it would
 * corrupt two readings at once. Along one axis there is one approximation, capped,
 * and the caller can print the cap.
 *
 * Deterministic: a fixed pass count, Jacobi updates (every pair is measured against
 * the same state, so visit order cannot matter), and no randomness.
 */
export interface SpreadItem {
  /** Position on the spread axis, px. */
  m: number;
  /** Position on the fixed cross axis, px. */
  c: number;
  /** Radius, px. */
  r: number;
}

const PASSES = 12;
const RELAX = 0.5;
/** No further pass once this many pairs near each other have been measured: 4096 points on one spot took 8 s for the 12. */
const MAX_PAIRS = 10_000_000;

/**
 * Signed displacement along the spread axis, index-aligned with `items`.
 *
 * `limit` is a hard cap: no item ever moves further than it, and keeping items inside
 * [min, max] only reduces motion. The caller discloses `limit`.
 */
export function spreadAlongAxis(
  items: SpreadItem[],
  opts: { limit: number; min: number; max: number; pad?: number },
): number[] {
  const n = items.length;
  const disp = new Array<number>(n).fill(0);
  // `!(limit > 0)`, not `limit <= 0`: a NaN cap fails both comparisons and would make every displacement NaN.
  if (n < 2 || !(opts.limit > 0)) return disp;
  const pad = opts.pad ?? 1;
  // Biggest first, ties by index: the big bubble is the visually dominant one and should barely move.
  const order = items.map((_, i) => i).sort((a, b) => items[b].r - items[a].r || a - b);

  let pairs = 0;
  for (let pass = 0; pass < PASSES && pairs < MAX_PAIRS; pass++) {
    const delta = new Array<number>(n).fill(0);
    const contacts = new Array<number>(n).fill(0);
    for (let ai = 0; ai < order.length; ai++) {
      for (let bi = ai + 1; bi < order.length; bi++) {
        const a = order[ai];
        const b = order[bi];
        const A = items[a];
        const B = items[b];
        const need = A.r + B.r + pad;
        const dc = Math.abs(A.c - B.c);
        if (dc >= need) continue; // the cross axis already separates them
        pairs++;
        // How far apart they must be ALONG the spread axis, given the cross-axis gap.
        const minSep = Math.sqrt(need * need - dc * dc);
        const cur = items[b].m + disp[b] - (items[a].m + disp[a]);
        const gap = Math.abs(cur);
        if (gap >= minSep) continue;
        // cur === 0 (exactly co-located): the tie goes by `order`.
        const sign = cur > 0 ? 1 : cur < 0 ? -1 : 1;
        const push = ((minSep - gap) / 2) * RELAX;
        // Weight by area, so the large bubble yields far less than the small one.
        const wa = (B.r * B.r) / (A.r * A.r + B.r * B.r || 1);
        delta[a] -= sign * push * 2 * wa;
        delta[b] += sign * push * 2 * (1 - wa);
        contacts[a]++;
        contacts[b]++;
      }
    }
    for (let i = 0; i < n; i++) {
      // AVERAGE the pair corrections rather than summing: summing gives a circle in a cluster of k
      // k-1 full corrections in one pass. Averaging is the conservative choice, since the motion
      // has to be justified to the reader.
      const step = contacts[i] > 0 ? delta[i] / contacts[i] : 0;
      // The cap wins. Bounding the CENTRE to the plot only pulls the allowed range toward 0, so it
      // intersects with [-limit, +limit]. Bounding the circle's EXTENT would shove a bubble at an
      // axis extreme by up to its radius, past the cap, even when it overlaps nothing.
      const lo = Math.max(-opts.limit, opts.min - items[i].m);
      const hi = Math.min(opts.limit, opts.max - items[i].m);
      disp[i] = Math.max(lo, Math.min(hi, disp[i] + step));
    }
  }
  return disp;
}
