import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { type SceneNode } from "../scene";
import { resolveFormat, tickStepFloor } from "../format";
import { maxOf, minOf } from "../agg";
import { seriesColor } from "../style";
import { lerpColor } from "../color";
import { thinOutline } from "../geometry";
import { chromeNodes, computeFrame, valueScale, type Frame } from "./frame";
import type { LayoutResult } from "./column";

const M = 40;

const quantile = (sorted: ArrayLike<number>, p: number): number => {
  /* v8 ignore next -- defensive: every caller guards samples.length >= 2 first */
  if (!sorted.length) return 0;
  const idx = p * (sorted.length - 1);
  const lo = Math.floor(idx);
  const hi = Math.ceil(idx);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (idx - lo);
};

/**
 * How many bandwidths a kernel is followed before it is dropped. exp(-0.5 * 9^2)
 * is 2.5e-18 of the peak, below what a double adds to a sum of order one.
 */
const KERNEL_REACH = 9;

/**
 * The un-normalised kernel sum, sum over samples of exp(-0.5 * ((y_k - s) / h)^2),
 * at the M+1 evenly spaced grid points y_k = gLo + k * step. Exported for the
 * parity test against `kernelSumsExact`.
 *
 * It used to evaluate that with one `Math.exp` per (grid point, observation) --
 * 41 * n of them per category, 43 million at the 4096-category, 256-series cap,
 * which held the thread for several seconds. A Gaussian sampled on an even grid
 * needs only ONE exp per observation: consecutive values differ by a ratio a_k
 * that itself shrinks by the constant q = exp(-step^2 / h^2) per step, so
 *   g_(k+1) = g_k * a_k,   a_(k+1) = a_k * q
 * are two multiplications. The result is the same sum, not an approximation of
 * it: the error is double rounding (about 1e-15 over 41 steps) plus the dropped
 * tail beyond KERNEL_REACH bandwidths. Starting each observation at its first
 * point inside that reach also keeps g away from underflow, which would
 * otherwise zero the recurrence for good.
 */
export function kernelSums(samples: number[], gLo: number, step: number, h: number): number[] {
  const sums = new Array<number>(M + 1).fill(0);
  const reach = KERNEL_REACH * h;
  // Everything below is in BANDWIDTH units (u, zh), never data units squared:
  // `2 * h * h` overflows for values near 1e155 and underflows near 1e-162, which
  // made the first ratio NaN and the violin vanish at those scales.
  const u = step / h;
  const q = Math.exp(-u * u);
  for (const s of samples) {
    // A sample that is not a number has no grid point: its index would be NaN.
    if (!Number.isFinite(s)) continue;
    const kLo = Math.max(0, Math.ceil((s - reach - gLo) / step));
    const kHi = Math.min(M, Math.floor((s + reach - gLo) / step));
    if (kLo > kHi) continue;
    const zh = (gLo + step * kLo - s) / h;
    let g = Math.exp(-0.5 * zh * zh);
    let a = Math.exp((-u * (2 * zh + u)) / 2);
    for (let k = kLo; k <= kHi; k++) {
      sums[k] += g;
      g *= a;
      a *= q;
    }
  }
  return sums;
}

/**
 * A kernel's weight below which it adds nothing to a sum whose largest term is 1: what a double
 * keeps of a value of order one is 1.1e-16, so the walk of `kernelSumsFar` stops a decade under it.
 */
const FAR_FLOOR = 1e-18;

/**
 * The kernel sums of a category that lies wholly beyond `KERNEL_REACH` bandwidths of the grid (a
 * pinned axis that clips it), as { sums, zmin } with the true sum at grid point k being
 * `sums[k] * exp(-zmin * zmin / 2)`, where zmin is the distance in bandwidths from the nearest
 * observation to the nearest grid point.
 *
 * The true values are real but tiny (e^-98 for a cluster 14 bandwidths off), and what a violin
 * draws is their proportions, so the common factor exp(-zmin^2 / 2) is taken out: the nearest term
 * is exactly 1 and nothing underflows, however far the category is. That also draws a category the
 * direct sum flushed to 0 (past ~38.6 bandwidths) as the shape it has.
 *
 * Each observation is entered at the grid point nearest it and walked outwards with the same
 * two-multiplication recurrence as `kernelSums`, stopping when its weight passes `FAR_FLOOR`. That
 * is three `Math.exp` per observation; the direct sum this replaced in that corner was 41.
 */
export function kernelSumsFar(
  samples: number[],
  gLo: number,
  step: number,
  h: number,
): { sums: number[]; zmin: number } {
  const sums = new Array<number>(M + 1).fill(0);
  const u = step / h;
  const q = Math.exp(-u * u);
  const nearest = (s: number): number => Math.min(M, Math.max(0, Math.round((s - gLo) / step)));
  const tAt = (s: number): number => (gLo + step * nearest(s) - s) / h;
  // A sample that is not a number has no grid point: `sums[NaN]` is a stray property, not a bin, and its
  // distance would make `zmin` NaN and every weight with it.
  const finite = samples.filter(Number.isFinite);
  let zmin = Infinity;
  for (const s of finite) zmin = Math.min(zmin, Math.abs(tAt(s)));
  for (const s of finite) {
    const k0 = nearest(s);
    const t = tAt(s);
    // 0.5 * (|t|^2 - zmin^2) as a product of a difference, which stays exact where the two are close.
    const w0 = Math.exp(-0.5 * (Math.abs(t) - zmin) * (Math.abs(t) + zmin));
    sums[k0] += w0;
    let w = w0;
    let ra = Math.exp(-u * t - (u * u) / 2);
    for (let k = k0 + 1; k <= M; k++) {
      w *= ra;
      if (w < FAR_FLOOR) break;
      sums[k] += w;
      ra *= q;
    }
    w = w0;
    ra = Math.exp(u * t - (u * u) / 2);
    for (let k = k0 - 1; k >= 0; k--) {
      w *= ra;
      if (w < FAR_FLOOR) break;
      sums[k] += w;
      ra *= q;
    }
  }
  return { sums, zmin };
}

/** The same sums by direct evaluation: the parity oracle (41 `Math.exp` per observation). */
export function kernelSumsExact(samples: number[], gLo: number, step: number, h: number): number[] {
  const sums = new Array<number>(M + 1).fill(0);
  for (let k = 0; k <= M; k++) {
    const y = gLo + step * k;
    for (const s of samples) sums[k] += Math.exp(-0.5 * ((y - s) / h) ** 2);
  }
  return sums;
}

/**
 * The population standard deviation. The sum of squared deviations is formed in data units
 * squared, which is Infinity for values past ~1e154 and 0 below ~1e-162 (a bandwidth of
 * Infinity, or none at all), so outside that range the deviations are first divided by the
 * largest one. Inside it the plain form runs, so every ordinary chart is bit-for-bit unchanged.
 * Below 1e-102 the rescale is reachable only through a pinned axis (the default axis collapses there
 * and no violin is drawn): data at 1e-200 on a pinned axis needs it, or the deviation reads 0 and the
 * bandwidth is the axis's alone, far too narrow.
 */
function stdDev(samples: number[]): number {
  const mean = samples.reduce((a, b) => a + b, 0) / samples.length;
  let big = 0;
  for (const v of samples) big = Math.max(big, Math.abs(v - mean));
  if (big === 0 || (big > 1e-150 && big < 1e150))
    return Math.sqrt(samples.reduce((a, b) => a + (b - mean) ** 2, 0) / samples.length);
  return big * Math.sqrt(samples.reduce((a, b) => a + ((b - mean) / big) ** 2, 0) / samples.length);
}

/**
 * The density curve of one category's observations on a fixed M+1 grid across
 * its own support (clamped to the axis), plus the tallest density for scaling.
 * `null` when the window collapses (see the guards below).
 */
function kdeLevels(
  samples: number[],
  sorted: ArrayLike<number>,
  vmin: number,
  vmax: number,
): { levels: { y: number; d: number }[]; maxD: number } | null {
  const sd = stdDev(samples);
  // Silverman's rule-of-thumb bandwidth. A category whose observations are all
  // equal has sd 0, and the axis floor below is then the whole bandwidth — a
  // spike a sixtieth of the axis tall, whatever the unit. There was a fallback
  // here, `|| 1`, in DATA UNITS: it set the bandwidth to ~0.8 for any constant
  // category, which covers the whole axis once that spans a few units or less, so
  // a category with zero spread was drawn as a rectangle across the full plot —
  // the widest-looking distribution on the chart (y 8..282 on a 0.40-0.60 axis,
  // against 140..150 for the same data x100).
  const h = Math.max((vmax - vmin) / 60, 1.06 * sd * Math.pow(samples.length, -0.2));
  const lo = sorted[0];
  const hi = sorted[sorted.length - 1];

  // Evaluate the KDE across THIS category's own support (clamped to the axis).
  // Sampling the chart-wide range and skipping points outside the category
  // silently dropped any category whose spread was small relative to the whole
  // range — fewer than 2 of the M+1 grid points landed in it, so it rendered
  // no violin and no median tick at all despite having valid observations.
  const gLo = Math.max(vmin, lo - h);
  const gHi = Math.min(vmax, hi + h);
  /* v8 ignore next -- unreachable: valueScale guarantees vmax > vmin and h > 0, so the window never collapses */
  if (!(gHi > gLo)) return null;
  const step = (gHi - gLo) / M;
  let sums = kernelSums(samples, gLo, step, h);
  // Only reachable when every observation lies more than KERNEL_REACH bandwidths
  // outside the axis window (a pinned axis that clips the whole category): the
  // truncated sums are all zero where the true ones are merely tiny. Their
  // proportions are what is drawn, and `kernelSumsFar` returns exactly those.
  if (!sums.some((v) => v > 0)) sums = kernelSumsFar(samples, gLo, step, h).sums;
  const levels: { y: number; d: number }[] = [];
  let maxD = 0;
  for (let k = 0; k <= M; k++) {
    // The raw kernel sum, not the density: dividing by n * h * sqrt(2 * pi) only rescales
    // the curve, and a violin is drawn as d / maxD. In data units h is as small as 1e-300 on a
    // PINNED axis (the default axis collapses below ~1e-102 and draws no violin at all, see
    // `violin-extreme-magnitude.test.ts`) or as large as 1e300, and that division overflowed or
    // flushed the whole curve to 0.
    const d = sums[k];
    levels.push({ y: gLo + step * k, d });
    if (d > maxD) maxD = d;
  }
  /* v8 ignore next -- unreachable: the loop always fills M+1 levels and a Gaussian KDE sum is > 0 */
  if (levels.length < 2 || maxD <= 0) return null;
  return { levels, maxD };
}

/**
 * Violin chart: a mirrored kernel-density shape per category, from raw samples
 * (every datasheet row is an observation, like the boxplot's raw mode). Shows
 * the full distribution, not just the five-number summary. The body is a
 * filled polygon — solid in SVG/pptx, outline-only in the live add-in (no
 * freeform fills there).
 */
export function layoutViolin(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  // Each category's observations get read repeatedly — the KDE loop, the flattened
  // allSamples, and both anchor builders below all ask for the same column. Memoize
  // per category so the series scan (map + filter over every row) runs once each.
  const sampleCache = new Map<number, number[]>();
  const samplesOf = (c: number): number[] => {
    let s = sampleCache.get(c);
    if (!s) {
      s = data.series.map((ser) => ser.values[c]).filter((v): v is number => v != null);
      sampleCache.set(c, s);
    }
    return s;
  };
  const allSamples = data.categories.flatMap((_, c) => samplesOf(c));
  const fmt = resolveFormat(allSamples, cfg.numberFormat);
  void fmt;

  const dataMin = minOf(allSamples.length ? allSamples : [0]);
  const dataMax = maxOf(allSamples.length ? allSamples : [1]);
  // A function of the frame, because the value-axis column is sized from the ticks
  // it prints (see `computeFrame`). No forced zero: a distribution's domain is its
  // data range.
  const scaleOf = (f: Frame) =>
    valueScale(f, dataMin, dataMax, cfg.scale, undefined, undefined, false, tickStepFloor(cfg.numberFormat));
  const { frame } = computeFrame(cfg, style, { ...decor, seriesLabels: false }, [], scaleOf);
  const scale = scaleOf(frame);
  const slotLen = frame.w / Math.max(1, n);
  const halfW = slotLen * 0.42;
  const centers = data.categories.map((_, c) => frame.x + slotLen * (c + 0.5));

  const nodes: SceneNode[] = chromeNodes(cfg, style, { ...decor, seriesLabels: false }, frame, centers, scale);
  const vmin = scale.min;
  const vmax = scale.max;

  data.categories.forEach((_, c) => {
    const samples = samplesOf(c);
    // One reading is drawn as equal readings are: a thin body at its value, so a chart of one row still shows its numbers.
    if (!samples.length) return;
    const sorted = Float64Array.from(samples).sort();
    const kde = kdeLevels(samples, sorted, vmin, vmax);
    if (!kde) return;
    const { levels, maxD } = kde;

    const cxc = centers[c];
    const points: { x: number; y: number }[] = [];
    for (const lv of levels) points.push({ x: cxc + (lv.d / maxD) * halfW, y: scale.toY(lv.y) });
    for (let k = levels.length - 1; k >= 0; k--)
      points.push({ x: cxc - (levels[k].d / maxD) * halfW, y: scale.toY(levels[k].y) });

    const color = seriesColor(
      style,
      c,
      data.series.find((s) => s.colors?.[c])?.colors?.[c] ?? data.series.find((s) => s.color)?.color,
    );
    nodes.push({
      kind: "polygon",
      /**
       * THINNED, because on the add-in every edge of this outline is a SHAPE.
       *
       * `M` is a fixed 41-level KDE grid, mirrored to 82 points, and Office.js
       * has no freeform fill — it draws a polygon as one line per edge. Three
       * bodies came to 246 of this chart's 259 office shapes, which made the
       * violin the heaviest thing in the shipped deck, and most of those points
       * sit in the TAILS where consecutive samples land on top of one another
       * and each still costs a shape.
       *
       * A quarter of a point is sub-pixel at any size this is read at, and it
       * takes 246 points to 46. The grid stays at 41: that is what makes the
       * curve smooth where it BENDS. This drops only the samples that were never
       * distinguishable from the line through their own neighbours.
       */
      points: thinOutline(points, 0.25),
      fill: lerpColor(style.background, color, 0.32),
      stroke: color,
      strokeWidth: 1,
      name: `violin-${c}`,
    });
    // Median tick.
    const med = quantile(sorted, 0.5);
    nodes.push({
      kind: "line",
      x1: cxc - halfW * 0.35,
      y1: scale.toY(med),
      x2: cxc + halfW * 0.35,
      y2: scale.toY(med),
      stroke: style.text,
      strokeWidth: 1.75,
      name: `median-${c}`,
    });
  });

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => halfW * 2),
      // A category with no observations must NOT stand in value 0: this scale
      // is data-driven (no forced zero), so toY(0) can be hundreds of points
      // below the frame and would take any callout on that category with it.
      // Anchor an empty category on the plot floor instead.
      columnTop: data.categories.map((_, c) => {
        const s = samplesOf(c);
        return s.length ? scale.toY(maxOf(s)) : frame.y + frame.h;
      }),
      columnValue: data.categories.map((_, c) => {
        const s = samplesOf(c);
        return s.length
          ? quantile(
              s.slice().sort((a, b) => a - b),
              0.5,
            )
          : 0;
      }),
      // The 0 above is the empty category's stand-in, not a median: averaged in,
      // it dragged the mean line down and an arrow to the category printed "-100%".
      columnHasData: data.categories.map((_, c) => samplesOf(c).length > 0),
      baselineY: frame.y + frame.h,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: scale.toY,
    },
  };
}
