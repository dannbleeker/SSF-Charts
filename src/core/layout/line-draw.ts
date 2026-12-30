/**
 * What the line and area layouts share, upright and sideways: the slab arithmetic of a filled band, the spline, the
 * ribbon, the stacked area, the forecast divider and the series loop. Everything takes `sideways` and is written in
 * terms of a position ALONG the category axis and one ACROSS it (the value axis).
 */
import type { ChartConfig, ChartData, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import type { SceneNode } from "../scene";
import { valueLabelFormat } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { lerpColor, flatOver } from "../color";
import { seriesColor } from "../style";
import { checkNodeBudget } from "../node-budget";
import { drawsLogAxis, markInFrame, type Frame } from "./frame";
import { columnHasData } from "./totals";
import { segmentOrder } from "./segment-order";

/**
 * Slab count for a filled area/ribbon segment. Office.js has no polygon fill, so a segment is tiled with thin rects,
 * and every rect is a shape, the unit of cost in PowerPoint. About 4px per slab (a finer staircase is not visible),
 * at most 24, and no more than the segment's rise needs. A stepped segment has a flat top and needs no tiling.
 */
export function slabSteps(spanPx: number, stepped?: "before" | "after" | "center", risePx = Infinity): number {
  if (stepped) return stepped === "center" ? 2 : 1;
  const bySpan = Math.max(2, Math.min(24, Math.ceil(Math.abs(spanPx) / 4)));
  // Without a rise the span rule decides alone.
  if (!Number.isFinite(risePx)) return bySpan;
  /**
   * The staircase error of a straight edge is `slope * slabWidth / 2`; with `steps = rise / 2` that is 1pt whatever
   * the span and slope. Where `bySpan` caps first (a steep edge, 24 slabs) the error is larger.
   */
  const byRise = Math.max(1, Math.ceil(Math.abs(risePx) / 2));
  // The span rule stays the ceiling, so a segment never gains a slab.
  return Math.min(bySpan, byRise);
}

// Band low/high rows shade an uncertainty ribbon instead of drawing lines.
export const BAND_LOW = /^band\s*low$/i;
export const BAND_HIGH = /^band\s*high$/i;
/** Either bound of a value band. */
export const BAND_ROW = /^band\s*(low|high)$/i;
const isBandRow = (s: Series) => BAND_LOW.test(s.name.trim()) || BAND_HIGH.test(s.name.trim());

/**
 * Split a `Band low` / `Band high` pair out of the series list: they shade a ribbon and never draw as lines. One edge
 * alone draws nothing, so it is taken out and not returned. The input comes back untouched when there is no band row.
 */
export function splitBandRows(raw: ChartData): {
  data: ChartData;
  bandLow?: (number | null)[];
  bandHigh?: (number | null)[];
} {
  const bandLow = raw.series.find((s) => BAND_LOW.test(s.name.trim()))?.values;
  const bandHigh = raw.series.find((s) => BAND_HIGH.test(s.name.trim()))?.values;
  if (!bandLow && !bandHigh) return { data: raw };
  const data = { ...raw, series: raw.series.filter((s) => !isBandRow(s)) };
  return bandLow && bandHigh ? { data, bandLow, bandHigh } : { data };
}

/**
 * Per category, whether `columnValue` (the first series' value) is a measurement or a blank, so a mean `valueLines`
 * entry does not count a blank category as a zero.
 */
export const firstSeriesHasData = (data: ChartData): boolean[] =>
  data.categories.map((_, c) => columnHasData(data.series.slice(0, 1), c));

/**
 * Levels for series that each stand on the baseline: a series' level is its own value. Indexed by the config's series
 * list, band rows included, because that is the list a decoration's series index was written against. NaN where the series
 * has no value, or is a band row that is not drawn (one edge alone, or a chart with no `ribbon`): there is no mark to
 * point at.
 */
export const ownValueLevels = (data: ChartData, ribbon = true): number[][] => {
  const { bandLow, bandHigh } = splitBandRows(data);
  const hidden = ribbon && bandLow && bandHigh ? () => false : isBandRow;
  return data.categories.map((_, c) => data.series.map((s) => (hidden(s) ? NaN : (s.values[c] ?? NaN))));
};

/**
 * The same spline for points that do not stand evenly along the category axis, as dates do not, or null where they do.
 * The uniform one above takes its direction at a point from the two neighbours whatever their distance, and runs
 * backwards in time beside a long gap. Here the category place goes straight from point to point and the value takes its
 * slope by the distance.
 */
function unevenSpline(run: Pt[], sideways: boolean): ((i: number, t: number) => Pt) | null {
  const along = run.map((p) => (sideways ? p.y : p.x));
  const value = run.map((p) => (sideways ? p.x : p.y));
  if (along.every((a, i) => i < 2 || Math.abs(a - 2 * along[i - 1] + along[i - 2]) < 0.01)) return null;
  const slope = along.map((_, i) => {
    const [a, b] = [Math.max(0, i - 1), Math.min(run.length - 1, i + 1)];
    return along[b] === along[a] ? 0 : (value[b] - value[a]) / (along[b] - along[a]);
  });
  return (i, t) => {
    const h = along[i + 1] - along[i];
    const [t2, t3] = [t * t, t * t * t];
    const a = along[i] + h * t;
    const v =
      (2 * t3 - 3 * t2 + 1) * value[i] +
      (t3 - 2 * t2 + t) * h * slope[i] +
      (3 * t2 - 2 * t3) * value[i + 1] +
      (t3 - t2) * h * slope[i + 1];
    return atPlot(sideways, a, v);
  };
}

/**
 * A Catmull-Rom spline through a series' points, as line segments. Nulls break the line: the points are split into
 * runs, each sampled `steps` times per segment. The maths is symmetric in x and y, so a horizontal chart reuses it
 * with (value, category) points; `sideways` says which of the two is the category axis. `c` is the category index the segment ENDS at (it decides the forecast); `k` numbers
 * the samples within a segment so every node gets its own name.
 */
export function splineSegments(
  pts: ({ x: number; y: number; c: number } | null)[],
  steps = 16,
  sideways = false,
): { x1: number; y1: number; x2: number; y2: number; c: number; k: number }[] {
  const runs: { x: number; y: number; c: number }[][] = [];
  let cur: { x: number; y: number; c: number }[] = [];
  for (const p of pts) {
    if (p) cur.push(p);
    else if (cur.length) {
      runs.push(cur);
      cur = [];
    }
  }
  if (cur.length) runs.push(cur);
  const out: { x1: number; y1: number; x2: number; y2: number; c: number; k: number }[] = [];
  for (const run of runs) {
    /**
     * The curve may not leave the box its own points span. A Catmull-Rom spline overshoots next to a spike, which
     * would draw a value the data never held (below zero, above the maximum), possibly off the chart. Clamped to the
     * extent of the run's knots; where the spline stays inside, nothing moves.
     */
    const span = {
      x0: minOf(run.map((p) => p.x)),
      x1: maxOf(run.map((p) => p.x)),
      y0: minOf(run.map((p) => p.y)),
      y1: maxOf(run.map((p) => p.y)),
    };
    const uneven = unevenSpline(run, sideways);
    for (let i = 0; i < run.length - 1; i++) {
      const p0 = run[Math.max(0, i - 1)];
      const p1 = run[i];
      const p2 = run[i + 1];
      const p3 = run[Math.min(run.length - 1, i + 2)];
      let pp = { x: p1.x, y: p1.y };
      for (let k = 1; k <= steps; k++) {
        const t = k / steps;
        const t2 = t * t;
        const t3 = t2 * t;
        const sx =
          0.5 *
          (2 * p1.x +
            (-p0.x + p2.x) * t +
            (2 * p0.x - 5 * p1.x + 4 * p2.x - p3.x) * t2 +
            (-p0.x + 3 * p1.x - 3 * p2.x + p3.x) * t3);
        const sy =
          0.5 *
          (2 * p1.y +
            (-p0.y + p2.y) * t +
            (2 * p0.y - 5 * p1.y + 4 * p2.y - p3.y) * t2 +
            (-p0.y + 3 * p1.y - 3 * p2.y + p3.y) * t3);
        const at = uneven ? uneven(i, t) : { x: sx, y: sy };
        const cx = Math.max(span.x0, Math.min(span.x1, at.x));
        const cy = Math.max(span.y0, Math.min(span.y1, at.y));
        out.push({ x1: pp.x, y1: pp.y, x2: cx, y2: cy, c: p2.c, k });
        pp = { x: cx, y: cy };
      }
    }
  }
  return out;
}

/**
 * What a line or area chart is made of, read off the config before there is a frame:
 * the series it draws (band rows taken out), its value range and its number format.
 * The same for the upright and the sideways layout.
 */
export interface LineShape {
  /** The data as the plot draws it: `Band low` / `Band high` rows are not series. */
  data: ChartData;
  bandLow?: (number | null)[];
  bandHigh?: (number | null)[];
  /**
   * The config as the chrome sees it: band rows are not drawn, so anything that
   * indexes series positionally (the legend, the names) must index THIS list, not
   * the raw one. Untouched when there is no band row.
   */
  drawn: ChartConfig;
  n: number;
  area: boolean;
  /** Every plotted value, the two edges of a drawn band included. */
  all: number[];
  /** Per-category positive and negative stack totals (an area stacks). */
  stackedPos: number[];
  stackedNeg: number[];
  dataMin: number;
  dataMax: number;
  fmt: NumberFormat;
}

export function lineShape(cfg: ChartConfig): LineShape {
  const { data, bandLow, bandHigh } = splitBandRows(cfg.data);
  const area = cfg.kind === "area";
  const all = [
    ...data.series.flatMap((s) => s.values.filter((v): v is number => v != null)),
    ...(bandLow ?? []).filter((v): v is number => v != null),
    ...(bandHigh ?? []).filter((v): v is number => v != null),
  ];
  // Area charts stack (positives above zero, negatives below); lines share one scale.
  const stackedPos = data.categories.map((_, c) => data.series.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0));
  const stackedNeg = data.categories.map((_, c) => data.series.reduce((a, s) => a + Math.min(0, s.values[c] ?? 0), 0));
  return {
    data,
    bandLow,
    bandHigh,
    drawn: data === cfg.data ? cfg : { ...cfg, data },
    n: data.categories.length,
    area,
    all,
    stackedPos,
    stackedNeg,
    dataMax: area ? maxOf(stackedPos, 0) : maxOf(all, 0),
    dataMin: area ? minOf(stackedNeg, 0) : minOf(all, 0),
    fmt: valueLabelFormat(all, cfg.numberFormat, drawsLogAxis(cfg)),
  };
}

/**
 * Where a position along the category axis and one across it (the value axis) land on
 * the canvas: category along x and value along y upright, the other way round sideways.
 */
const atPlot = (sideways: boolean, along: number, across: number): { x: number; y: number } =>
  sideways ? { x: across, y: along } : { x: along, y: across };

/**
 * One slab of a filled band: a thin rect at `along` the category axis, `size` wide
 * there (a half point longer, so neighbours overlap rather than leave hairline gaps),
 * spanning the two edges `a` and `b` on the value axis.
 */
function slabNode(
  sideways: boolean,
  along: number,
  size: number,
  a: number,
  b: number,
  fill: string,
  name: string,
): SceneNode {
  const lo = Math.min(a, b);
  const extent = Math.abs(b - a);
  return sideways
    ? { kind: "rect", x: lo, y: along, w: extent, h: size + 0.5, fill, name }
    : { kind: "rect", x: along, y: lo, w: size + 0.5, h: extent, fill, name };
}

/** What a ribbon needs to run where the lines run. */
export interface RibbonDraw {
  centers: number[];
  /** A value's place along the value axis. */
  pos: (v: number) => number;
  /** Null for a value the axis has no place for. */
  plottable: (v: number | null | undefined) => number | null;
  sideways: boolean;
  decor: Decorations;
}

/** Where a series' line stands on the value axis at `along` the category axis, or null where it does not run. */
function lineAt(d: RibbonDraw, values: (number | null)[]): { at: (along: number) => number | null; risers: number[] } {
  const pts = values.map((v, c) => {
    const pv = d.plottable(v);
    return pv == null ? null : { ...atPlot(d.sideways, d.centers[c], d.pos(pv)), c };
  });
  const strokes = seriesStrokes(pts, d.decor, d.sideways, 16).map((k) =>
    d.sideways ? { a0: k.y1, v0: k.x1, a1: k.y2, v1: k.x2 } : { a0: k.x1, v0: k.y1, a1: k.x2, v1: k.y2 },
  );
  // The riser of a staircase has no length along the axis, and so no value to give.
  const runs = strokes.filter((k) => k.a1 !== k.a0).sort((p, q) => p.a0 - q.a0);
  const at = (along: number) => {
    let lo = 0;
    let hi = runs.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (Math.max(runs[mid].a0, runs[mid].a1) < along) lo = mid + 1;
      else hi = mid;
    }
    const k = runs[lo];
    if (!k || Math.min(k.a0, k.a1) > along) return null;
    return k.v0 + ((k.v1 - k.v0) * (along - k.a0)) / (k.a1 - k.a0);
  };
  return { at, risers: strokes.filter((k) => k.a1 === k.a0).map((k) => k.a0) };
}

/** A filled band between the lines of two value arrays, tiled with thin rects along the CATEGORY axis. */
function ribbonNodes(
  d: RibbonDraw,
  lows: (number | null)[],
  highs: (number | null)[],
  fill: string,
  name: string,
  held: number,
): SceneNode[] {
  const { centers, sideways, decor } = d;
  const lines = [lineAt(d, lows), lineAt(d, highs)];
  const [low, high] = [lines[0].at, lines[1].at];
  const stepped = decor.stepped;
  const out: SceneNode[] = [];
  // Where either line jumps, in order, and the first jump not yet passed: one walk for all the categories.
  const risers = stepped === "center" ? lines.flatMap((l) => l.risers).sort((p, q) => p - q) : [];
  let passed = 0;
  for (let c = 0; c < centers.length - 1; c++) {
    checkNodeBudget(held + out.length, out);
    const span = centers[c + 1] - centers[c];
    const ends = [centers[c], centers[c + 1]].flatMap((at) => [low(at), high(at)]);
    // Pixels, not values: a value delta says nothing about how far the edge travels. A curve can rise and fall
    // between its ends, so it takes the span's count.
    const known = ends.every((v) => v != null) && !decor.smooth;
    const rise = known ? Math.max(Math.abs(ends[2]! - ends[0]!), Math.abs(ends[3]! - ends[1]!)) : Infinity;
    // A "center" step bridged over a gap jumps half way between its points, which need not be half way between two
    // categories: the slabs are cut where the lines jump.
    const [from, to] = [centers[c], centers[c + 1]];
    const jumps: number[] = [];
    while (risers[passed] <= from + 0.01) passed++;
    for (let r = passed; risers[r] < to - 0.01; r++) jumps.push(risers[r]);
    const cuts = [from, ...jumps, to];
    let k = 0;
    for (let i = 1; i < cuts.length; i++) {
      const piece = cuts[i] - cuts[i - 1];
      // Both lines jump at one place on an even axis: nothing is left between the two.
      if (piece < 0.01) continue;
      const steps = jumps.length ? 1 : slabSteps(span, stepped, rise);
      const w = piece / steps;
      for (let j = 0; j < steps; j++, k++) {
        const at = cuts[i - 1] + (j + 0.5) * w;
        const [hi, lo] = [high(at), low(at)];
        if (hi != null && lo != null)
          out.push(slabNode(sideways, cuts[i - 1] + j * w, w, hi, lo, fill, `${name}-${c}-${k}`));
      }
    }
  }
  return out;
}

/**
 * The shaded ribbons of a line chart: the confidence band from `Band low` / `Band high`
 * rows, and the plan-vs-actual gap between two named series (`fillBetween`). Neither is
 * drawn on an area chart.
 */
export function ribbonsOf(
  shape: LineShape,
  style: ChartStyle,
  decor: Decorations,
  ribbon: RibbonDraw,
  held = 0,
): SceneNode[] {
  const { data, bandLow, bandHigh, area } = shape;
  if (area) return [];
  const out: SceneNode[] = [];
  if (bandLow && bandHigh)
    pushAll(
      out,
      ribbonNodes(
        ribbon,
        bandLow,
        bandHigh,
        lerpColor(style.background, flatOver(seriesColor(style, 0, data.series[0]?.color), style.background), 0.18),
        "band-ribbon",
        held,
      ),
    );
  if (decor.fillBetween) {
    const [ai, bi] = decor.fillBetween;
    const sa = data.series[ai]?.values;
    const sb = data.series[bi]?.values;
    if (sa && sb)
      pushAll(
        out,
        ribbonNodes(
          ribbon,
          sa,
          sb,
          lerpColor(style.background, flatOver(seriesColor(style, ai, data.series[ai]?.color), style.background), 0.22),
          "fill-between",
          held + out.length,
        ),
      );
  }
  return out;
}

/** The two edges of every series' band somewhere between two categories. */
type Edges = [lower: number, upper: number][];

/** The stack of `values` in the order and with the signs of `by`: a series that is negative there stands under zero. */
function stackOf(shape: LineShape, values: number[], by = values): Edges {
  const edges: Edges = values.map(() => [0, 0]);
  let up = 0;
  let down = 0;
  const column = by.map((v) => ({ values: [v] }));
  for (const si of segmentOrder(shape.drawn.segmentOrder, column, 0)) {
    const v = values[si];
    if (by[si] < 0) edges[si] = [(down += Math.min(0, v)), down - Math.min(0, v)];
    else edges[si] = [up, (up += Math.max(0, v))];
  }
  return edges;
}

/** A stretch between two categories in which no series changes its sign or its place in the stack, as shares `t0` to `t1` of the way. */
interface Stretch {
  t0: number;
  t1: number;
  from: Edges;
  to: Edges;
}

/**
 * The stretches from category `c` to the next. A series that crosses zero on the way leaves the stack above the line
 * and joins the one under it there, so the interval is cut where it does. Without the cut its band would run from
 * above zero to under it beside itself, on both sides of the line at once. Two series that change places in an order by value do it
 * where their values meet, so it is cut there too: ranked at its two ends, they would run through each other. One at a time: a chart over its budget
 * stops between two.
 */
function* stretchesOf(shape: LineShape, c: number, span: number): Generator<Stretch> {
  const ends = shape.data.series.map((s) => [s.values[c] ?? 0, s.values[c + 1] ?? 0] as const);
  const crossings = ends.filter(([v0, v1]) => v0 * v1 < 0).map(([v0, v1]) => v0 / (v0 - v1));
  const order = shape.drawn.segmentOrder;
  if (order === "ascending" || order === "descending")
    ends.forEach(([a0, a1], i) => {
      for (const [b0, b1] of ends.slice(i + 1))
        if ((a0 - b0) * (a1 - b1) < 0) crossings.push((a0 - b0) / (a0 - b0 - a1 + b1));
    });
  crossings.sort((a, b) => a - b);
  // Two cuts closer than half a point are one: nothing could be drawn between them.
  const apart = 0.5 / Math.max(1, Math.abs(span));
  const cuts = [0];
  for (const t of crossings) if (t - cuts[cuts.length - 1] > apart && 1 - t > apart) cuts.push(t);
  cuts.push(1);
  const at = (t: number) => ends.map(([v0, v1]) => (t === 0 ? v0 : t === 1 ? v1 : v0 + (v1 - v0) * t));
  for (let i = 1; i < cuts.length; i++) {
    const [t0, t1] = [cuts[i - 1], cuts[i]];
    const by = at((t0 + t1) / 2);
    yield { t0, t1, from: stackOf(shape, at(t0), by), to: stackOf(shape, at(t1), by) };
  }
}

/** The stack at category `c` by the values it holds, which is what a stepped area draws. */
const edgesAt = (shape: LineShape, c: number): Edges =>
  stackOf(
    shape,
    shape.data.series.map((s) => s.values[c] ?? 0),
  );

/** One stacked-area series' band boundaries per category, in value units, and where the stack reaches after it. */
interface AreaBand {
  lower: number[];
  upper: number[];
  /** The band's far edge from zero. */
  reach: number[];
}

/**
 * The bands of a stacked area at each category, for what is placed by them (names, arrows, callouts), and `top`, the top of
 * each category's stack. Read off the stretch that arrives there (the first category: the one that leaves it), because the values
 * at the category do not say it all: two that are equal there keep the places they came with, and a zero the side it came from.
 */
export function areaBands(
  shape: LineShape,
  d: { centers: number[]; stepped: Decorations["stepped"] },
): { bands: AreaBand[]; top: number[] } {
  const { n } = shape;
  const bands: AreaBand[] = shape.data.series.map(() => ({ lower: [], upper: [], reach: [] }));
  const top: number[] = shape.data.categories.map(() => 0);
  for (let c = 0; c < n; c++) {
    let edges = edgesAt(shape, c);
    if (!d.stepped && n > 1) {
      const from = Math.max(0, c - 1);
      for (const stretch of stretchesOf(shape, from, d.centers[from + 1] - d.centers[from])) {
        edges = c ? stretch.to : stretch.from;
        if (!c) break;
      }
    }
    edges.forEach(([lo, up], si) => {
      bands[si].lower[c] = lo;
      bands[si].upper[c] = up;
      bands[si].reach[c] = lo < 0 ? lo : up;
      top[c] = Math.max(top[c], up);
    });
  }
  return { bands, top };
}

/**
 * The slabs of a stacked area, series by series, so later series sit on top. `pos` maps a value to its place along
 * the value axis. Every band of a stretch is cut into the same slabs: with a count each, the staircases of two
 * neighbours would not meet, and the background would show between them.
 */
export function areaSlabNodes(
  shape: LineShape,
  d: {
    centers: number[];
    /** How much of the category axis one category has. */
    slot: number;
    pos: (v: number) => number;
    sideways: boolean;
    stepped: Decorations["stepped"];
  },
  fillOf: (si: number) => string,
  held = 0,
): SceneNode[][] {
  const { n } = shape;
  const { centers, pos, sideways, stepped } = d;
  const { series } = shape.data;
  const out: SceneNode[][] = series.map(() => []);
  // A series with no value at all draws no slabs.
  const drawn = series.map((s) => s.values.some((v) => v != null));
  const fills = series.map((_, si) => fillOf(si));
  const each = drawn.filter(Boolean).length;
  let count = 0;
  for (let c = 0; c < n - 1; c++) {
    const span = centers[c + 1] - centers[c];
    // A stepped area holds its value, so it crosses nothing on the way.
    const stretches = stepped
      ? [{ t0: 0, t1: 1, from: edgesAt(shape, c), to: edgesAt(shape, c + 1) }]
      : stretchesOf(shape, c, span);
    let k = 0;
    for (const { t0, t1, from, to } of stretches) {
      const px = (edges: Edges) => edges.map(([lo, up]) => [pos(lo), pos(up)] as const);
      const [a, b] = [px(from), px(to)];
      const rise = maxOf(
        a.flatMap(([lo, up], si) => [Math.abs(b[si][0] - lo), Math.abs(b[si][1] - up)]),
        0,
      );
      const steps = slabSteps(span * (t1 - t0), stepped, rise);
      const w = (span * (t1 - t0)) / steps;
      for (let i = 0; i < steps; i++, k++) {
        checkNodeBudget(held + (count += each), out[0]);
        const t = heldAt(stepped, (i + 0.5) / steps);
        const x = centers[c] + span * t0 + i * w;
        for (let si = 0; si < series.length; si++) {
          if (!drawn[si]) continue;
          const lo = a[si][0] + (b[si][0] - a[si][0]) * t;
          const up = a[si][1] + (b[si][1] - a[si][1]) * t;
          out[si].push(slabNode(sideways, x, w, up, lo, fills[si], `area-${si}-${c}-${k}`));
        }
      }
    }
  }
  // A value no interval shows is held for half a category, or it would be drawn nowhere: the last one of "after", the first of
  // "before", and the only one of a chart with a single category.
  const c = n === 1 || stepped === "before" ? 0 : stepped === "after" ? n - 1 : -1;
  if (c >= 0 && n) {
    const w = d.slot / 2;
    const first = n > 1 && c === 0;
    const k = first ? 1 : 0;
    const at = centers[c] - (n === 1 ? w / 2 : first ? w : 0);
    edgesAt(shape, c).forEach(([lo, up], si) => {
      const slab = slabNode(sideways, at, w, pos(up), pos(lo), fills[si], `area-${si}-${c}-${k}`);
      if (drawn[si]) out[si].splice(first ? 0 : out[si].length, 0, slab);
    });
  }
  return out;
}

/** Where between its two values a slab stands: a stepped area holds the left one ("after"), the right ("before") or each for half. */
function heldAt(stepped: Decorations["stepped"], t: number): number {
  if (!stepped) return t;
  return stepped === "after" || (stepped === "center" && t < 0.5) ? 0 : 1;
}

/**
 * The actuals/forecast divider: a rule across the plot at the boundary between
 * categories `fc - 1` and `fc`, or null where there is no boundary to mark. A vertical
 * rule upright, a horizontal one sideways, where the categories run down the side.
 */
export function forecastDivider(
  d: { sideways: boolean; frame: Frame; centers: number[] },
  fc: number | undefined,
  style: ChartStyle,
  n: number,
): SceneNode | null {
  if (fc == null || fc <= 0 || fc >= n) return null;
  const { sideways, frame, centers } = d;
  const mid = centers[fc - 1] + (centers[fc] - centers[fc - 1]) / 2;
  return {
    kind: "line",
    x1: sideways ? frame.x : mid,
    y1: sideways ? mid : frame.y,
    x2: sideways ? frame.x + frame.w : mid,
    y2: sideways ? mid : frame.y + frame.h,
    stroke: style.gridline,
    strokeWidth: 1,
    dash: [2, 3],
    name: "forecast-divider",
  };
}

type Pt = { x: number; y: number };

/**
 * The strokes that join `p` to `pt`: one straight segment, or the staircase a stepped
 * series draws instead. "after" holds the VALUE to the next category and jumps there,
 * "before" jumps first, "center" jumps half way — turned, not reinterpreted, when the
 * categories run down the side.
 */
function joinStrokes(
  p: Pt,
  pt: Pt,
  stepped: Decorations["stepped"],
  sideways: boolean,
): { a: Pt; b: Pt; suffix: string }[] {
  const cat = (q: Pt) => (sideways ? q.y : q.x);
  const val = (q: Pt) => (sideways ? q.x : q.y);
  const seg = (a: Pt, b: Pt, suffix: string) => ({ a, b, suffix });
  if (stepped === "after") {
    const m = atPlot(sideways, cat(pt), val(p));
    return [seg(p, m, "a"), seg(m, pt, "b")];
  }
  if (stepped === "before") {
    const m = atPlot(sideways, cat(p), val(pt));
    return [seg(p, m, "a"), seg(m, pt, "b")];
  }
  if (stepped === "center") {
    const mid = (cat(p) + cat(pt)) / 2;
    const m1 = atPlot(sideways, mid, val(p));
    const m2 = atPlot(sideways, mid, val(pt));
    return [seg(p, m1, "a"), seg(m1, m2, "b"), seg(m2, pt, "c")];
  }
  return [seg(p, pt, "")];
}

/** One straight piece of a series' line, ending in category `c`; `suffix` tells the pieces of one category apart. */
type Stroke = { x1: number; y1: number; x2: number; y2: number; c: number; suffix: string };

/**
 * The line through a series' points, as it is drawn: a spline, a staircase or straight pieces, broken at a gap unless
 * gaps are bridged. The one answer to where a series runs between two categories, for the line and for the ribbons
 * beside it. `samples` is the spline's per segment.
 */
function seriesStrokes(
  pts: ({ x: number; y: number; c: number } | null)[],
  decor: Decorations,
  sideways: boolean,
  samples: number,
): Stroke[] {
  // Smooth curves are ignored when stepped is set (the shapes are mutually exclusive).
  if (decor.smooth && !decor.stepped)
    return splineSegments(pts, samples, sideways).map((s) => ({ ...s, suffix: `-s${s.k}` }));
  const out: Stroke[] = [];
  let prev: Pt | null = null;
  pts.forEach((pt) => {
    if (!pt) {
      // Bridge gaps: keep the previous point so the next value connects across the missing categories.
      if (!decor.bridgeGaps) prev = null;
      return;
    }
    if (prev)
      for (const { a, b, suffix } of joinStrokes(prev, pt, decor.stepped, sideways))
        out.push({ x1: a.x, y1: a.y, x2: b.x, y2: b.y, c: pt.c, suffix });
    prev = pt;
  });
  return out;
}

/** What `drawLineSeries` needs to know about the chart it draws into. */
export interface LineSeriesDraw {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  nodes: SceneNode[];
  sideways: boolean;
  n: number;
  /** Where value `v` of category `c` is plotted, or null for a value the axis has no place for (a gap). */
  pointAt: (v: number | null | undefined, c: number) => Pt | null;
  /** The label of a point, drawn where `decor.segmentLabels` is on, or null where there is no room for one. */
  label: (
    s: Series,
    si: number,
    c: number,
    v: number,
    pt: Pt,
    cellColor: string | null | undefined,
  ) => SceneNode | null;
  /** Told of every point drawn, for what the layout publishes about the marks. */
  onPoint: (si: number, c: number, pt: Pt) => void;
}

/**
 * The most curve segments a smooth line may add to a scene, across all its series. Past it the samples per segment
 * fall away to one (a straight chord): a chart with that many points has no visible curve to lose.
 */
const SMOOTH_NODE_BUDGET = 24000;

/** Samples per spline segment for `points` points in all: 16, fewer when the chart is dense. */
export const smoothSteps = (points: number): number =>
  Math.max(1, Math.min(16, Math.floor(SMOOTH_NODE_BUDGET / Math.max(1, points))));

/**
 * Draws one line series: its segments (curved, stepped or straight), a marker at every
 * point and the point labels. Forecast points (from `decor.forecastFrom`) are dashed and
 * hollow, and a per-cell colour highlights a point with a larger marker.
 */
export function drawLineSeries(d: LineSeriesDraw, s: Series, si: number): void {
  const { cfg, style, decor, nodes, sideways, n } = d;
  checkNodeBudget(nodes.length, nodes);
  const fc = decor.forecastFrom;
  const color = seriesColor(style, si, s.color);
  const pts = s.values.map((v, c) => {
    const p = d.pointAt(v, c);
    return p && { ...p, c };
  });
  const smooth = !!decor.smooth && !decor.stepped;
  const strokes = seriesStrokes(pts, decor, sideways, smoothSteps(n * cfg.data.series.length));
  // A curve goes under every marker; straight pieces are drawn with the point they end in.
  const push = ({ x1, y1, x2, y2, c, suffix }: Stroke) => {
    checkNodeBudget(nodes.length, nodes);
    nodes.push({
      kind: "line",
      x1,
      y1,
      x2,
      y2,
      stroke: color,
      strokeWidth: 2,
      // A forecast drawn like measured data would read as fact.
      ...(fc != null && c >= fc ? { dash: [4, 3] } : {}),
      name: `line-${si}-${c}${suffix}`,
    });
  };
  if (smooth) strokes.forEach(push);
  // The straight pieces come in category order, so one walk hands each point its own.
  let next = 0;
  for (let c = 0; c < n; c++) {
    checkNodeBudget(nodes.length, nodes);
    const v = s.values[c];
    const pt = pts[c];
    if (v == null || pt == null) continue;
    const forecast = fc != null && c >= fc;
    d.onPoint(si, c, pt);
    while (!smooth && strokes[next]?.c === c) push(strokes[next++]);
    // Marker: a small square with a background ring so crossings stay legible; a per-cell colour makes it larger and
    // recoloured. A forecast marker is hollow: `fill: "none"`, not a background-coloured fill, which would show as a
    // patch on a slide of any other colour.
    const cellColor = s.colors?.[c];
    // Shrunk near the frame's edge, dropped below a point (see `markInFrame`).
    const r = markInFrame(cfg, pt.x, pt.y, cellColor ? 3.4 : 2.4);
    if (r > 0)
      nodes.push({
        kind: "rect",
        x: pt.x - r,
        y: pt.y - r,
        w: r * 2,
        h: r * 2,
        fill: forecast && !cellColor ? "none" : (cellColor ?? color),
        stroke: forecast && !cellColor ? color : style.background,
        strokeWidth: 1,
        name: `marker-${si}-${c}`,
      });
    const label = decor.segmentLabels ? d.label(s, si, c, v, pt, cellColor) : null;
    if (label) nodes.push(label);
  }
}
