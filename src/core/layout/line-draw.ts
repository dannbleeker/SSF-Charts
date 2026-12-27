/**
 * What the line and area layouts share, upright and sideways: the slab arithmetic of a
 * filled band, the spline, the ribbon, the stacked area, the forecast divider and the
 * series loop that draws a line's segments, markers and point labels.
 *
 * The two layouts differ only in which way the categories run, so everything here takes
 * `sideways` and is written in terms of a position ALONG the category axis and one
 * ACROSS it (the value axis). Split out of `line.ts`.
 */
import type { ChartConfig, ChartData, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import type { SceneNode } from "../scene";
import { valueLabelFormat } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { lerpColor } from "../color";
import { seriesColor } from "../style";
import { checkNodeBudget } from "../node-budget";
import { markInFrame, type Frame } from "./frame";
import { columnHasData } from "./totals";
import { segmentOrder } from "./segment-order";

/**
 * Slab count for a filled area/ribbon segment.
 *
 * The live add-in's Office.js has no polygon fill (the skill's pptx has), so a segment is tiled with thin rects.
 * This was a flat 24 regardless of on-screen width, which put sub-pixel rects on
 * narrow charts and multiplied the Office.js shape count ~24× per segment (a
 * 30×5 stacked area is ~3,500 rects, right against the host's shape budget).
 * Scale to the segment's pixel span (~4px per slab, the eye can't resolve a
 * finer staircase) and cap at the old 24 so a wide segment never GAINS shapes;
 * a stepped (staircase) segment has a flat top and needs no tessellation.
 *
 * AND THE SPAN WAS ONLY HALF OF IT. A segment is tiled to approximate a SLOPING
 * edge, so what the tiling has to resolve is how far that edge MOVES — but the
 * count was taken from width alone. A perfectly level segment 80px wide got
 * twenty identical rectangles laid side by side, which is one rectangle drawn
 * twenty times.
 *
 * Measured against the real engine on 2026-08-30, taking the rise into account:
 *
 *     sample charts      400 slabs -> 304   (-24%)
 *     the shipped deck   652 slabs -> 412   (-37%)
 *     "Revenue mix (stacked area) + margin %"
 *                        300 shapes -> 128  (-57%)
 *
 * That last one matters beyond speed: round 150 recorded 400-500 shapes in one
 * context CRASHING PowerPoint on all seven attempts, and a chart we ship sits at
 * 300. Shapes are also the unit of cost — an in-place update runs about 767ms
 * PER SHAPE on this host, measured over 178 updates — so every slab removed is
 * paid back on insert, on edit and on every deck-wide rescale.
 */
export function slabSteps(spanPx: number, stepped?: "before" | "after" | "center", risePx = Infinity): number {
  if (stepped) return stepped === "center" ? 2 : 1;
  const bySpan = Math.max(2, Math.min(24, Math.ceil(Math.abs(spanPx) / 4)));
  // A caller that cannot say how far its edge moves gets exactly the old answer.
  if (!Number.isFinite(risePx)) return bySpan;
  /**
   * The staircase error of a straight edge is `slope * slabWidth / 2`. Put
   * `steps = rise / 2` into that and it is `(rise/span) * (span/(rise/2)) / 2`
   * = **1pt**, whatever the span and whatever the slope. So the bound is
   * arithmetic rather than a taste call.
   *
   * WITH ONE HONEST CAVEAT: that holds while THIS is the binding rule. On a
   * steep edge `bySpan` caps first — 24 slabs, the historical ceiling — and the
   * error is then whatever the old rule already gave, because on those segments
   * this changes nothing at all. The 1pt claim is about the segments this rule
   * actually decides, not about every segment.
   */
  const byRise = Math.max(1, Math.ceil(Math.abs(risePx) / 2));
  // The span rule stays as the CEILING, so no segment can ever GAIN a slab.
  return Math.min(bySpan, byRise);
}

// Band low/high rows shade an uncertainty ribbon instead of drawing lines.
export const BAND_LOW = /^band\s*low$/i;
export const BAND_HIGH = /^band\s*high$/i;
/** Either bound of a value band. */
export const BAND_ROW = /^band\s*(low|high)$/i;
const isBandRow = (s: Series) => BAND_LOW.test(s.name.trim()) || BAND_HIGH.test(s.name.trim());

/**
 * Split a `Band low` / `Band high` pair out of the series list.
 *
 * The rows are documented as never drawing as lines — they are the shaded
 * confidence ribbon — so the DRAWN data is the rest of the list. Shared by the
 * vertical and horizontal layouts because the horizontal one did not do it at
 * all: sideways, a chart with band rows drew them as two ordinary lines with
 * their own legend chips and no ribbon, which is neither what the reference
 * documents nor what the same config renders upright.
 *
 * One edge alone draws nothing, so it is taken out and not returned. The input comes back untouched when there is no band row, so
 * the ordinary chart is byte-identical.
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
 * WHICH CATEGORIES `columnValue` IS A MEASUREMENT FOR, when it is the first
 * series' value — the question every `?? 0` in the anchors below cannot answer.
 *
 * `decorations.valueLines: [{ mode: "mean" }]` averages `columnValue`, and a
 * blank category arrived there as a zero AND as a denominator: a year-to-date
 * line with six actual months and six blank ones printed "Ø 55" where the
 * clustered column over the same data printed "Ø 110". `layoutColumns` has
 * published the flag since `35840f6`; its comment said "the column family is the
 * one that offers `valueLines`", which was never true — `buildChart` draws them
 * on every kind with a value map, the pane offers the control on every kind, and
 * the shipped "KPI trend (line)" template switches the mean on. So every
 * `columnValue` in this file is paired with the flag, not just the one that was
 * reported.
 */
export const firstSeriesHasData = (data: ChartData): boolean[] =>
  data.categories.map((_, c) => columnHasData(data.series.slice(0, 1), c));

/**
 * Levels for series that each stand on the baseline: a series' level is its own
 * value, because nothing stacks on anything. What a level-qualified decoration
 * (`difference.series`, `callouts[].series`, `cagr.series`) anchors on — see
 * `LayoutAnchors.seriesLevels`. Indexed by the CONFIG's series list, band rows
 * included, because that is the list the decoration's index was written against.
 */
export const ownValueLevels = (data: ChartData): number[][] =>
  data.categories.map((_, c) => data.series.map((s) => s.values[c] ?? 0));

/**
 * A Catmull-Rom spline through a series' points, as line segments.
 *
 * Nulls break the line: the points are split into contiguous runs first, and
 * each run is sampled at STEPS points per segment. The maths is symmetric in x
 * and y, which is the whole reason this is shared — a horizontal chart's points
 * are (value, category) where a vertical chart's are (category, value), and
 * nothing else about the curve changes. It was inlined in the vertical path,
 * and the horizontal path simply had no curve at all.
 *
 * `c` is the category index the segment ENDS at, which is what decides whether
 * it belongs to the forecast; `k` distinguishes the samples within a segment so
 * every node gets its own name.
 */
export function splineSegments(
  pts: ({ x: number; y: number; c: number } | null)[],
  steps = 16,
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
     * THE CURVE MAY NOT LEAVE THE BOX ITS OWN POINTS SPAN.
     *
     * A uniform Catmull-Rom spline is not monotone: next to a spike it swings
     * past the neighbouring knot, so `[0, 0, 100, 0, 0]` dipped 7.4 value units
     * BELOW the zero it was drawn from and `[100, 100, 0, 100, 100]` rose above
     * the 100. Measured 2026-10-24 at 480x300: the curve reached y = 302.2 on a
     * 300pt canvas, through the category names and off the chart; sideways it
     * reached x = -20.3, 20pt off the left edge, with zero at x = 13.4. Launch-
     * shaped data (`[0, 0, 0, 120, 15, 10, 8, 8]`) dipped 16pt below the baseline
     * into the category labels. Each of those is a value the data never held,
     * drawn where a reader reads values — and a mark off the chart, which
     * `frame-fit.test.ts` says nothing a chart draws may be.
     *
     * Clamped to the extent of the run's own knots, in whichever axis: the knots
     * are already inside the plot (`toY` and `toX` clip them), so the curve is
     * too, and a curve that stays within its points never shows a value outside
     * the range of the ones supplied. Where the spline already stays inside, as it
     * does for most data, nothing moves; at a spike it runs flat along the
     * neighbour's level for the part of the swing that went past it, which reads
     * as the curve levelling off rather than as a negative number.
     */
    const span = {
      x0: minOf(run.map((p) => p.x)),
      x1: maxOf(run.map((p) => p.x)),
      y0: minOf(run.map((p) => p.y)),
      y1: maxOf(run.map((p) => p.y)),
    };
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
        const cx = Math.max(span.x0, Math.min(span.x1, sx));
        const cy = Math.max(span.y0, Math.min(span.y1, sy));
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
  // Area charts stack (positives above zero, negatives below); lines share
  // one scale. Negative areas dip under the baseline — think-cell parity for
  // P&L-over-time where a series can go negative.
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
    fmt: valueLabelFormat(all, cfg.numberFormat, !area && !cfg.horizontal && !!cfg.logScale),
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

/**
 * A filled band between two value arrays — the slab technique, because the live add-in's
 * Office.js has no polygon fill: the gap between two lines is drawn as thin rects marching along
 * the CATEGORY axis. `pos` maps a value to its place along the value axis.
 */
function ribbonNodes(
  d: { n: number; centers: number[]; pos: (v: number) => number; sideways: boolean },
  lows: (number | null)[],
  highs: (number | null)[],
  fill: string,
  name: string,
  held: number,
): SceneNode[] {
  const { n, centers, pos, sideways } = d;
  const out: SceneNode[] = [];
  for (let c = 0; c < n - 1; c++) {
    checkNodeBudget(held + out.length, out);
    const l0 = lows[c];
    const l1 = lows[c + 1];
    const h0 = highs[c];
    const h1 = highs[c + 1];
    if (l0 == null || l1 == null || h0 == null || h1 == null) continue;
    const span = centers[c + 1] - centers[c];
    // In PIXELS, not values: `pos` is what the rule is bounded in, and a value
    // delta says nothing about how far the edge actually travels.
    const steps = slabSteps(span, undefined, Math.max(Math.abs(pos(h1) - pos(h0)), Math.abs(pos(l1) - pos(l0))));
    const w = span / steps;
    for (let k = 0; k < steps; k++) {
      const t = (k + 0.5) / steps;
      const hi = pos(h0 + (h1 - h0) * t);
      const lo = pos(l0 + (l1 - l0) * t);
      out.push(slabNode(sideways, centers[c] + k * w, w, hi, lo, fill, `${name}-${c}-${k}`));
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
  d: { centers: number[]; pos: (v: number) => number; sideways: boolean },
  held = 0,
): SceneNode[] {
  const { data, bandLow, bandHigh, n, area } = shape;
  if (area) return [];
  const ribbon = { ...d, n };
  const out: SceneNode[] = [];
  // Confidence/uncertainty band from Band low / Band high rows.
  if (bandLow && bandHigh)
    pushAll(
      out,
      ribbonNodes(
        ribbon,
        bandLow,
        bandHigh,
        lerpColor(style.background, seriesColor(style, 0, data.series[0]?.color), 0.18),
        "band-ribbon",
        held,
      ),
    );
  // Filled gap between two named series (plan-vs-actual ribbon).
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
          lerpColor(style.background, seriesColor(style, ai, data.series[ai]?.color), 0.22),
          "fill-between",
          held + out.length,
        ),
      );
  }
  return out;
}

/** One stacked-area series' band boundaries per category, and where the stack reaches after it. */
interface AreaBand {
  /** Boundaries in value units. */
  lower: number[];
  upper: number[];
  /** The stack's reach AFTER this series (positives plus negatives), per category. */
  reach: number[];
}

/**
 * The bands of a stacked area, series by series: positives stack above the zero
 * baseline and negatives below it, so a negative series dips under zero. `top` is the
 * top of the positive stack per category.
 */
export function areaBands(shape: LineShape): { bands: AreaBand[]; top: number[] } {
  const { data, n } = shape;
  const posBase = data.categories.map(() => 0);
  const negBase = data.categories.map(() => 0);
  const bands: AreaBand[] = data.series.map(() => ({ lower: [], upper: [], reach: [] }));
  for (let c = 0; c < n; c++) {
    // Stacked in this category's Segment Order — the same order the columns take.
    for (const si of segmentOrder(shape.drawn.segmentOrder, data.series, c)) {
      const { lower, upper, reach } = bands[si];
      const v = data.series[si].values[c] ?? 0;
      if (v >= 0) {
        lower[c] = posBase[c];
        upper[c] = posBase[c] + v;
        posBase[c] += v;
      } else {
        upper[c] = negBase[c];
        lower[c] = negBase[c] + v;
        negBase[c] += v;
      }
      reach[c] = posBase[c] + negBase[c];
    }
  }
  return { bands, top: posBase };
}

/**
 * The slabs of one area series, as per-category tiles (the live add-in's Office.js has no polygon
 * fill), bottom-up so later series sit on top visually. `pos` maps a value to its place
 * along the value axis.
 */
export function areaSlabNodes(
  d: { n: number; centers: number[]; pos: (v: number) => number; sideways: boolean; stepped: Decorations["stepped"] },
  band: AreaBand,
  fill: string,
  si: number,
  held = 0,
): SceneNode[] {
  const { n, centers, pos, sideways, stepped } = d;
  const out: SceneNode[] = [];
  for (let c = 0; c < n - 1; c++) {
    checkNodeBudget(held + out.length, out);
    // Approximate the trapezoid with a rect at the average height.
    const up0 = pos(band.upper[c]);
    const up1 = pos(band.upper[c + 1]);
    const lo0 = pos(band.lower[c]);
    const lo1 = pos(band.lower[c + 1]);
    const span = centers[c + 1] - centers[c];
    // BOTH edges: a band whose top is level but whose bottom climbs still
    // needs tiling, so the tessellation is sized by whichever moves more.
    const steps = slabSteps(span, stepped, Math.max(Math.abs(up1 - up0), Math.abs(lo1 - lo0)));
    const w = span / steps;
    for (let k = 0; k < steps; k++) {
      const t = (k + 0.5) / steps;
      // Stepped areas hold a flat edge across the interval (staircase);
      // "after" carries the left value, "before" the right, "center" both.
      let up: number;
      let lo: number;
      if (stepped === "after" || (stepped === "center" && t < 0.5)) {
        up = up0;
        lo = lo0;
      } else if (stepped === "before" || stepped === "center") {
        up = up1;
        lo = lo1;
      } else {
        up = up0 + (up1 - up0) * t;
        lo = lo0 + (lo1 - lo0) * t;
      }
      out.push(slabNode(sideways, centers[c] + k * w, w, up, lo, fill, `area-${si}-${c}-${k}`));
    }
  }
  return out;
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
  /** The label of a point, drawn where `decor.segmentLabels` is on. */
  label: (s: Series, si: number, c: number, v: number, pt: Pt, cellColor: string | null | undefined) => SceneNode;
  /** Told of every point drawn, for what the layout publishes about the marks. */
  onPoint: (si: number, c: number, pt: Pt) => void;
}

/**
 * The most curve segments a smooth line may add to a scene, across all its series.
 * Each segment costs 16 nodes at full smoothness, so a dense chart (4096 points x 32
 * series) became 2.4 million nodes before anything could refuse it. Past this budget
 * the samples per segment fall away, to one (a straight segment, the curve's chord) —
 * a chart with that many points has no visible curve to lose.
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
  // Smooth (Catmull-Rom) curves, sampled to a dense polyline. Ignored when
  // stepped is set (mutually exclusive shapes).
  const smooth = !!decor.smooth && !decor.stepped;
  if (smooth) {
    const pts = s.values.map((v, c) => {
      const p = d.pointAt(v, c);
      return p && { ...p, c };
    });
    const steps = smoothSteps(n * cfg.data.series.length);
    for (const seg of splineSegments(pts, steps)) {
      checkNodeBudget(nodes.length, nodes);
      nodes.push({
        kind: "line",
        x1: seg.x1,
        y1: seg.y1,
        x2: seg.x2,
        y2: seg.y2,
        stroke: color,
        strokeWidth: 2,
        ...(fc != null && seg.c >= fc ? { dash: [4, 3] } : {}),
        name: `line-${si}-${seg.c}-s${seg.k}`,
      });
    }
  }
  let prev: Pt | null = null;
  for (let c = 0; c < n; c++) {
    checkNodeBudget(nodes.length, nodes);
    const v = s.values[c];
    const pt = d.pointAt(v, c);
    if (v == null || pt == null) {
      // Bridge gaps: keep the previous point so the next value connects
      // straight across the missing categories instead of breaking.
      if (!decor.bridgeGaps) prev = null;
      continue;
    }
    // A projection drawn with the same solid stroke and filled marker as measured
    // data would show a forecast as if it were fact.
    const forecast = fc != null && c >= fc;
    d.onPoint(si, c, pt);
    if (prev && !smooth) {
      const dashOpt = forecast ? { dash: [4, 3] } : {};
      for (const { a, b, suffix } of joinStrokes(prev, pt, decor.stepped, sideways))
        nodes.push({
          kind: "line",
          x1: a.x,
          y1: a.y,
          x2: b.x,
          y2: b.y,
          stroke: color,
          strokeWidth: 2,
          ...dashOpt,
          name: `line-${si}-${c}${suffix}`,
        });
    }
    // Marker: small square with a background ring so crossings stay legible.
    // A per-cell color override highlights the point (max/min/last…) with
    // a larger, recolored marker. Forecast points render hollow.
    //
    // HOLLOW IS `fill: "none"`, not a fill in `style.background`. The knock-out
    // painted a 4.8pt patch in the chart's canvas colour, which is the slide's
    // only where the author set the two equal: on a slide of any other colour
    // (or a picture) every forecast point was a white square with a coloured
    // edge; only a transparent chart already got the hollow, by accident, because
    // its "background" is no fill. `none` is the hollow the IBCS plan/budget bars
    // already use (`markPaint`), drawn by all three sinks (svg `fill="none"`,
    // Office.js `fill.clear()`, pptx `type: "none"`). The cost is that the dashed
    // forecast segment now shows through the ring instead of stopping at it, which
    // is what a hollow marker looks like everywhere else and what a transparent
    // chart already drew.
    const cellColor = s.colors?.[c];
    // Shrunk where the frame's edge is closer than the marker's own half
    // extent, and dropped below a point of it — see `markInFrame`.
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
    if (decor.segmentLabels) nodes.push(d.label(s, si, c, v, pt, cellColor));
    prev = pt;
  }
}
