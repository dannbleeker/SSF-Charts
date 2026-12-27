import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors, NumberFormat } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { authoredDecimals, formatNumber, niceTicks, segmentLabel, tickStepFloor, valueLabelFormat } from "../format";
import { seriesColor } from "../style";
import {
  baselineNode,
  placeBreakMarker,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  logFloor,
  nameGutter,
  pointLabelText,
  roomForEnds,
  valueScale,
  type Frame,
  type ValueScale,
  printedSeriesName,
} from "./frame";
import { columnHasData, columnNegativeTotal, columnPositiveTotal, columnSignedTotal } from "./totals";
import { segmentOrder } from "./segment-order";
import { maxOf, minOf, pushAll } from "../agg";
import { horizontalChrome, sidewaysBaselineNode } from "./column-chrome";
import { markPaint } from "./column-legend";
import {
  dotLabelReach,
  dotMarkNodes,
  separateDotLabels,
  totalRepeatsDotLabel,
  type Box,
  type DotLabelContext,
} from "./column-dots";
import {
  clusteredTopValue,
  grandTotalNode,
  sideTotalNode,
  sidewaysTotals,
  stackTotalNodes,
  totalEnds,
  uprightTotalNode,
  type SideTotal,
} from "./column-totals";
import { varianceNodes } from "./column-variance";
import { seriesLabelNodes, unmarkedAnchor } from "./column-names";
import { checkNodeBudget } from "../node-budget";

// The combo and the helpers other layouts import live in their own modules now;
// everything that was exported from here still is.
export { layoutCombo } from "./column-combo";
export { horizontalChrome } from "./column-chrome";
export { legendEntriesFor, legendRow, type LegendEntry } from "./column-legend";
export { clusteredTopValue } from "./column-totals";
export { namesWithoutMark, seriesLabelNodes, type GutterName } from "./column-names";
export { horizontalNameY, uprightNameY, uprightNameSlot } from "./combo-names";

export interface LayoutResult {
  nodes: SceneNode[];
  anchors: LayoutAnchors;
}

/** Minimum segment thickness (relative to font size) before its label is hidden. */
const LABEL_FIT = 1.25;

/**
 * Where a bar sits and how thick it is — the geometry every late block in
 * `layoutColumns` needs and nothing else about the chart.
 *
 * A NARROW BUNDLE, not a context object. The alternative measured on
 * `layoutScatter` — one bag holding cfg, style, decor, the frame, both scales and
 * the font size — served a single caller fully and eight others at two to five of
 * nine fields while they each still needed three to seven arguments besides. This
 * holds five fields and every consumer uses all five.
 *
 * `H` rides along because the orientation decides what "thickness" means: in a
 * horizontal chart the category runs down y and the value along x, and every
 * consumer has to branch on it. Passing it separately would put the same boolean
 * beside the same four fields at every call site.
 */
interface ColumnGeom {
  /** Horizontal (bar) orientation: categories down y, values along x. */
  H: boolean;
  frame: Frame;
  /** Centre of each category slot, along the category axis. */
  centers: number[];
  /** Column thickness across the category axis. */
  colThick: number;
  /** Value to a distance along the value axis, clamped to the plot. */
  qOf: (v: number) => number;
}

/**
 * Connector lines between adjacent stacked columns: one per segment boundary, so
 * the development of each segment is easy to follow.
 *
 * The `decor.connectors && stacked && nStacks === 1` gate stays at the call site:
 * two of those three are facts about the DATA's shape rather than about drawing a
 * connector, and reading them beside the other late blocks' gates is what makes
 * the tail of that function legible.
 */
function connectorNodes(
  posBounds: readonly (number[] | undefined)[],
  negBounds: readonly (number[] | undefined)[],
  n: number,
  geom: ColumnGeom,
  style: ChartStyle,
  held: number,
): SceneNode[] {
  const out: SceneNode[] = [];
  const { H, frame, centers, colThick, qOf } = geom;
  const edge = (c: number, q: number, side: 1 | -1) =>
    H
      ? { x: frame.x + q, y: centers[c] + (side * colThick) / 2 }
      : { x: centers[c] + (side * colThick) / 2, y: frame.y + frame.h - q };
  for (let c = 0; c < n - 1; c++) {
    checkNodeBudget(held + out.length, out);
    for (const bounds of [posBounds, negBounds]) {
      const a = bounds[c] ?? [];
      const b = bounds[c + 1] ?? [];
      // Sparse by series: only join a boundary that exists on both columns.
      for (let i = 0; i < Math.max(a.length, b.length); i++) {
        if (a[i] == null || b[i] == null) continue;
        const p1 = edge(c, qOf(a[i]), 1);
        const p2 = edge(c + 1, qOf(b[i]), -1);
        out.push({
          kind: "line",
          x1: p1.x,
          y1: p1.y,
          x2: p2.x,
          y2: p2.y,
          stroke: style.mutedText,
          strokeWidth: 0.75,
          name: `connector-${c}-${i}${bounds === negBounds ? "n" : ""}`,
        });
      }
    }
  }
  return out;
}

/**
 * What the chart IS, read off the data before there is a frame to draw it in.
 *
 * Shared by the scale, the geometry and every mark, so it is worked out once and
 * handed over rather than re-derived by each: the totals below are summed over the
 * whole sheet and `fmt` is resolved over every value and total at once.
 */
interface ColumnShape {
  n: number;
  /** Everything but clustered stacks its series. */
  stacked: boolean;
  /** A 100% chart. */
  pct: boolean;
  /** Horizontal (bar) orientation: categories down y, values along x. */
  H: boolean;
  /** Clustered-stacked: the distinct stack indices, ascending. */
  stackIds: number[];
  /** Stacks side by side inside one category — 1 unless clustered-stacked. */
  nStacks: number;
  /** A stack index to its position among `stackIds`. */
  stackPos: Map<number, number>;
  posTotals: number[];
  /** The positive total of the bar a segment is part of, by category and series: its own stack's, where a category has several. */
  barTotal: (c: number, si: number) => number;
  negTotals: number[];
  signedTotals: number[];
  /** Per-category denominator for 100% charts (think-cell's "100%=" row). */
  denominators: number[];
  fmt: NumberFormat;
}

function columnShape(cfg: ChartConfig): ColumnShape {
  const { data, kind } = cfg;
  const stacked = kind !== "clustered";
  const pct = kind === "stacked100";
  // Clustered-stacked: series carry stack indices (blank datasheet rows).
  const stackIds = [...new Set(data.series.map((s) => s.stack ?? 0))].sort((a, b) => a - b);
  const posTotals = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  const negTotals = data.categories.map((_, c) => columnNegativeTotal(data.series, c));
  const signedTotals = data.categories.map((_, c) => columnSignedTotal(data.series, c));
  const nStacks = stacked && !pct ? stackIds.length : 1;
  const stackPos = new Map(stackIds.map((id, i) => [id, i]));
  const stackTotals =
    nStacks > 1
      ? stackIds.map((id) => {
          const own = data.series.filter((s) => (s.stack ?? 0) === id);
          return data.categories.map((_, c) => columnPositiveTotal(own, c));
        })
      : [];
  return {
    n: data.categories.length,
    stacked,
    pct,
    H: !!cfg.horizontal,
    stackIds,
    nStacks,
    stackPos,
    posTotals,
    barTotal: (c, si) => (nStacks > 1 ? stackTotals[stackPos.get(data.series[si].stack ?? 0)!][c] : posTotals[c]),
    negTotals,
    signedTotals,
    denominators: data.categories.map((_, c) => {
      const d = data.hundredPercent?.[c];
      if (d != null && d > 0) return d;
      // An all-negative category has no positive total; normalise against the
      // negative magnitude so its segments fill down to -100% instead of
      // collapsing to zero (v / 0).
      return posTotals[c] > 0 ? posTotals[c] : -negTotals[c];
    }),
    fmt: valueLabelFormat(
      [...data.series.flatMap((s) => s.values.filter((v): v is number => v != null)), ...signedTotals],
      cfg.numberFormat,
      cfg.kind === "clustered" && !cfg.horizontal && !!cfg.logScale,
    ),
  };
}

/**
 * The value range of a chart that is not 100%: zero is always in it, and a
 * clustered-stacked chart scales to its tallest single stack (think-cell).
 */
function columnDomain(cfg: ChartConfig, shape: ColumnShape, allValues: number[]): { dataMin: number; dataMax: number } {
  const { data } = cfg;
  const { stacked, nStacks, stackIds, posTotals, negTotals } = shape;
  if (stacked && nStacks > 1) {
    // Per-stack totals (clustered-stacked scales to the tallest single stack).
    const stackPosTotals = (c: number, id: number) =>
      data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.max(0, s.values[c] ?? 0) : 0), 0);
    const stackNegTotals = (c: number, id: number) =>
      data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.min(0, s.values[c] ?? 0) : 0), 0);
    // Folded, not spread: this array is categories x stacks (up to 4096 x 256),
    // which overflows the argument list and throws RangeError. The sibling
    // branches below use `minOf`/`maxOf`, which fold too, so they
    // are safe as-is.
    return {
      dataMin: minOf(
        data.categories.flatMap((_, c) => stackIds.map((id) => stackNegTotals(c, id))),
        0,
      ),
      dataMax: maxOf(
        data.categories.flatMap((_, c) => stackIds.map((id) => stackPosTotals(c, id))),
        0,
      ),
    };
  }
  if (stacked) return { dataMin: Math.min(0, minOf(negTotals)), dataMax: Math.max(0, maxOf(posTotals)) };
  return { dataMin: minOf(allValues, 0), dataMax: maxOf(allValues, 0) };
}

/** `tickStepFloor` for an axis whose ticks are fractions printed as percent: a hundredth of it. */
const percentStepFloor = (fmt?: ChartConfig["numberFormat"]): number | undefined => {
  const f = tickStepFloor(fmt);
  return f === undefined ? undefined : f / 100;
};

/** A 100% chart's value scale, as a function of the frame (see `columnScaleOf`). */
function percentScaleOf(shape: ColumnShape, numberFormat?: ChartConfig["numberFormat"]): (f: Frame) => ValueScale {
  const { posTotals, negTotals, denominators } = shape;
  // 100% charts: negatives are shares below the zero line. The axis drops to
  // the most-negative column share (0 when all data is positive → unchanged).
  const pctNegMin = Math.min(0, minOf(denominators.map((d, c) => (d > 0 ? negTotals[c] / d : 0))));
  // …and the ceiling is not always 100%. An authored "100% =" denominator can be
  // SMALLER than the column it normalises — a multi-select survey ("100% = 500
  // respondents", answers totalling 180%), or a typo. Pinning max at 1 painted
  // those segments outside the plot and outside the chart frame; `waffle` already
  // handles the same input. Left at exactly 1 whenever no column overflows, so
  // every well-formed 100% chart is untouched.
  const pctPosMax = Math.max(1, maxOf(denominators.map((d, c) => (d > 0 ? posTotals[c] / d : 0))));
  return (f) => ({
    min: pctNegMin,
    max: pctPosMax,
    percent: true,
    // Clamped to the domain, the way valueScale already filters its own:
    // niceTicks rounds OUTWARD, so it returned ticks below pctNegMin, and
    // toY mapped those past the plot — a gridline at y=301.6 on a 300pt
    // canvas, with its label sitting on the category row.
    ticks:
      pctNegMin < 0 || pctPosMax > 1
        ? niceTicks(pctNegMin, pctPosMax, 5, percentStepFloor(numberFormat)).filter(
            (t) => t >= pctNegMin - 1e-9 && t <= pctPosMax + 1e-9,
          )
        : [0, 0.25, 0.5, 0.75, 1],
    toY: (v: number) => f.y + f.h - ((v - pctNegMin) / (pctPosMax - pctNegMin)) * f.h,
  });
}

/**
 * The chart's value scale as a function of the frame, because the frame needs it: the
 * value-axis column is sized from the ticks this prints (`computeFrame`), and the
 * scale maps onto the plot the column leaves. Asked twice — against the frame at the
 * usual column width, then against the one it settles on — and the ticks are the same
 * on both.
 */
function columnScaleOf(cfg: ChartConfig, shape: ColumnShape): (f: Frame) => ValueScale {
  if (shape.pct) return percentScaleOf(shape, cfg.numberFormat);
  const { stacked, H } = shape;
  const allValues = cfg.data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const logOn = !stacked && !H && !!cfg.logScale;
  const { dataMin, dataMax } = columnDomain(cfg, shape, allValues);
  return (f) =>
    valueScale(
      f,
      logOn ? logFloor(allValues, dataMin) : dataMin,
      dataMax,
      cfg.scale,
      H ? undefined : cfg.axisBreak,
      logOn,
      undefined,
      tickStepFloor(cfg.numberFormat),
    );
}

/**
 * A bar's drawn thickness, after the 1pt gap that separates it from its neighbour.
 *
 * That gap is chrome, and a bar too thin to pay for it went NEGATIVE:
 * `thick - 1` is -0.3 for a clustered chart 14 points wide, or one 12x9,
 * and a negative-width rect is not a thin bar — SVG drops it and PowerPoint
 * clamps it to a sliver, so the chart loses its bars entirely while every
 * label around them still says what they are worth.
 *
 * The gap yields instead, down to half the bar. Identical for any bar 2pt or
 * wider, which is every chart at a sane size.
 */
const withGap = (t: number) => Math.max(t * 0.5, t - 1);

/**
 * The state `layoutColumns` carries from one category to the next: the chart-wide
 * constants every mark reads, and the arrays the loop fills in.
 *
 * One bag, on purpose, and unlike `ColumnGeom` above: its only consumers are
 * `drawColumn` and the three helpers it calls, which between them read nearly every
 * field. Handing the same two dozen values to each of them as arguments would have made
 * four long signatures that say exactly what this says once.
 */
interface ColumnDraw {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  shape: ColumnShape;
  fs: number;
  frame: Frame;
  /** Centre of each category slot, along the category axis. */
  centers: number[];
  slotLen: number;
  colThick: number;
  /** Excel-style clustered overlap as a fraction (−1…1). */
  overlapFrac: number;
  /** Value to a distance along the value axis from the frame edge, clamped to the plot. */
  qOf: (v: number) => number;
  /** Rect spanning [v0, v1] on the value axis at a category position/thickness. */
  segRect: (catPos: number, thick: number, v0: number, v1: number) => Box;
  dots: DotLabelContext;
  /** The totals standing past the ends of sideways bars, per category. */
  sideTotals: SideTotal[][];
  nodes: SceneNode[];
  columnTop: number[];
  /**
   * The DATA value `columnTop` is drawn at, per category.
   *
   * The pixel anchor and the number a decoration prints have to describe the
   * same mark, and on a clustered chart they did not: `columnValue` published
   * the SUM of every series while `columnTop` is the tallest single bar, which
   * is drawn nowhere near it. Its sibling `seriesLevels` was fixed for exactly
   * this ("clustered, each bar stands on the baseline") and this one was not
   * swept with it.
   */
  drawnTopValue: number[];
  seriesLevels: number[][];
  /** Where each series' mark stands along the category axis, per category (upright clustered and clustered-stacked only: see `LayoutAnchors.seriesX`). */
  seriesX: number[][];
  columnTopX: number[];
  /** Segment mid-position of the last category per series, for series labels. */
  lastSegMid: (number | null)[];
  /** Cumulative segment boundaries per column (value units), for connectors. */
  posBounds: number[][];
  negBounds: number[][];
}

/** One category's own geometry and running levels, while its series are drawn. */
interface ColumnBand {
  c: number;
  /** One stack's thickness across the category axis. */
  stackThick: number;
  /** A clustered bar's thickness, and the stride between neighbours. */
  barW: number;
  barStep: number;
  /**
   * From a mark's centre line to its nearest neighbour's along the category axis:
   * the next bar of the cluster, or the next category's — whichever is nearer,
   * since the first bar of a cluster has the category gap above it and the others
   * have a bar. A lone bar per category has the whole slot.
   */
  dotPitch: number;
  /** Running positive/negative levels per stack group (value units). */
  ups: number[];
  downs: number[];
  /** Where each series tops out in this category, by series index. */
  levels: number[];
  /** The centre of each series' mark along the category axis, by series index. */
  xs: number[];
}

function columnBand(d: ColumnDraw, c: number): ColumnBand {
  const { stackIds, nStacks, stacked } = d.shape;
  const stackThick = d.colThick / nStacks;
  // Clustered bars fill the column; overlap widens each bar and shrinks the
  // stride so they overlap (or gap). At overlap 0 this is colThick / nBars.
  const nBars = Math.max(1, d.cfg.data.series.length);
  const barW = stacked ? stackThick : d.colThick / (1 + (nBars - 1) * (1 - d.overlapFrac));
  const barStep = stacked ? stackThick : barW * (1 - d.overlapFrac);
  return {
    c,
    stackThick,
    barW,
    barStep,
    dotPitch: nBars > 1 ? Math.min(barStep, d.slotLen - (nBars - 1) * barStep) : d.slotLen,
    ups: stackIds.map(() => 0),
    downs: stackIds.map(() => 0),
    levels: d.cfg.data.series.map(() => 0),
    xs: d.cfg.data.series.map(() => d.centers[c]),
  };
}

/** The centre, across the category axis, of stack `sp` of a clustered-stacked category. */
const stackCentre = (d: ColumnDraw, band: ColumnBand, sp: number) =>
  d.centers[band.c] - d.colThick / 2 + (sp + 0.5) * band.stackThick;

/** think-cell's Segment Order: the order series are stacked in within category `c`. */
function segmentOrderOf(cfg: ChartConfig, c: number): number[] {
  return segmentOrder(cfg.segmentOrder, cfg.data.series, c);
}

/**
 * The rectangle series `si` occupies in `band`'s category, advancing the running
 * levels the next segment stacks on.
 *
 * `position` is its place in the stacking order, which a clustered bar's offset
 * follows; `sp` the stack it belongs to.
 */
function placeSegment(d: ColumnDraw, band: ColumnBand, si: number, position: number, sp: number, v: number): Box {
  const { shape, centers, colThick, segRect } = d;
  const { c, ups, downs, stackThick } = band;
  if (!shape.stacked) {
    const pos = centers[c] - colThick / 2 + band.barW / 2 + position * band.barStep;
    return segRect(pos, withGap(band.barW), 0, v);
  }
  const { nStacks } = shape;
  const catPos = nStacks > 1 ? centers[c] - colThick / 2 + (sp + 0.5) * stackThick : centers[c];
  const thick = nStacks > 1 ? withGap(stackThick) : colThick;
  if (v >= 0) {
    const r = segRect(catPos, thick, ups[sp], ups[sp] + v);
    ups[sp] += v;
    // Key the boundary by SERIES, not push order: a zero/null segment
    // pushes nothing, which used to shift every later boundary down an
    // index and join mismatched series between columns.
    if (nStacks === 1) (d.posBounds[c] ??= [])[si] = ups[sp];
    return r;
  }
  const r = segRect(catPos, thick, downs[sp] + v, downs[sp]);
  downs[sp] += v;
  if (nStacks === 1) (d.negBounds[c] ??= [])[si] = downs[sp];
  return r;
}

/**
 * The value label of a bar segment, or null where it does not fit inside the mark.
 * `paint` is what the segment is filled with, which the label's ink contrasts with.
 */
function segmentLabelNode(
  d: ColumnDraw,
  c: number,
  si: number,
  r: Box,
  raw: number,
  v: number,
  paint: string,
  visible?: number,
): SceneNode | null {
  const { cfg, style, decor, shape, fs } = d;
  const s = cfg.data.series[si];
  const { pct, H, fmt } = shape;
  const whole = shape.barTotal(c, si);
  // think-cell's label-content dropdown: value / % / series / category.
  const label = segmentLabel(decor.labelContent ?? (pct ? ["percent"] : ["value"]), {
    value: raw,
    /**
     * SIGNED, because the segment is drawn signed.
     *
     * `Math.max(0, raw!)` sent every negative segment's fraction to 0, so
     * a returns row of -25 against a positive total of 100 was DRAWN at a
     * quarter of the stack's height and labelled "0%". The picture was
     * right and the caption said the outflow never happened.
     *
     * The bar's positive total stays the denominator: it is the height the stack
     * actually reaches, so -25/100 is exactly the share the eye measures
     * off the drawing. The clamp belongs to geometry, where a negative
     * must not shorten the positive stack — it had no business reaching a
     * label, which is the same split `columnHasData` makes for totals.
     */
    fraction: pct ? v : whole > 0 ? raw / whole : null,
    series: printedSeriesName(s),
    category: cfg.data.categories[c],
    fmt,
    // An authored decimals count reaches the value axis through
    // `resolveAxisFormat` and has to reach these too, or a 100% chart
    // labels its axis "25.0%" and its segments "33%" — see `segmentLabel`.
    percentDecimals: authoredDecimals(cfg.numberFormat),
  });
  const along = H ? r.w : r.h; // extent along the value axis
  // A clustered bar the next one overlaps shows only its first `visible` points across the category axis, and the label
  // is centred on that strip: centred on the whole bar it was half under the neighbour ("42" read "4").
  const across = Math.min(H ? r.h : r.w, visible ?? Infinity);
  // The upright test has NO slack, and the two points it used to allow are
  // the whole defect. The label is centred on the bar in a box `r.w + 8`
  // wide, so `textWidth <= across + 2` lets its ink stand a point proud of
  // the mark on each side — and in a CLUSTER the next bar's label is doing
  // the same thing from the other direction. At 160x120 the bars in a
  // cluster are a point or two apart and the two labels meet.
  //
  // Same shape as the mekko's `width + 8` against a 2pt column gap: a box
  // wider than the mark it labels bleeds into the neighbour, and the room
  // a label has is the mark itself. A label that no longer fits is dropped
  // rather than drawn over its neighbour — one unreadable pair is worse
  // than one missing number, which is the answer every other fit here
  // gives.
  const fits = H
    ? along >= textWidth(label, fs) + 2 && across >= fs * LABEL_FIT
    : along >= fs * LABEL_FIT && textWidth(label, fs) <= across;
  if (!fits) return null;
  return {
    kind: "text",
    x: r.x - 4,
    y: H ? r.y + across / 2 - fs * 0.75 : r.y + r.h / 2 - fs * 0.75,
    w: H ? r.w + 8 : across + 8,
    h: fs * 1.5,
    text: label,
    fontSize: fs,
    // Against the painted fill, not the original series colour: a hollow
    // PL/BU bar shows the canvas, and a PY/FC tint is far lighter than `fill`.
    color: contrastInk(paint === "none" ? style.background : paint),
    align: "center",
    valign: "middle",
    name: `label-${si}-${c}`,
  };
}

/** Draws series `si`'s cell of `band`'s category — a bar segment, or a dot, stem or range. */
function drawSeriesMark(d: ColumnDraw, band: ColumnBand, si: number, position: number): void {
  const { cfg, style, decor, shape, nodes } = d;
  const { n, stacked, pct, H, stackPos, denominators } = shape;
  const { c, ups, downs } = band;
  const s = cfg.data.series[si];
  const raw = s.values[c];
  let v = raw ?? 0;
  if (pct) v = denominators[c] > 0 ? v / denominators[c] : 0;
  const fill = seriesColor(style, si, s.colors?.[c] ?? s.color);

  const sp = stackPos.get(s.stack ?? 0) ?? 0;
  // The `!H` that used to be here forced every clustered chart back to
  // plain rectangles the moment the rotation toggle went on — and a
  // Cleveland dot plot and a dumbbell range chart are NORMALLY horizontal,
  // which is the whole point of them: long category labels run down the
  // left. `barStyle: "range"` sideways gave two full-length bars from zero
  // instead of dot–line–dot, so the connector carrying the entire meaning
  // was gone and the endpoints read as two independent magnitudes. Stacked
  // is still excluded, because a stack has no single point to mark.
  const barStyle = stacked ? "bar" : (decor.barStyle ?? "bar");
  /**
   * A MEASURED ZERO IS A POINT; A ZERO-HEIGHT BAR IS NOTHING TO DRAW.
   *
   * `v !== 0` is right for a rectangle — a bar of no height is invisible
   * whether or not it is emitted, so skipping it costs nothing. It is wrong
   * for a DOT or a LOLLIPOP, where the mark is a point AT the value and
   * zero is an ordinary place on the axis.
   *
   * Measured 2026-09-28, `[10, 0, 30]` against `[10, null, 30]` at
   * `barStyle: "dot"` and `"lollipop"`: both produced the identical scene
   * for category 1 — the axis heading and nothing else. No dot, no stem, no
   * label. So a zero somebody measured and a cell nobody filled in were
   * indistinguishable on the chart, which is this repo's blank-is-not-zero
   * rule pointing the other way: the harm there is inventing data, the harm
   * here is silently discarding it.
   *
   * `raw != null` still carries the blank, and stacked still forces "bar",
   * so a stack's zero segment is unaffected.
   */
  const marksAPoint = barStyle === "dot" || barStyle === "lollipop";
  const r = raw != null && (v !== 0 || marksAPoint) ? placeSegment(d, band, si, position, sp, v) : null;
  // Where THIS series' mark tops out, in value units — what a level-anchored
  // decoration (difference arrow, callout) points at. Stacked, that is the
  // cumulative level; clustered, each bar stands on the baseline, so it is
  // the bar's own value. Publishing the cumulative sum for clustered too left
  // it 0 for every series (ups/downs only advance in the stacked branch), so
  // the arrow silently collapsed onto the axis instead of the bar top.
  band.levels[si] = stacked ? ups[sp] + downs[sp] : v;
  // A range's two dots share one connector, on the category's centre; every other clustered mark stands in its own place.
  if (!stacked && barStyle !== "range")
    band.xs[si] = d.centers[c] - d.colThick / 2 + band.barW / 2 + position * band.barStep;
  // Clustered-stacked: a series stands on its own stack's centre, not the category's.
  else if (stacked && shape.nStacks > 1) band.xs[si] = stackCentre(d, band, sp);
  if (!r) {
    // No mark in the last column does not mean no name — see `unmarkedAnchor`.
    if (c === n - 1) d.lastSegMid[si] = unmarkedAnchor(s, fill, H, d.frame, d.qOf, stacked ? ups[sp] : 0);
    return;
  }

  if (barStyle !== "bar") {
    const dot = dotMarkNodes(
      {
        barStyle,
        si,
        c,
        bar: r,
        v,
        centre: d.centers[c],
        fill,
        // The label-content dropdown reaches a dot as it reaches a bar; this
        // printed `formatNumber` whatever it said, like the sideways line did.
        label: decor.segmentLabels
          ? pointLabelText(decor, raw!, printedSeriesName(s), cfg.data.categories[c], shape.fmt)
          : null,
        fs: d.fs,
        pitch: band.dotPitch,
      },
      d.dots,
      style,
    );
    pushAll(nodes, dot.nodes);
    if (c === n - 1) d.lastSegMid[si] = dot.anchor;
    return;
  }

  // Transparent "no-fill" segment: it still occupies the stack (the level
  // was already advanced) but draws nothing, floating the segments above.
  if (fill === "transparent") return;
  const seg = markPaint(style, fill, s, style.background, stacked ? 0.75 : 0);
  nodes.push({
    kind: "rect",
    ...r,
    fill: seg.fill,
    stroke: seg.stroke,
    strokeWidth: seg.strokeWidth,
    pattern: seg.pattern,
    name: `seg-${si}-${c}`,
  });
  if (c === n - 1) d.lastSegMid[si] = H ? r.x + r.w : r.y + r.h / 2;

  if (decor.segmentLabels) {
    // Drawn in order, so the next bar of the cluster lies over this one from `barStep` on.
    const covered = !stacked && d.overlapFrac > 0 && position < cfg.data.series.length - 1;
    const label = segmentLabelNode(d, c, si, r, raw!, v, seg.fill, covered ? band.barStep : undefined);
    if (label) nodes.push(label);
  }
}

/**
 * The total(s) over category `band.c` — one per stack sub-column for a
 * clustered-stacked chart upright, one past the end of each bar sideways, or the
 * column's own — given where its column tops out (`topQ`, up from the plot's foot).
 */
function columnTotalNodes(d: ColumnDraw, band: ColumnBand, topQ: number): SceneNode[] {
  const { cfg, style, decor, shape, frame, centers, slotLen } = d;
  const { pct, H, nStacks } = shape;
  const c = band.c;
  if (!decor.totals || pct) return [];
  // Clustered-stacked: one total per stack sub-column (vertical only).
  if (nStacks > 1 && !H) {
    const geom = { frame, colThick: d.colThick, stackThick: band.stackThick, qOf: d.qOf };
    return stackTotalNodes(cfg, style, shape.fmt, c, centers[c], geom, shape.stackIds, band.ups);
  }
  // `columnHasData` gates BOTH branches below, because both print the same
  // number and a category with nothing in it has no total to print. It sums
  // to 0 — "missing cells count as 0", which is right for the stack's reach
  // and wrong for a label, and `total-3 = "0"` told the reader the business
  // measured zero where the truth was an empty column. Gated here rather
  // than inside each branch so a third one cannot be added past it.
  if (!columnHasData(cfg.data.series, c)) return [];
  if (H) {
    // Listed above (`sidewaysTotals`), because the frame made room for them.
    return (d.sideTotals[c] ?? []).flatMap((st) => sideTotalNode(st, frame, d.qOf, cfg.width, style) ?? []);
  }
  const text = formatNumber(shape.signedTotals[c], shape.fmt);
  const node = uprightTotalNode(cfg, style, text, c, frame, topQ, { x: centers[c] - slotLen / 2, len: slotLen });
  return node ? [node] : [];
}

/**
 * Draws category `c`: every series' mark in stacking order, then its total, and
 * records where the column tops out for the anchors.
 */
function drawColumn(d: ColumnDraw, c: number): void {
  checkNodeBudget(d.nodes.length, d.nodes);
  const { cfg, shape, frame } = d;
  const { H, pct, stacked, posTotals, denominators } = shape;
  const band = columnBand(d, c);
  segmentOrderOf(cfg, c).forEach((si, position) => drawSeriesMark(d, band, si, position));
  d.seriesLevels.push(band.levels);
  d.seriesX.push(band.xs);

  const topV = pct
    ? denominators[c] > 0
      ? posTotals[c] / denominators[c]
      : 0
    : stacked
      ? maxOf(band.ups)
      : clusteredTopValue(cfg.data.series.map((s) => s.values[c] ?? 0));
  const topQ = d.qOf(Math.max(0, topV));
  d.columnTop.push(H ? frame.x + topQ : frame.y + frame.h - topQ);
  // Clustered-stacked: the value is the tallest stack's top (the lowest stack's foot when none rises), as for a clustered category.
  const stacks = shape.nStacks > 1 && !pct;
  d.drawnTopValue.push(stacks && topV <= 0 ? minOf(band.downs) : topV);
  const tallest = stacked ? -1 : cfg.data.series.findIndex((s) => (s.values[c] ?? 0) === topV);
  // The stack that holds the drawn value: the tallest top, or, where none rises, the lowest foot (as `drawnTopValue`).
  const topStack = topV > 0 ? band.ups.indexOf(topV) : band.downs.indexOf(minOf(band.downs));
  d.columnTopX.push(
    stacks ? stackCentre(d, band, Math.max(0, topStack)) : tallest >= 0 ? band.xs[tallest] : d.centers[c],
  );
  pushAll(d.nodes, columnTotalNodes(d, band, topQ));
}

/** The totals of a sideways chart, each with the room its dots' labels take before it (`dotLabelReach`). */
function totalsPastLabels(
  cfg: ChartConfig,
  decor: Decorations,
  shape: ColumnShape,
  fs: number,
  centers: number[],
  slotLen: number,
  colThick: number,
  frame0: Frame,
  scaleOf: (f: Frame) => ValueScale,
): SideTotal[][] {
  const { H, pct, stacked, stackIds, fmt } = shape;
  if (!H || !decor.totals || pct) return [];
  let scale0: ValueScale | undefined;
  const alongOf = (v: number) => {
    scale0 ??= scaleOf(frame0);
    return (v / (scale0.max - scale0.min || 1)) * frame0.w;
  };
  return sidewaysTotals(cfg, fmt, stacked, stackIds, fs, centers, slotLen, colThick).map((row, c) =>
    row
      .filter((st) => stacked || !totalRepeatsDotLabel(cfg, decor, fmt, c, st.text))
      .map((st) => ({ ...st, past: stacked ? 0 : dotLabelReach(cfg, decor, fmt, fs, c, alongOf) })),
  );
}

/**
 * Stacked / clustered / 100% column charts — and, following think-cell's
 * "a bar chart is a rotated column chart" model, the same layouts in
 * horizontal orientation when cfg.horizontal is set.
 */
export function layoutColumns(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const shape = columnShape(cfg);
  const { n, stacked, pct, H, signedTotals, fmt } = shape;
  const fs = style.fontSize;
  const scaleOf = columnScaleOf(cfg, shape);

  const vframe = H
    ? null
    : computeFrame(cfg, style, decor, decor.seriesLabels ? data.series.map(printedSeriesName) : [], scaleOf);
  const frame0 = H ? computeFrameHorizontal(cfg, style, decor) : vframe!.frame;

  // Category slots run along x (vertical) or y (horizontal).
  const catStart = H ? frame0.y : frame0.x;
  const catLen = H ? frame0.h : frame0.w;
  const slotLen = catLen / Math.max(1, n);
  // Excel-style gap width: gap between columns as a % of column width.
  // Default 50 reproduces think-cell's 2/3-of-slot columns.
  const gapWidth = Math.max(0, Math.min(500, cfg.gapWidth ?? 50));
  const colThick = slotLen / (1 + gapWidth / 100);
  // Excel-style clustered overlap (−100…100): fraction each bar overlaps its
  // neighbour. 0 = edge to edge (the historical default).
  const overlapFrac = Math.max(-100, Math.min(100, cfg.overlap ?? 0)) / 100;
  const centers = Array.from({ length: n }, (_, i) => catStart + slotLen * (i + 0.5));

  // Sideways, the totals stand past the ends of the bars, in the strip the frame
  // leaves beside the plot — which gives up the width they ask for (`roomForEnds`).
  // The rows run down y, so the slots above stand whatever the plot's width.
  // A dot's label stands where a total would, so the total starts after it (`dotLabelReach`).
  const sideTotals = totalsPastLabels(cfg, decor, shape, fs, centers, slotLen, colThick, frame0, scaleOf);
  const frame = sideTotals.length ? roomForEnds(cfg, frame0, totalEnds(sideTotals.flat(), scaleOf(frame0))) : frame0;
  const scale: ValueScale = scaleOf(frame);

  // Value coordinate: distance along the value axis from the scale minimum.
  // Vertical charts route through toY so axis breaks apply; horizontal stays linear.
  //
  // CLAMPED either way. `toY` clips to the plot and says why (frame.ts: "every
  // charting tool draws a value above the axis maximum as a bar reaching the top
  // of the plot"), so the vertical branch inherited that and the horizontal one
  // — its own linear map — did not. Pin the axis to 0–100 on revenue data, which
  // the pane invites since "Axis scale min / max" are free-text boxes, and the
  // same config that draws a full-height bar upright drew a 30,128pt one
  // sideways: off the slide, and past the OOXML coordinate limit that makes
  // PowerPoint offer to repair the file.
  const valLen = H ? frame.w : frame.h;
  const qOf = H
    ? (v: number) => Math.max(0, Math.min(valLen, ((v - scale.min) / (scale.max - scale.min || 1)) * valLen))
    : (v: number) => frame.y + frame.h - scale.toY(v);
  const segRect = (catPos: number, thick: number, v0: number, v1: number): Box => {
    const q0 = Math.min(qOf(v0), qOf(v1));
    const q1 = Math.max(qOf(v0), qOf(v1));
    return H
      ? { x: frame.x + q0, y: catPos - thick / 2, w: q1 - q0, h: thick }
      : { x: catPos - thick / 2, y: frame.y + frame.h - q1, w: thick, h: q1 - q0 };
  };

  const nodes: SceneNode[] = H
    ? horizontalChrome(cfg, style, decor, frame, centers, scale, qOf)
    : chromeNodes(cfg, style, decor, frame, centers, scale);
  const zeroQ = qOf(0);
  const y0 = H ? frame.x + zeroQ : frame.y + frame.h - zeroQ;
  const draw: ColumnDraw = {
    cfg,
    style,
    decor,
    shape,
    fs,
    frame,
    centers,
    slotLen,
    colThick,
    overlapFrac,
    qOf,
    segRect,
    dots: { sideways: H, canvasW: cfg.width, series: data.series, frame, qOf, baseline: y0, color: style.text },
    sideTotals,
    nodes,
    columnTop: [],
    drawnTopValue: [],
    seriesLevels: [],
    seriesX: [],
    columnTopX: [],
    lastSegMid: data.series.map(() => null),
    posBounds: [],
    negBounds: [],
  };
  const drawStart = nodes.length;
  for (let c = 0; c < n; c++) drawColumn(draw, c);
  separateDotLabels(nodes, drawStart, frame, stacked ? "bar" : decor.barStyle);

  // Grand total (think-cell 14): one label at the top-right showing the sum of
  // every category total. A FIXED anchor in the de-collision pass, so a tall
  // right-hand column's own (movable) total nudges around it. Vertical only, and
  // never on a 100% chart, where every column totals the same 100%.
  // Drawn only where the band above the plot is ON the canvas. `frame.y` is the
  // title plus the totals row, and this sits `fs * 1.5` above it with no floor —
  // so at a 32pt font on a short frame the whole label was drawn above y=0,
  // 35.8pt past the top of an 80x60 chart. Clamping it down instead would put it
  // in the title, which is the move this engine already measured and reverted
  // for the CAGR caption: a fixed anchor that lands on other text is worse than
  // one that is not drawn. It is a summary of numbers the chart already shows.
  const grandY = frame.y - fs * 1.5;
  if (decor.grandTotal && !pct && !H && n > 0 && grandY >= 0)
    nodes.push(grandTotalNode(signedTotals, frame, grandY, fs, fmt, style));

  const geom = { H, frame, centers, colThick, qOf, slotLen };
  // IBCS variance tier: a strip below the columns showing an actual series'
  // deviation from a reference (plan / previous year) as signed bars from a zero
  // line. Vertical only; the band height was reserved in computeFrame.
  if (decor.variance && !H && vframe && vframe.res.varianceH > 0)
    pushAll(nodes, varianceNodes(cfg, style, fmt, decor.variance, frame, vframe.res.varianceH, geom, nodes.length));

  // `nStacks === 1` and `stacked` are facts about the DATA's shape, so they are
  // read here rather than inside the helper — see `connectorNodes`.
  if (decor.connectors && stacked && shape.nStacks === 1)
    pushAll(nodes, connectorNodes(draw.posBounds, draw.negBounds, n, geom, style, nodes.length));

  if (!H) placeBreakMarker(nodes, drawStart, frame, scale, style, cfg.width);

  // Zero baseline: horizontal line (vertical charts) or vertical line (bars).
  nodes.push(H ? sidewaysBaselineNode(frame, y0, style) : baselineNode(frame, y0, style));

  if (decor.seriesLabels && !H) {
    pushAll(nodes, seriesLabelNodes(cfg, style, nameGutter(frame, cfg, style, decor), draw.lastSegMid));
  }

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => colThick),
      columnTop: draw.columnTop,
      // Stacked keeps the signed total, which IS the drawn column top there.
      // Clustered takes the value `columnTop` was placed at — the tallest bar —
      // because the sum of a clustered category is drawn nowhere on the chart.
      // Two consumers put ink at whatever this says: the Error-row whiskers
      // (`base = a.columnValue[c]`) and `decorations.valueLines: [{mode:"mean"}]`.
      // With the sum, a 3-category 2-series chart anchored its whiskers at
      // y = -3, -80 and -63 on a 300pt canvas, and its mean line at y = -141
      // labelled "Ø 46" against a value axis topping out near 30 — real shapes
      // on the slide ABOVE the chart, since the Office renderer applies no clamp.
      // `decorations.difference`/`cagr` were hit more quietly: their Y came from
      // `columnTop` and their NUMBER from here, so the arrow sat over a +25% rise
      // and read "+29%".
      columnValue: pct ? shape.posTotals : stacked && shape.nStacks === 1 ? signedTotals : draw.drawnTopValue,
      // WHICH OF THOSE ARE MEASUREMENTS. All three arrays above are built with
      // `?? 0`, so a category nobody filled in is a zero here, indistinguishable
      // from a measured one — and the mean value line averaged it in, and
      // counted it in the denominator. See LayoutAnchors. Every layout that
      // builds `columnValue` with `?? 0` has to answer, not only this one: the
      // line family draws `valueLines` too (see `firstSeriesHasData`), and this
      // comment used to say otherwise.
      columnHasData: data.categories.map((_, c) => columnHasData(data.series, c)),
      // What the right-margin names were ANCHORED to, before the spread moved
      // them. The combo re-lays this gutter with its own line names added, and
      // it needs where the columns started, not where they settled.
      seriesLabelAnchors: draw.lastSegMid,
      seriesLevels: draw.seriesLevels,
      seriesX: (stacked && shape.nStacks === 1) || H ? undefined : draw.seriesX,
      columnTopX: stacked && shape.nStacks === 1 ? undefined : draw.columnTopX,
      baselineY: y0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: pct || H ? undefined : scale.toY,
      valueToX: H && !pct ? (v: number) => frame.x + qOf(v) : undefined,
    },
  };
}
