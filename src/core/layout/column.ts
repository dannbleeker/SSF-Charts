import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors, NumberFormat } from "../types";
import { contrastInk, textWidth, type SceneNode, inkLines } from "../scene";
import { authoredDecimals, formatNumber, niceTicks, segmentLabel, tickStepFloor, valueLabelFormat } from "../format";
import { seriesColor } from "../style";
import {
  markReach,
  drawsLogAxis,
  hasPlaceOnAxis,
  onLogAxis,
  baselineNode,
  placeBreakMarker,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  logFloor,
  nameGutter,
  bandFontSize,
  pointLabelNumber,
  pointLabelText,
  roomForEnds,
  valueScale,
  type Frame,
  type ValueScale,
  printedSeriesName,
  notedTotal,
} from "./frame";
import {
  anyColumnHasData,
  columnHasData,
  columnNegativeTotal,
  columnPositiveTotal,
  columnSignedTotal,
  drawnStack,
} from "./totals";
import { segmentOrder } from "./segment-order";
import { maxOf, minOf, pushAll } from "../agg";
import { horizontalChrome, sidewaysBaselineNode } from "./column-chrome";
import { columnBarStyle, markPaint } from "./column-legend";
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

// Re-exported so importers of this module keep working: the combo and the helpers live in their own modules.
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
 * Where a bar sits and how thick it is: the geometry every late block in `layoutColumns` needs and nothing else
 * about the chart. A narrow bundle rather than a context object.
 *
 * `H` rides along because the orientation decides what "thickness" means: in a horizontal chart the category
 * runs down y and the value along x.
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
 * Connector lines between adjacent stacked columns: one per segment boundary, so the development of each segment
 * is easy to follow.
 *
 * The `decor.connectors && stacked && nStacks === 1` gate stays at the call site: two of those three are facts
 * about the DATA's shape rather than about drawing a connector.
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
 * What the chart IS, read off the data before there is a frame to draw it in. Worked out once and shared by the
 * scale, the geometry and every mark.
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

function columnShape(cfg: ChartConfig, decor: Decorations): ColumnShape {
  const { data, kind } = cfg;
  const stacked = kind !== "clustered";
  const pct = kind === "stacked100";
  // Clustered-stacked: series carry stack indices (blank datasheet rows).
  const stackIds = [...new Set(data.series.map((s) => drawnStack(kind, s)))].sort((a, b) => a - b);
  const posTotals = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  const negTotals = data.categories.map((_, c) => columnNegativeTotal(data.series, c));
  const signedTotals = data.categories.map((_, c) => columnSignedTotal(data.series, c));
  const nStacks = stacked ? stackIds.length : 1;
  const stackPos = new Map(stackIds.map((id, i) => [id, i]));
  const stackRows = nStacks > 1 ? stackIds.map((id) => data.series.filter((s) => (s.stack ?? 0) === id)) : [];
  const stackTotals = stackRows.map((own) => data.categories.map((_, c) => columnPositiveTotal(own, c)));
  // The totals that are printed: a stack's own where a category has several, and none on a 100% chart.
  const printed =
    nStacks > 1 ? stackRows.flatMap((own) => data.categories.map((_, c) => columnSignedTotal(own, c))) : signedTotals;
  const noted = notedTotal(cfg, decor);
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
      // An all-negative category has no positive total; normalise against the negative magnitude so its segments
      // fill down to -100% instead of dividing by 0.
      return posTotals[c] > 0 ? posTotals[c] : -negTotals[c];
    }),
    // The numbers printed: a column's sum is none of them, unless its total is asked for.
    fmt: valueLabelFormat(
      [
        ...data.series.flatMap((s) => s.values.filter((v): v is number => v != null)),
        ...(decor.totals && !pct ? printed : []),
        ...(noted == null ? [] : [noted]),
      ],
      cfg.numberFormat,
      drawsLogAxis(cfg),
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
    // Folded, not spread: this array is categories x stacks, which can overflow the argument list and throw
    // RangeError.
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
  // 100% charts: negatives are shares below the zero line, so the axis drops to the most-negative column share
  // (0 when all data is positive).
  const pctNegMin = Math.min(0, minOf(denominators.map((d, c) => (d > 0 ? negTotals[c] / d : 0))));
  // The ceiling is not always 100%: an authored "100% =" denominator can be SMALLER than the column it normalises
  // (a multi-select survey, or a typo), and pinning max at 1 would paint those segments outside the plot. Exactly
  // 1 whenever no column overflows.
  const pctPosMax = Math.max(1, maxOf(denominators.map((d, c) => (d > 0 ? posTotals[c] / d : 0))));
  return (f) => ({
    min: pctNegMin,
    max: pctPosMax,
    percent: true,
    // Clamped to the domain: niceTicks rounds OUTWARD, and a tick outside it maps past the plot.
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
 * The chart's value scale as a function of the frame, because the frame needs it: the value-axis column is sized
 * from the ticks this prints (`computeFrame`), and the scale maps onto the plot the column leaves. Asked twice
 * (at the usual column width, then at the one it settles on); the ticks are the same on both.
 */
function columnScaleOf(cfg: ChartConfig, shape: ColumnShape): (f: Frame) => ValueScale {
  if (shape.pct) return percentScaleOf(shape, cfg.numberFormat);
  const { H } = shape;
  const allValues = cfg.data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const logOn = drawsLogAxis(cfg);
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
 * A bar too thin to pay for the gap would go negative, and a negative-width rect is dropped by SVG and clamped to
 * a sliver by PowerPoint, so the chart would lose its bars while every label still says what they are worth. The
 * gap yields instead, down to half the bar; identical for any bar 2pt or wider.
 */
const withGap = (t: number) => Math.max(t * 0.5, t - 1);

/**
 * The state `layoutColumns` carries from one category to the next: the chart-wide constants every mark reads, and
 * the arrays the loop fills in. One bag on purpose: `drawColumn` and its helpers between them read nearly every
 * field.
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
   * The DATA value `columnTop` is drawn at, per category. The pixel anchor and the number a decoration prints
   * must describe the same mark: on a clustered chart `columnTop` is the tallest single bar, not the sum of every
   * series.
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
    // Key the boundary by SERIES, not push order: a zero/null segment pushes nothing and would shift every later
    // boundary.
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
     * SIGNED, because the segment is drawn signed: clamping a negative segment's fraction to 0 would label a drawn
     * outflow "0%". The bar's positive total stays the denominator, since it is the height the stack reaches. The
     * clamp belongs to geometry, not to labels (the same split `columnHasData` makes for totals).
     */
    fraction: pct ? v : whole > 0 ? raw / whole : null,
    series: printedSeriesName(s),
    category: cfg.data.categories[c],
    fmt,
    // An authored decimals count reaches the value axis through `resolveAxisFormat` and has to reach these too, or
    // a 100% chart labels its axis "25.0%" and its segments "33%" (see `segmentLabel`).
    percentDecimals: authoredDecimals(cfg.numberFormat),
  });
  const along = H ? r.w : r.h; // extent along the value axis
  // A clustered bar the next one overlaps shows only its first `visible` points across the category axis, and the
  // label is centred on that strip: centred on the whole bar it would sit half under the neighbour.
  const across = Math.min(H ? r.h : r.w, visible ?? Infinity);
  // The upright test has NO slack: the label is centred on the bar in a box `r.w + 8` wide, so allowing
  // `textWidth <= across + 2` lets its ink stand proud of the mark on each side, and in a cluster the neighbour's
  // label does the same from the other side. A label that no longer fits is dropped rather than drawn over its
  // neighbour.
  // Sideways every row is as thin as the next, so the size follows the bar: held at `style.fontSize`, one series more
  // took every number off the chart.
  // A label of two lines needs a line more of its bar.
  const need = LABEL_FIT - 1 + inkLines(label);
  const size = H ? bandFontSize(fs, across, need) : fs;
  const fits = H
    ? size > 0 && along >= textWidth(label, size) + 2
    : along >= fs * need && textWidth(label, fs) <= across;
  if (!fits) return null;
  return {
    kind: "text",
    x: r.x - 4,
    y: (H ? r.y + across / 2 : r.y + r.h / 2) - size * 0.75,
    w: H ? r.w + 8 : across + 8,
    h: size * 1.5,
    text: label,
    fontSize: size,
    // Against the painted fill, not the original series colour: a hollow
    // PL/BU bar shows the canvas, and a PY/FC tint is far lighter than `fill`.
    color: contrastInk(paint === "none" ? style.background : paint, style.background),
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
  // Not forced to "bar" when horizontal: a Cleveland dot plot and a dumbbell range chart are normally horizontal,
  // and plain rectangles would lose the connector that carries their meaning. Stacked is excluded, because a stack
  // has no single point to mark.
  const barStyle = columnBarStyle(cfg.kind, decor.barStyle);
  /**
   * A measured zero is a point; a zero-height bar is nothing to draw. `v !== 0` is right for a rectangle, but a
   * dot or lollipop is a point AT the value and zero is an ordinary place on the axis, so a zero somebody
   * measured must not vanish like a cell nobody filled in. `raw != null` still carries the blank, and stacked
   * forces "bar", so a stack's zero segment is unaffected.
   */
  const marksAPoint = barStyle !== "bar";
  // A logarithmic axis has no place for zero or less: a dot on its foot would read as the lowest decade.
  const drawn = raw != null && (marksAPoint ? hasPlaceOnAxis(cfg, raw) : v !== 0);
  const r = drawn ? placeSegment(d, band, si, position, sp, v) : null;
  // Where THIS series' mark ends, in value units: what a level-anchored decoration (difference arrow, callout)
  // points at. Stacked, the far edge of its own segment, up from the baseline or down from it; clustered, each bar
  // stands on the baseline, so the bar's own value (`ups`/`downs` only advance in the stacked branch).
  band.levels[si] = stacked ? (v < 0 ? downs : ups)[sp] : v;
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
        // The label-content dropdown reaches a dot as it reaches a bar.
        label: decor.segmentLabels
          ? pointLabelText(decor, raw!, printedSeriesName(s), cfg.data.categories[c], shape.fmt)
          : null,
        number: pointLabelNumber(decor, raw!, shape.fmt),
        fs: d.fs,
        // A range's dots share the category's own line, whatever number of series there are.
        pitch: barStyle === "range" ? d.slotLen : band.dotPitch,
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
  // `columnHasData` gates BOTH branches below: both print the same number, and a category with nothing in it sums
  // to 0 ("missing cells count as 0", right for the stack's reach, wrong for a label) and would print a total of
  // "0" for an empty column. Gated here so a third branch cannot be added past it.
  if (!columnHasData(cfg.data.series, c)) return [];
  if (H) {
    // Listed above (`sidewaysTotals`), because the frame made room for them.
    return (d.sideTotals[c] ?? []).flatMap((st) => sideTotalNode(st, frame, d.qOf, cfg.width, style) ?? []);
  }
  const text = formatNumber(shape.signedTotals[c], shape.fmt);
  const node = uprightTotalNode(cfg, style, text, c, frame, topQ + markReach(cfg), {
    x: centers[c] - slotLen / 2,
    len: slotLen,
  });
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
      .map((st) => ({
        ...st,
        past: stacked ? 0 : dotLabelReach(cfg, decor, fmt, fs, c, alongOf),
      })),
  );
}

/** What a dot's label is placed by. Upright, the series' names stand past the plot and are the edge of its room. */
function dotContext(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  qOf: (v: number) => number,
  baseline: number,
): DotLabelContext {
  const sideways = !!cfg.horizontal;
  let canvasW = cfg.width;
  if (!sideways && decor.seriesLabels) {
    const gutter = nameGutter(frame, cfg, style, decor);
    canvasW = gutter.x + gutter.w + 4;
  }
  // A range connector runs to the first series' dot, which a logarithmic axis may not have.
  const series = drawsLogAxis(cfg)
    ? cfg.data.series.map((s) => ({ ...s, values: s.values.map(onLogAxis) }))
    : cfg.data.series;
  return { sideways, canvasW, series, frame, qOf, baseline, color: style.text };
}

/**
 * What each column reads as. A 100% chart's tops are shares of each column's own whole (`shareTops`), and its values are
 * the column's total: the negative one where nothing is positive, which is what it draws.
 */
function columnValues(
  shape: Pick<ColumnShape, "pct" | "stacked" | "nStacks" | "posTotals" | "negTotals">,
  signed: number[],
  tops: number[],
): Pick<LayoutAnchors, "columnValue" | "shareTops"> {
  const whole = shape.stacked && shape.nStacks === 1 ? signed : tops;
  const columnValue = shape.pct ? shape.posTotals.map((p, c) => p || shape.negTotals[c]) : whole;
  return { columnValue, shareTops: shape.pct };
}

/**
 * Stacked / clustered / 100% column charts — and, following think-cell's
 * "a bar chart is a rotated column chart" model, the same layouts in
 * horizontal orientation when cfg.horizontal is set.
 */
export function layoutColumns(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const shape = columnShape(cfg, decor);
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

  // Value coordinate: distance along the value axis from the scale minimum. Vertical charts route through toY so
  // axis breaks apply; horizontal stays linear.
  //
  // CLAMPED either way: `toY` clips to the plot, and the horizontal map must too, or a manual scale narrower than
  // the data draws a bar far off the slide and past the OOXML coordinate limit.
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
    dots: dotContext(cfg, style, decor, frame, qOf, y0),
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
  separateDotLabels(nodes, drawStart, frame, stacked ? "bar" : decor.barStyle, H, n, H ? frame.x + zeroQ : y0);

  // Grand total (think-cell 14): one label at the top-right showing the sum of every category total. A FIXED
  // anchor in the de-collision pass, so a tall right-hand column's own (movable) total nudges around it. Vertical
  // only, and never on a 100% chart, where every column totals the same 100%.
  // Drawn only where the band above the plot is ON the canvas: it sits `fs * 1.5` above `frame.y` with no floor.
  // Clamping it down would put it in the title; a fixed anchor that lands on other text is worse than one not
  // drawn, and it only summarises numbers the chart already shows.
  const grandY = frame.y - fs * 1.5;
  if (decor.grandTotal && !pct && !H && anyColumnHasData(data.series, data.categories.length) && grandY >= 0)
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
      // Stacked keeps the signed total, which IS the drawn column top there. Clustered takes the value `columnTop`
      // was placed at (the tallest bar), because the sum of a clustered category is drawn nowhere on the chart, and
      // consumers put ink at whatever this says: the Error-row whiskers, the mean value line, and the number of
      // `decorations.difference` / `cagr`.
      ...columnValues(shape, signedTotals, draw.drawnTopValue),
      // Which of those are measurements: the arrays above are built with `?? 0`, so an unfilled category is a zero
      // here (see LayoutAnchors) and the mean value line must not average it in. Every layout that builds
      // `columnValue` with `?? 0` has to answer this, not only this one.
      columnHasData: data.categories.map((_, c) => columnHasData(data.series, c)),
      // What the right-margin names were ANCHORED to, before the spread moved them: the combo re-lays this gutter
      // with its own line names added and needs where the columns started.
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
