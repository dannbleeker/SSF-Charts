import type { ChartConfig, ChartStyle, Decorations, MarkerSymbol, NumberFormat } from "../types";
import { arrowheadFits, markerScale, markerSymbolOf } from "../geometry";
import {
  extraLinesHeight,
  lineCount,
  textWidth,
  type LineNode,
  type RectNode,
  type SceneNode,
  type TextNode,
} from "../scene";
import { overlaps, tightBox } from "../collide";
import { BoxHash, gridCellRobust } from "../grid";
import {
  chartWideFormat,
  decimalMarkOf,
  formatNumber,
  formatP,
  histogramBins,
  niceTicks,
  tickStepFloor,
  polyTrend,
  resolveFormat,
  resolveAxisFormat,
  trendStats,
  varies,
} from "../format";
import { placeBudget, placeLabels, type Box, type LabelRequest, type Obstacle, type PlacedLabel } from "../labels";
import {
  keyOverlap,
  nodeObstacles,
  pickKeyCorner,
  type KeyCircle,
  type KeyFootprint,
  type KeyObstacles,
} from "./scatter-key";
import { lineMeetsBox } from "./line-labels";
import { spreadAlongAxis } from "../spread";
import { PALETTE, paletteColor } from "../style";
import { flatOver, lerpColor, sequentialScale, zoneFill } from "../color";
import { bandInk } from "../decor";
import {
  printsOnTitle,
  titleInkBottom,
  fitPlot,
  footnoteH,
  titleHeight,
  titleNode,
  legendRowCount,
  legendWrapWalk,
  MIN_PLOT_SIDE,
  MIN_LABEL_FS,
  labelsClear,
  onCanvas,
  stripWidth,
  tickGapScale,
  tickWidthFit,
  bandFontSize,
  widestLine,
} from "./frame";
import type { LayoutResult } from "./column";
import { maxOf, minOf, pushAll } from "../agg";

/**
 * The overlap-relief cap in data units of the spread axis, or null when spread is off. Exported so the footnote
 * quotes exactly the number the layout enforces.
 */
export function spreadCap(cfg: ChartConfig): { axis: "x" | "y"; limit: number } | null {
  const axis = cfg.scatter?.spread;
  if (!axis || (cfg.kind !== "scatter" && cfg.kind !== "bubble")) return null;
  // Quadrants claim which box a point is in, and a nudge could carry a marker across the crossing: spread yields.
  // Returning null also suppresses the footnote, so the chart never promises an approximation it did not make.
  if (cfg.decorations?.quadrants) return null;
  // The cap is measured against the same nice-ticked domain the plot maps, so the disclosed number matches the chart.
  // The unpadded axis: the footnote is reserved before the plot is fitted, so a bubble's padding is not known yet.
  const { ticks } = axisRange(cfg, axis, 0);
  const range = ticks[ticks.length - 1] - ticks[0];
  if (!(range > 0)) return null;
  const limit = cfg.scatter?.spreadLimit ?? range * 0.02;
  return { axis, limit: Math.max(0, Math.min(limit, range * 0.1)) };
}

/**
 * The value domain the plot maps for one axis of a scatter/bubble: the plotted points' coordinates plus the
 * decorations that must stay on-plot (partition lines, a quadrant crossing, axis bands). Shared by the layout and
 * spreadCap.
 *
 * `pad` widens both ends by that many data units: the room a bubble needs so that its centre can stand exactly on its
 * value (see `bubbleClearFrame`). The domain is not anchored to zero, since a scatter is read by position.
 */
export function scatterDomain(cfg: ChartConfig, axis: "x" | "y", pad = 0): [number, number] {
  const xs = findRow(cfg, /^x$/i)?.values ?? [];
  const ys = findRow(cfg, /^y$/i)?.values ?? [];
  // Only points carrying both coordinates are plotted.
  const vals: number[] = [];
  for (let i = 0; i < cfg.data.categories.length; i++) {
    const x = xs[i];
    const y = ys[i];
    if (x == null || y == null) continue;
    vals.push(axis === "x" ? x : y);
  }
  const extra = (findRow(cfg, axis === "x" ? /^x\s*line$/i : /^y\s*line$/i)?.values ?? []).filter(
    (v): v is number => v != null,
  );
  const q = cfg.decorations?.quadrants;
  if (q) extra.push(axis === "x" ? q.x : q.y);
  for (const b of cfg.decorations?.bands ?? []) if (b.axis === axis) extra.push(b.from, b.to);
  const all = [...vals, ...extra].filter((v) => Number.isFinite(v));
  if (!all.length) return [0, 1];
  let lo = minOf(all);
  let hi = maxOf(all);
  if (lo === hi) {
    const flat = Math.abs(lo) > 1e-9 ? Math.abs(lo) * 0.1 : 1;
    lo -= flat;
    hi += flat;
  }
  return [lo - pad, hi + pad];
}

/**
 * The ticks of one axis, and the value range the plot maps between its two ends.
 *
 * Normally the range is the first and last tick. Where the data stays on one side of zero and only a bubble's
 * padding (`pad`) crosses it, the ticks stop at zero (no negative labels for positive data) and the range still runs
 * the padding past it, so the centre of a bubble on the edge value stands on its value (see `bubbleClearFrame`).
 */
function axisRange(cfg: ChartConfig, axis: "x" | "y", pad: number): { ticks: number[]; lo: number; hi: number } {
  const [dataLo, dataHi] = scatterDomain(cfg, axis);
  const [lo, hi] = scatterDomain(cfg, axis, pad);
  const positive = pad > 0 && dataLo >= 0 && lo < 0;
  const negative = pad > 0 && dataHi <= 0 && hi > 0;
  const ticks = niceTicks(positive ? 0 : lo, negative ? 0 : hi, 5, tickStepFloor(cfg.numberFormat));
  return { ticks, lo: positive ? lo : ticks[0], hi: negative ? hi : ticks[ticks.length - 1] };
}

/** Width of the continuous-color gradient bar; the group legend clears it. */
const COLOR_BAR_W = 90;

/**
 * A point's group id as a whole number >= 1. Anything unusable (blank, 0, negative, NaN) reads as group 1, the bucket
 * a point with no Group row falls into. Every consumer indexes with it (palette, marker, legend), so it is
 * normalised once here.
 */
function groupOf(v: number | null | undefined): number {
  const g = Math.round(Number(v ?? 1));
  return Number.isFinite(g) && g >= 1 ? g : 1;
}

/**
 * A point mark of the given shape with the same area as a circle of radius `r`, the data radius (`markerScale`
 * evens the shapes out, so a star does not read as a smaller value than a square). "circle" and "square" resolve to
 * the ellipse and rect the scene already has; the other shapes become SymbolNodes.
 */
function markerNode(
  shape: MarkerSymbol,
  cx: number,
  cy: number,
  r: number,
  fill: string,
  stroke: string,
  strokeWidth: number,
  name: string,
): SceneNode {
  const m = markerExtent(shape, r);
  if (shape === "circle") return { kind: "ellipse", cx, cy, rx: m, ry: m, fill, stroke, strokeWidth, name };
  if (shape === "square")
    return { kind: "rect", x: cx - m, y: cy - m, w: m * 2, h: m * 2, fill, stroke, strokeWidth, name };
  return { kind: "symbol", shape, cx, cy, size: m, fill, stroke, strokeWidth, name };
}

/** Drawn half-extent of a marker whose data radius is `r`. */
const markerExtent = (shape: MarkerSymbol, r: number) => r * markerScale(shape);

/**
 * The fill, outline colour and outline width a point is drawn with. `size` is the bubble's Size cell, and is null on
 * a scatter, which has no Size row.
 *
 * A negative Size is drawn as an outline: a pale body inside a solid ring in the point's own colour, because the
 * radius takes |Size| and colour is the only thing left to carry the sign. Pale rather than `fill: "none"`, since a
 * marker symbol has no unfilled form in the PowerPoint renderers.
 */
function bubblePaint(size: number | null, fill: string, background: string): [string, string, number] {
  return size != null && size < 0
    ? [lerpColor(background, flatOver(fill, background), 0.18), fill, 1.5]
    : [fill, background, 1];
}

/**
 * The part of a segment that lies between `top` and `bot`, or null when none of it does. Clipped, not clamped:
 * moving an endpoint onto the boundary would bend a fit line whose slope is the claim.
 */
function clipToPlotY(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  top: number,
  bot: number,
): { x1: number; y1: number; x2: number; y2: number } | null {
  const dy = y2 - y1;
  let t0 = 0;
  let t1 = 1;
  if (dy === 0) {
    if (y1 < top || y1 > bot) return null;
  } else {
    const ta = (top - y1) / dy;
    const tb = (bot - y1) / dy;
    t0 = Math.max(0, Math.min(ta, tb));
    t1 = Math.min(1, Math.max(ta, tb));
    if (!(t1 > t0)) return null;
  }
  const lerp = (a: number, b: number, t: number) => a + (b - a) * t;
  return {
    x1: lerp(x1, x2, t0),
    y1: lerp(y1, y2, t0),
    x2: lerp(x1, x2, t1),
    y2: lerp(y1, y2, t1),
  };
}

/** A rectangle in chart coordinates. */
type PlotRect = { x: number; y: number; w: number; h: number };

/**
 * One axis of the plot: its ticks, the scale that maps a value to a coordinate, the domain those ticks span, and the
 * format its labels are drawn in. A per-axis bundle, so a helper takes `(x, y)` instead of ten loose locals.
 */
interface ScatterAxis {
  /** The nice ticks, ascending. `ticks.length - 1` is the interval count. */
  ticks: number[];
  /** Value to coordinate. */
  to: (v: number) => number;
  /** The domain actually plotted: the first and last tick, widened past them by a bubble chart's padding. */
  lo: number;
  hi: number;
  fmt: NumberFormat;
}

/** The quadrant preset: one X/Y crossing, four tinted zones with corner labels, and the crossing lines. */
function quadrantNodes(
  q: NonNullable<Decorations["quadrants"]>,
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
  style: ChartStyle,
  fs: number,
): SceneNode[] {
  const out: SceneNode[] = [];
  const { x: qx, y: qy, labels } = q;
  const cx = Math.max(plot.x, Math.min(plot.x + plot.w, x.to(qx)));
  const cy = Math.max(plot.y, Math.min(plot.y + plot.h, y.to(qy)));
  const zones: { x: number; y: number; w: number; h: number }[] = [
    { x: plot.x, y: plot.y, w: cx - plot.x, h: cy - plot.y }, // TL
    { x: cx, y: plot.y, w: plot.x + plot.w - cx, h: cy - plot.y }, // TR
    { x: plot.x, y: cy, w: cx - plot.x, h: plot.y + plot.h - cy }, // BL
    { x: cx, y: cy, w: plot.x + plot.w - cx, h: plot.y + plot.h - cy }, // BR
  ];
  zones.forEach((z, i) => {
    if (z.w <= 0 || z.h <= 0) return;
    // Checkerboard tint so adjacent zones read as distinct regions.
    out.push({
      kind: "rect",
      ...z,
      fill: zoneFill(style.background, i === 0 || i === 3 ? "#f2f1ec" : "#faf9f6"),
      name: `quadrant-${i}`,
    });
    const label = labels?.[i];
    // A quadrant label fits its own zone: shrunk to it, and below `MIN_LABEL_FS` dropped, since the tint still shows
    // the four zones. The width has no floor, because a floor that raised it would put ink past the zone's edge.
    const room = z.w - 8;
    // And in height: a crossing near an end of an axis leaves a sliver, whose name would stand on the axis' numbers.
    const lines = lineCount(label ?? "");
    let qf = Math.min(fs * 0.9, (z.h - 2) / (1.2 + extraLinesHeight(lines, 1)));
    if (label) while (qf > MIN_LABEL_FS && textWidth(label, qf, true) > room) qf = Math.max(MIN_LABEL_FS, qf - 0.5);
    if (label && qf >= Math.min(MIN_LABEL_FS, fs * 0.9) && textWidth(label, qf, true) <= room) {
      out.push({
        kind: "text",
        x: z.x + 4,
        y: z.y + 2,
        w: room,
        h: lines > 1 ? qf * 1.2 + extraLinesHeight(lines, qf) : (fs * 1.3 * qf) / (fs * 0.9),
        text: label,
        fontSize: qf,
        bold: true,
        color: style.mutedText,
        align: i === 1 || i === 3 ? "right" : "left",
        valign: "top",
        name: `quadrant-label-${i}`,
      });
    }
  });
  out.push(
    {
      kind: "line",
      x1: cx,
      y1: plot.y,
      x2: cx,
      y2: plot.y + plot.h,
      stroke: style.mutedText,
      strokeWidth: 1,
      dash: [3, 2],
      name: "quadrant-x",
    },
    {
      kind: "line",
      x1: plot.x,
      y1: cy,
      x2: plot.x + plot.w,
      y2: cy,
      stroke: style.mutedText,
      strokeWidth: 1,
      dash: [3, 2],
      name: "quadrant-y",
    },
  );
  return out;
}

/**
 * A quadrant's name stands in a corner of its zone that no mark and none of the `texts` covers: its own top corner,
 * the zone's other top corner, then its bottom corners, then under or over a text it met in one of them. With all of
 * it covered it stays.
 */
function settleQuadrantNames(quadrants: readonly SceneNode[], marks: Box[], texts: readonly Box[] = []): void {
  const hash = new BoxHash<Box>(gridCellRobust(marks));
  for (const m of marks) hash.insert(m, m);
  // The round mark itself, not the corners of the square around it.
  const covers = (ink: Box, m: Box) => {
    const cx = m.x + m.w / 2;
    const cy = m.y + m.h / 2;
    const dx = cx - Math.min(Math.max(cx, ink.x), ink.x + ink.w);
    const dy = cy - Math.min(Math.max(cy, ink.y), ink.y + ink.h);
    return dx * dx + dy * dy < (m.w / 2) ** 2;
  };
  let zone: RectNode | undefined;
  for (const name of quadrants) {
    // A zone is followed by its own name.
    if (name.kind === "rect" && /^quadrant-\d$/.test(name.name ?? "")) zone = name;
    if (name.kind !== "text" || !zone || !/^quadrant-label-\d$/.test(name.name ?? "")) continue;
    const home = { align: name.align, valign: name.valign, y: name.y };
    const other = name.align === "left" ? "right" : "left";
    const spots: [TextNode["align"], boolean, number?][] = [
      [name.align, true],
      [other, true],
      [name.align, false],
      [other, false],
    ];
    const corners = spots.length;
    for (let i = 0; i < spots.length; i++) {
      const [align, top, at] = spots[i];
      name.align = align;
      name.valign = top ? "top" : "bottom";
      name.y = at ?? (top ? zone.y + 2 : zone.y + zone.h - 2 - name.h);
      const ink = tightBox(name);
      if (
        ink.y >= zone.y &&
        ink.y + ink.h <= zone.y + zone.h &&
        !hash.some(ink, (m) => covers(ink, m)) &&
        !texts.some((t) => overlaps(ink, t))
      )
        break;
      if (i < corners)
        for (const t of texts)
          if (overlaps(ink, t)) spots.push([align, true, t.y + t.h + 2], [align, false, t.y - 2 - name.h]);
      Object.assign(name, home);
    }
  }
}

/** Background bands (both axes in value units), behind gridlines and points. */
function bandNodes(
  { bands = [], quadrants }: Decorations,
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
  style: ChartStyle,
  fs: number,
): SceneNode[] {
  const out: SceneNode[] = [];
  // Every stripe first and then every name: a later stripe would paint over an earlier name.
  const names: SceneNode[] = [];
  bands.forEach((band, i) => {
    const clampX = (v: number) => Math.max(plot.x, Math.min(plot.x + plot.w, x.to(v)));
    const clampY = (v: number) => Math.max(plot.y, Math.min(plot.y + plot.h, y.to(v)));
    const r =
      band.axis === "x"
        ? {
            x: Math.min(clampX(band.from), clampX(band.to)),
            y: plot.y,
            w: Math.abs(clampX(band.to) - clampX(band.from)),
            h: plot.h,
          }
        : {
            x: plot.x,
            y: Math.min(clampY(band.from), clampY(band.to)),
            w: plot.w,
            h: Math.abs(clampY(band.to) - clampY(band.from)),
          };
    if (r.w <= 0 || r.h <= 0) return;
    // Stronger than the zones it is drawn over, two of which have the usual tint.
    const fill = band.color ?? zoneFill(style.background, quadrants ? "#e4e2da" : "#f2f1ec");
    out.push({ kind: "rect", ...r, fill, name: `band-${i}` });
    if (band.label) {
      names.push({
        kind: "text",
        x: r.x + 3,
        y: r.y + 1,
        w: Math.max(20, r.w - 6),
        h: fs * 1.3,
        text: band.label,
        fontSize: fs * 0.9,
        color: bandInk(style, flatOver(fill, style.background)),
        align: "left",
        valign: "top",
        name: `band-label-${i}`,
      });
    }
  });
  pushAll(out, names);
  return out;
}

/**
 * The trail through the points in datasheet order, with a direction arrowhead at each segment midpoint. Returned
 * rather than pushed, so the caller keeps the z-order.
 */
function trajectoryNodes(
  pts: readonly ScatterPoint[],
  /** Where the markers are drawn: the trail runs through them, spread or not. */
  place: ReturnType<typeof markerPlacement>,
  style: ChartStyle,
  cfg: ChartConfig,
): SceneNode[] {
  const out: SceneNode[] = [];
  for (let i = 0; i < pts.length - 1; i++) {
    const ax = place.px(pts[i], i);
    const ay = place.py(pts[i], i);
    const bx = place.px(pts[i + 1], i + 1);
    const by = place.py(pts[i + 1], i + 1);
    out.push({
      kind: "line",
      x1: ax,
      y1: ay,
      x2: bx,
      y2: by,
      stroke: style.mutedText,
      strokeWidth: 1.5,
      name: `trajectory-${i}`,
    });
    const angle = (Math.atan2(by - ay, bx - ax) * 180) / Math.PI;
    // The direction glyph, where it fits: its tip is the segment's midpoint, so on a path along the plot's top edge it
    // could land off the canvas. Dropped rather than moved, since an arrowhead off its own segment points the wrong
    // way; the segment's line is drawn either way.
    if (arrowheadFits((ax + bx) / 2, (ay + by) / 2, 4, angle, cfg.width, cfg.height))
      out.push({
        kind: "arrowhead",
        x: (ax + bx) / 2,
        y: (ay + by) / 2,
        angle,
        size: 4,
        fill: style.mutedText,
        name: `trajectory-head-${i}`,
      });
  }
  return out;
}

/**
 * The counts of a marginal histogram, and where its bars stand along the axis.
 *
 * The bin count is a multiple of the axis's tick intervals, so every tick is a bin edge and a bar reads straight
 * against the scale. The multiplier stays at most 2: more sub-bins make bars a few points wide.
 */
function tickBins(
  values: number[],
  axis: ScatterAxis,
  binMult: number,
): { counts: number[]; at: number; step: number } {
  // From the first tick to the last. A bubble chart's plot begins a little before its first tick, for the room a bubble needs.
  const first = axis.ticks[0];
  const last = axis.ticks[axis.ticks.length - 1];
  const counts = histogramBins(values, first, last, (axis.ticks.length - 1) * binMult);
  const span = axis.hi - axis.lo;
  return { counts, at: (first - axis.lo) / span, step: (last - first) / span / counts.length };
}

/**
 * The histograms in the gutters: X over the plot and Y to its right, on the bins of `tickBins`.
 * `fill` is passed already mixed: it is the only thing wanted from `style` and `cfg` together.
 */
function marginalNodes(
  pts: readonly { x: number; y: number }[],
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
  gutter: { top: number; right: number },
  fill: string,
): SceneNode[] {
  const out: SceneNode[] = [];
  const binMult = pts.length >= 15 ? 2 : 1;
  if (gutter.top > 0) {
    const { counts, at, step } = tickBins(
      pts.map((p) => p.x),
      x,
      binMult,
    );
    const peak = Math.max(1, maxOf(counts));
    const bw = plot.w * step;
    counts.forEach((n, i) => {
      if (!n) return;
      const h = (n / peak) * (gutter.top - 5);
      out.push({
        kind: "rect",
        x: plot.x + at * plot.w + i * bw,
        y: plot.y - 3 - h,
        w: Math.max(0.5, bw - 1),
        h,
        fill,
        name: `marginal-x-${i}`,
      });
    });
  }
  if (gutter.right > 0) {
    const { counts, at, step } = tickBins(
      pts.map((p) => p.y),
      y,
      binMult,
    );
    const peak = Math.max(1, maxOf(counts));
    const bh = plot.h * step;
    counts.forEach((n, i) => {
      if (!n) return;
      const w = (n / peak) * (gutter.right - 5);
      // Bin 0 is the bottom of the y axis, so it is the LAST band down the plot.
      out.push({
        kind: "rect",
        x: plot.x + plot.w + 3,
        y: plot.y + plot.h - at * plot.h - (i + 1) * bh,
        w,
        h: Math.max(0.5, bh - 1),
        fill,
        name: `marginal-y-${i}`,
      });
    });
  }
  return out;
}

/**
 * Gridlines, tick labels and the two spines, for both axes. The parameters are `xAxis` / `yAxis` because the y loop
 * declares its own `const y`, which a parameter `y` would shadow.
 */
function axisNodes(
  xAxis: ScatterAxis,
  yAxis: ScatterAxis,
  plot: PlotRect,
  style: ChartStyle,
  fs: number,
  cfg: ChartConfig,
): SceneNode[] {
  const out: SceneNode[] = [];
  // How much of the chart font a tick strip may take, from the gap between its own ticks (`tickGapScale`).
  const gapScale = (vals: number[], to: (v: number) => number, span: number, want: (t: number) => number) =>
    tickGapScale(fs * 0.9, vals, to, span, want);

  // The size each axis's tick labels are drawn at, bound by the spacing between adjacent ticks (1 where they already
  // clear each other). Zero where the spacing cannot pay for a legible label: the labels are then dropped, not drawn
  // at one point, and the gridlines still carry the scale.
  const yTickScale = gapScale(yAxis.ticks, yAxis.to, plot.h, () => fs * 1.4);
  // The width fit of the y labels' box, which `layoutScatter` sized from them: 1 while the column could be made wide
  // enough, otherwise the axis shrinks together and a label that would need less than the floor is left out.
  const yFit = tickWidthFit(
    yAxis.ticks.map((t) => formatNumber(t, yAxis.fmt)),
    fs * 0.9 * yTickScale,
    plot.x - 4,
  );
  const yDrawScale = yTickScale * yFit.scale;
  // The centre each x label is drawn at, at a size: on its tick, the first kept off the y axis's gutter and the last
  // kept on the canvas (`onCanvas`). One function for the fit and the draw, since the nudge moves a label toward its
  // neighbour and the fit has to be asked where the label ends up.
  const xCentre = (t: number, s: number) => {
    const half = textWidth(formatNumber(t, xAxis.fmt), fs * 0.9 * s) / 2;
    return onCanvas(Math.max(xAxis.to(t), plot.x + half), half, cfg.width);
  };
  // The x strip's size after the origin nudge is paid for. The first label is nudged right and the last left, which
  // closes the gap `gapScale` opened, and one shift for the whole strip would push the other end off. So the strip
  // shrinks until the nudged layout clears, and drops the numbers if it cannot. Stepped by a twentieth of the size,
  // because the nudge depends on the width, which depends on the size.
  const xTickScale = (() => {
    const want = (t: number) => textWidth(formatNumber(t, xAxis.fmt), fs * 0.9) + 2;
    let scale = gapScale(xAxis.ticks, xAxis.to, plot.w, want);
    if (scale <= 0 || xAxis.ticks.length < 2) return scale;
    // Where each label's ink actually lands at this size, nudge included.
    const clears = (s: number) =>
      labelsClear(
        xAxis.ticks.map((t) => xCentre(t, s)),
        xAxis.ticks.map((t) => textWidth(formatNumber(t, xAxis.fmt), fs * 0.9 * s)),
        1,
      );
    while (scale > 0 && !clears(scale)) {
      scale -= 0.05;
      if (fs * 0.9 * scale < MIN_LABEL_FS) return 0;
    }
    return scale;
  })();
  for (const [ti, t] of yAxis.ticks.entries()) {
    const y = yAxis.to(t);
    out.push({
      kind: "line",
      x1: plot.x,
      y1: y,
      x2: plot.x + plot.w,
      y2: y,
      stroke: style.gridline,
      strokeWidth: 0.75,
      name: "gridline-y",
    });
    // Not into the title's band, where `fitPlot` can squeeze the plot. Per tick, so the lower ones still show.
    if (yTickScale > 0 && yFit.keep[ti] && !printsOnTitle(cfg, style, y - fs * 0.7 * yDrawScale)) {
      out.push({
        kind: "text",
        x: 0,
        y: y - fs * 0.7 * yDrawScale,
        w: plot.x - 4,
        h: fs * 1.4 * yDrawScale,
        text: formatNumber(t, yAxis.fmt),
        fontSize: fs * 0.9 * yDrawScale,
        color: style.mutedText,
        align: "right",
        valign: "middle",
        name: "y-axis",
      });
    }
  }
  if (xTickScale > 0) {
    for (const t of xAxis.ticks) {
      // A tick label is centred on its tick, so the origin's label would hang into the y axis's gutter: it is nudged
      // right by the overlap, and the last one left by its overhang (`xCentre`). A label that clears both stays put.
      const at = xCentre(t, xTickScale);
      // The x strip sits under the plot; where a squeezed plot reaches the title's band the whole row goes.
      if (printsOnTitle(cfg, style, plot.y + plot.h + 2)) break;
      out.push({
        kind: "text",
        x: at - 24,
        y: plot.y + plot.h + 2,
        w: 48,
        h: fs * 1.4 * xTickScale,
        text: formatNumber(t, xAxis.fmt),
        fontSize: fs * 0.9 * xTickScale,
        color: style.mutedText,
        align: "center",
        valign: "top",
        name: "x-axis",
      });
    }
  }
  const zeroSpineX = Math.max(plot.x, Math.min(plot.x + plot.w, xAxis.to(0)));
  out.push(
    {
      kind: "line",
      x1: plot.x,
      y1: plot.y + plot.h,
      x2: plot.x + plot.w,
      y2: plot.y + plot.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "baseline",
    },
    {
      kind: "line",
      // Clamped on both sides: an all-negative x axis would otherwise put the spine past the canvas edge.
      x1: zeroSpineX,
      y1: plot.y,
      x2: zeroSpineX,
      y2: plot.y + plot.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "y-axis-line",
    },
  );
  return out;
}

/**
 * The y axis's column: 34pt while its widest label fits the 30pt box beside the plot, and the measured text when it
 * does not (see `stripWidth`). Priced at the largest size the labels are ever drawn at, `fs * 0.9`, because their
 * drawn size depends on the plot's height, which depends on the legend, which wraps within this width.
 */
function yAxisColumn(yTicks: number[], yFmt: NumberFormat, fs: number, width: number): number {
  const ink = Math.max(0, maxOf(yTicks.map((t) => textWidth(formatNumber(t, yFmt), fs * 0.9))));
  return stripWidth(34, 30, ink, 4, width * 0.4);
}

/** One plotted point: the category's label, both coordinates, and the optional Size / Group / Color cells. */
interface ScatterPoint {
  label: string;
  x: number;
  y: number;
  size: number | null;
  group: number;
  color: number | null;
}

/** The datasheet row named by `re` (matched on its trimmed name), if there is one. */
const findRow = (cfg: ChartConfig, re: RegExp) => cfg.data.series.find((s) => re.test(s.name.trim()));

/**
 * The plotted points (those carrying both coordinates) and the rows that decorate them: partition lines, and whether
 * a `Trend` row asks for a fit.
 */
function readScatterPoints(cfg: ChartConfig): {
  pts: ScatterPoint[];
  xLines: number[];
  yLines: number[];
  wantTrend: boolean;
} {
  const { data } = cfg;
  const xs = findRow(cfg, /^x$/i)?.values ?? [];
  const ys = findRow(cfg, /^y$/i)?.values ?? [];
  const sizes = cfg.kind === "bubble" ? (findRow(cfg, /^size$/i)?.values ?? []) : [];
  const groups = findRow(cfg, /^group$/i)?.values ?? [];
  // A numeric "Color" row encodes a third/fourth variable on a sequential ramp.
  const colorVals = findRow(cfg, /^colou?r$/i)?.values ?? [];
  const xLines = (findRow(cfg, /^x\s*line$/i)?.values ?? []).filter((v): v is number => v != null);
  const yLines = (findRow(cfg, /^y\s*line$/i)?.values ?? []).filter((v): v is number => v != null);
  const wantTrend = (findRow(cfg, /^trend$/i)?.values ?? []).some((v) => v != null);

  const pts = data.categories
    .map((label, i) => ({
      label,
      x: xs[i],
      y: ys[i],
      size: sizes[i] ?? null,
      group: groupOf(groups[i]),
      color: colorVals[i] ?? null,
    }))
    .filter((p): p is typeof p & { x: number; y: number } => p.x != null && p.y != null);
  return { pts, xLines, yLines, wantTrend };
}

/** A continuous colour ramp over a "Color" row: its extent and the value → colour map. */
interface ColorScale {
  min: number;
  max: number;
  of: (v: number) => string;
}

/** How a point says which group it is in: colour (or the ramp), and optionally a shape per group. */
interface PointEncoding {
  /** Shape per group, cycled like the palette. Null => every point a circle. */
  markers: MarkerSymbol[] | null;
  markerFor: (group: number) => MarkerSymbol;
  /** Continuous colour scale (a "Color" row): supersedes group colouring and swaps the chip legend for a gradient. */
  colorScale: ColorScale | null;
}

function pointEncoding(cfg: ChartConfig, style: ChartStyle, pts: readonly ScatterPoint[]): PointEncoding {
  // Shape per group, cycled like the palette; off means every point is a circle.
  const markers = cfg.scatter?.markers?.length ? cfg.scatter.markers : null;
  // Narrowed, not trusted: `markers` is config and MarkerSymbol is erased at runtime, so an unknown name would throw.
  const markerFor = (group: number): MarkerSymbol =>
    markers ? markerSymbolOf(markers[(group - 1) % markers.length]) : "circle";
  // A continuous colour scale (a "Color" row) supersedes group colouring and swaps the chip legend for a gradient.
  const colorNums = pts.map((p) => p.color).filter((v): v is number => v != null);
  const colorScale =
    colorNums.length > 0
      ? {
          min: minOf(colorNums),
          max: maxOf(colorNums),
          // From a tint a small dot can be seen in: a map's palest tile has its neighbours round it, a dot only the slide.
          of: sequentialScale(
            minOf(colorNums),
            maxOf(colorNums),
            (cfg.style?.palette ?? PALETTE)[0],
            style.background,
            0.45,
          ),
        }
      : null;
  return { markers, markerFor, colorScale };
}

/** Where the plot sits, what chrome was reserved around it, and the two axes it maps. */
interface ScatterFrame {
  titleH: number;
  /**
   * Where the legends hang from: the fitted plot's top, not `chromeTop`, because `fitPlot` can move the plot up on a
   * frame too short for its chrome.
   */
  legendTop: number;
  showGroupLegend: boolean;
  /** Height of the top and width of the right marginal gutter (0 = none). */
  mTop: number;
  mRight: number;
  plot: PlotRect;
  xAxis: ScatterAxis;
  yAxis: ScatterAxis;
}

/**
 * Reserves the title, the legend rows and the marginal gutters, fits the plot
 * into what is left, and builds the two axes over the data-driven domain.
 */
function scatterFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  pts: readonly ScatterPoint[],
  { colorScale, markers }: PointEncoding,
  pad: { x: number; y: number } = { x: 0, y: 0 },
): ScatterFrame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  // The axis domain is data-driven (`scatterDomain`) and asked here, before the plot, because the y gutter is sized
  // from the labels these ticks print.
  const xRange = axisRange(cfg, "x", pad.x);
  const yRange = axisRange(cfg, "y", pad.y);
  const xTicks = xRange.ticks;
  const yTicks = yRange.ticks;
  const xFmt = resolveAxisFormat(xTicks, cfg.numberFormat);
  const yFmt = resolveAxisFormat(yTicks, cfg.numberFormat);
  const axisW = yAxisColumn(yTicks, yFmt, fs, cfg.width);
  // With a colour ramp the groups are named only where each has a shape of its own, beside the ramp's bar.
  const multiGroup = (!colorScale || !!markers) && new Set(pts.map((p) => p.group)).size > 1;
  // A gutter costs real space: where what is left would stop being a chart, the marginals are dropped, not the plot.
  // Declared here because the legend decision needs the same floor.
  const MIN_PLOT = 60;
  // Marginal gutters scale with the font size. The right one narrows the legend's rows as it narrows the plot.
  const GUT = fs * 3.4;
  const wantMx = decor.marginals === "x" || decor.marginals === "both";
  const wantMy = decor.marginals === "y" || decor.marginals === "both";
  const bodyW = cfg.width - axisW - 8;
  const mRight = wantMy && bodyW - GUT >= MIN_PLOT ? GUT : 0;
  // Rows, not one row: this legend is hand-rolled and wraps. The width has no floor: flooring a width up reserves
  // less, not more.
  const groupLegendRows = multiGroup
    ? legendRowCount(
        [...new Set(pts.map((p) => p.group))].filter((g) => g !== undefined).map((g) => `Group ${g}`),
        fs,
        colorScale ? COLOR_BAR_W + 16 : 0,
        Math.max(1, bodyW - mRight),
      )
    : 0;
  // A wrapped group legend that would eat the chart is dropped rather than drawn over what is left; following the
  // fitted plot, as `legendTop` does, cannot save it.
  const legendWant = multiGroup ? fs * 1.8 * Math.max(1, groupLegendRows) : 0;
  const roomForLegend = cfg.height - titleH - 6 - fs * 1.6 - footnoteH(cfg, style, decor) - MIN_PLOT;
  const showGroupLegend = legendWant <= Math.max(roomForLegend, colorScale ? fs * 1.8 : 0) || legendWant === 0;
  const legendH = Math.max(showGroupLegend ? legendWant : 0, colorScale ? fs * 1.8 : 0);
  // The top y tick sits on the plot's top edge, so its label ink reaches 0.4 of the font above it: keep that room.
  const chromeTop = Math.max(titleH + 6 + legendH, fs * 0.4);
  // NB: do not rewrite bodyH in terms of chromeTop: float subtraction is not associative, and the result differs for
  // many font sizes.
  const bodyH = cfg.height - titleH - 6 - legendH - fs * 1.6 - footnoteH(cfg, style, decor);
  const mTop = wantMx && bodyH - GUT >= MIN_PLOT ? GUT : 0;
  const plot = fitPlot(cfg, {
    x: axisW,
    y: chromeTop + mTop,
    w: bodyW - mRight,
    h: bodyH - mTop,
  });

  const { lo: x0, hi: x1 } = xRange;
  const { lo: y0, hi: y1 } = yRange;
  const toX = (v: number) => plot.x + ((v - x0) / (x1 - x0 || 1)) * plot.w;
  const toY = (v: number) => plot.y + plot.h - ((v - y0) / (y1 - y0 || 1)) * plot.h;
  return {
    titleH,
    legendTop: plot.y - mTop,
    showGroupLegend,
    mTop,
    mRight,
    plot,
    xAxis: { ticks: xTicks, to: toX, lo: x0, hi: x1, fmt: xFmt },
    yAxis: { ticks: yTicks, to: toY, lo: y0, hi: y1, fmt: yFmt },
  };
}

/** Partition lines (dashed) at fixed x / y values. */
function partitionLineNodes(
  xLines: readonly number[],
  yLines: readonly number[],
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
  style: ChartStyle,
): SceneNode[] {
  const out: SceneNode[] = [];
  for (const v of xLines) {
    const px = x.to(v);
    out.push({
      kind: "line",
      x1: px,
      y1: plot.y,
      x2: px,
      y2: plot.y + plot.h,
      stroke: style.mutedText,
      strokeWidth: 1,
      dash: [3, 2],
      name: "x-line",
    });
  }
  for (const v of yLines) {
    const py = y.to(v);
    out.push({
      kind: "line",
      x1: plot.x,
      y1: py,
      x2: plot.x + plot.w,
      y2: py,
      stroke: style.mutedText,
      strokeWidth: 1,
      dash: [3, 2],
      name: "y-line",
    });
  }
  return out;
}

/** A straight OLS fit across the plot with its R² (and p) stated beside the line's end. */
function linearTrendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: ScatterPoint[],
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
): SceneNode[] {
  const fs = style.fontSize;
  const out: SceneNode[] = [];
  const mx = pts.reduce((s, p) => s + p.x, 0) / pts.length;
  const my = pts.reduce((s, p) => s + p.y, 0) / pts.length;
  const sxx = pts.reduce((s, p) => s + (p.x - mx) ** 2, 0);
  if (!varies(pts.map((p) => p.x)) || !(sxx > 0)) return out;
  const slope = pts.reduce((s, p) => s + (p.x - mx) * (p.y - my), 0) / sxx;
  const at = (v: number) => my + slope * (v - mx);
  // Clipped to the plot, not clamped: the line spans the padded nice-tick ends, and the decorations that widen the
  // domain (`X line` rows, x bands, a quadrant crossing) would extrapolate y far off the canvas, while clamping would
  // bend a straight fit. Only y needs it, since x runs between the plot's own edges.
  const seg = clipToPlotY(x.to(x.lo), y.to(at(x.lo)), x.to(x.hi), y.to(at(x.hi)), plot.y, plot.y + plot.h);
  if (seg) {
    out.push({
      kind: "line",
      ...seg,
      stroke: style.negative,
      strokeWidth: 1.25,
      dash: [4, 2],
      name: "trend",
    });
  }
  const stats = trendStats(pts);
  // The chart's locale, for both numbers.
  const loc = cfg.numberFormat?.locale;
  const note =
    stats &&
    trendNote(
      `R² = ${formatNumber(stats.r2, { decimals: 2, locale: loc })}`,
      stats.p != null ? `, p ${formatP(stats.p, loc)}` : "",
      fs,
      plot.w,
    );
  if (note) {
    const { label, size, w, h } = note;
    const endY = y.to(at(x.hi));
    out.push({
      kind: "text",
      x: plot.x + plot.w - w,
      y: Math.max(plot.y, Math.min(plot.y + plot.h - h, endY + (slope >= 0 ? fs * 0.4 : -fs * 1.7))),
      w,
      h,
      text: label,
      fontSize: size,
      color: style.negative,
      align: "right",
      valign: "middle",
      name: "trend-stats",
    });
  }
  return out;
}

/**
 * The trend's note, fitted to the plot: shrunk to its width; `extra` (the p value, the degree) left off where both do not
 * fit even then; null where R² alone does not, which leaves the line to say it.
 */
function trendNote(r2: string, extra: string, fs: number, room: number) {
  const full = fs * 0.9;
  const floor = Math.min(MIN_LABEL_FS, full);
  for (const label of extra ? [r2 + extra, r2] : [r2]) {
    let size = full;
    while (size > floor && textWidth(label, size) + 4 > room) size = Math.max(floor, size - 0.5);
    const w = textWidth(label, size) + 4;
    // The box keeps its proportion to the letters, so an unshrunk note stands as it always did.
    if (w <= room) return { label, size, w, h: (size / full) * fs * 1.3 };
  }
  return null;
}

/** A polynomial fit of the given degree, drawn as a sampled curve with its R² and degree named. */
function polyTrendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: ScatterPoint[],
  degree: number,
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
): SceneNode[] {
  const fs = style.fontSize;
  const out: SceneNode[] = [];
  const fit = polyTrend(pts, degree);
  // Too few distinct x values for the degree asked: the straight fit, as for too few points.
  if (!fit || fit.degree < 2) return linearTrendNodes(cfg, style, pts, x, y, plot);
  // Sampled within the data's x-range, since a polynomial extrapolated past the data means nothing; y is clamped to
  // the plot so an overshoot rides the edge.
  const lo = Math.max(x.lo, minOf(pts.map((p) => p.x)));
  const hi = Math.min(x.hi, maxOf(pts.map((p) => p.x)));
  const clampY = (v: number) => Math.max(plot.y - 2, Math.min(plot.y + plot.h + 2, y.to(v)));
  const SAMPLES = 40;
  let px = x.to(lo);
  let py = clampY(fit.at(lo));
  for (let i = 1; i <= SAMPLES; i++) {
    const sx = lo + ((hi - lo) * i) / SAMPLES;
    const nx = x.to(sx);
    const ny = clampY(fit.at(sx));
    out.push({
      kind: "line",
      x1: px,
      y1: py,
      x2: nx,
      y2: ny,
      stroke: style.negative,
      strokeWidth: 1.25,
      dash: [4, 2],
      name: `trend-seg-${i}`,
    });
    px = nx;
    py = ny;
  }
  if (fit.r2 === null) return out;
  const names: Record<number, string> = { 2: "quadratic", 3: "cubic", 4: "quartic" };
  const note = trendNote(
    `R² = ${formatNumber(fit.r2, { decimals: 2, locale: cfg.numberFormat?.locale })}`,
    ` · ${names[fit.degree] ?? `deg ${fit.degree}`}`,
    fs,
    plot.w,
  );
  if (!note) return out;
  const { label, size, w, h } = note;
  // In the first corner of the plot the curve, the points and their names leave free, the upper right one before the others.
  const corners = [plot.y + 2, plot.y + plot.h - h - 2].flatMap((y) =>
    [plot.x + plot.w - w, plot.x + 4].map((x) => ({ x, y, w, h })),
  );
  const near = fs * 1.6;
  const spots = pts.map((p) => ({ x: x.to(p.x) - near, y: y.to(p.y) - near, w: 2 * near, h: 2 * near }));
  const free = (c: Box) =>
    !out.some((n) => n.kind === "line" && lineMeetsBox(n, c)) && !spots.some((s) => overlaps(s, c));
  const box = corners.find(free) ?? corners[0];
  out.push({
    kind: "text",
    ...box,
    text: label,
    fontSize: size,
    color: style.negative,
    align: box.x < plot.x + 5 ? "left" : "right",
    valign: "top",
    name: "trend-stats",
  });
  return out;
}

/**
 * Trend line across all points, always stating the fit: straight OLS by default, a sampled polynomial curve for a
 * higher `scatter.trendDegree`.
 */
function trendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: ScatterPoint[],
  x: ScatterAxis,
  y: ScatterAxis,
  plot: PlotRect,
): SceneNode[] {
  const trendDeg = Math.max(1, Math.min(4, Math.floor(cfg.scatter?.trendDegree ?? 1)));
  // The linear fallback covers three points too: `polyTrend` clamps its degree to `n - 2`, so three points come back
  // as degree 1, which the polynomial branch discards.
  if (pts.length >= 2 && (trendDeg <= 1 || pts.length < 4)) return linearTrendNodes(cfg, style, pts, x, y, plot);
  if (pts.length >= 3) return polyTrendNodes(cfg, style, pts, trendDeg, x, y, plot);
  return [];
}

/**
 * Continuous color legend: a discretized gradient bar with min/max labels
 * (renderer-safe — small rects, no SVG gradient).
 */
function colorLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  colorScale: ColorScale,
  frame: ScatterFrame,
): SceneNode[] {
  const fs = style.fontSize;
  const out: SceneNode[] = [];
  // The Color row is its own metric, so it takes only the format's metric-neutral parts (`chartWideFormat`: decimals,
  // locale, grouping), not a `suffix` or `forceSign` that belongs to the value axis.
  const cFmt = resolveFormat([colorScale.min, colorScale.max], chartWideFormat(cfg.numberFormat));
  const steps = 24;
  const bx = frame.plot.x;
  // No wider than the room from where it starts.
  const barW = Math.max(steps, Math.min(COLOR_BAR_W, cfg.width - bx));
  const cell = barW / steps;
  // The min/max labels hang BELOW the gradient bar, and end over the plot's top edge or its marginal bars.
  const by = Math.max(fs * 0.15, frame.legendTop - fs * 1.75);
  for (let i = 0; i < steps; i++) {
    const t = (i + 0.5) / steps;
    out.push({
      kind: "rect",
      x: bx + i * cell,
      y: by,
      w: cell + 0.5,
      h: fs * 0.7,
      fill: colorScale.of(colorScale.min + t * (colorScale.max - colorScale.min)),
      name: `color-legend-${i}`,
    });
  }
  const colorName = findRow(cfg, /^colou?r$/i)?.name ?? "Color";
  // The name has the room left of the bar, and the two ends share the bar: each is set smaller before they meet.
  const nameW = Math.max(1, Math.min(38, bx - 2));
  const nameFs = Math.min(fs * 0.85, Math.max(7, (fs * 0.85 * nameW) / textWidth(colorName, fs * 0.85)));
  const ends = [formatNumber(colorScale.min, cFmt), formatNumber(colorScale.max, cFmt)];
  const endsW = textWidth(ends[0], fs * 0.75) + textWidth(ends[1], fs * 0.75);
  const endFs = fs * 0.75 * Math.min(1, (barW - 2) / endsW);
  out.push(
    {
      kind: "text",
      x: bx - 40,
      y: by - fs * 0.15,
      w: 38,
      h: fs,
      text: colorName,
      fontSize: nameFs,
      color: style.mutedText,
      align: "right",
      valign: "middle",
      name: "color-legend-title",
    },
    {
      kind: "text",
      x: bx,
      y: by + fs * 0.75,
      w: barW,
      h: fs,
      text: ends[0],
      fontSize: endFs,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: "color-legend-min",
    },
    {
      kind: "text",
      x: bx,
      y: by + fs * 0.75,
      w: barW,
      h: fs,
      text: ends[1],
      fontSize: endFs,
      color: style.mutedText,
      align: "right",
      valign: "middle",
      name: "color-legend-max",
    },
  );
  return out;
}

/**
 * Group legend when points are coloured by group, and how far right its ink reaches (0 when there is none).
 *
 * A colour scale normally suppresses it, but markers put group on the shape channel, which the colour legend does not
 * explain, so it comes back. `showGroupLegend` gates the draw as well as the reservation: a band reserved as zero
 * with the legend drawn anyway is worse than drawing it with room. The bubble size key clears the legend's ink
 * (`right`), not the whole band, so that it does not move on charts where the two are far apart.
 */
function groupLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: readonly ScatterPoint[],
  enc: PointEncoding,
  frame: ScatterFrame,
): { nodes: SceneNode[]; right: number } {
  const { colorScale, markers, markerFor } = enc;
  const { plot, titleH, legendTop } = frame;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const groupIds = colorScale && !markers ? [] : [...new Set(pts.map((p) => p.group))].sort((a, b) => a - b);
  let right = 0;
  if (groupIds.length <= 1 || !frame.showGroupLegend) return { nodes, right };
  // Clear the gradient bar when both legends are up: they share this row.
  let lx = plot.x + (colorScale ? COLOR_BAR_W + 16 : 0);
  // The same walk the reservation uses, so the drawer and the reserver agree on the row count.
  const labels = groupIds.map((g) => `Group ${g}`);
  const walk = (f: number) => legendWrapWalk(labels, f, lx, plot.x + plot.w);
  /** What the whole block occupies, top row's ascent to bottom row's descent. */
  const blockH = (f: number, rows: number) => (rows - 1) * f * 1.8 + f * 1.4;
  // One size for the whole legend, small enough that the block fits. The budget is the canvas less the title band and
  // a minimum plot, since a legend is chrome and may not price itself as the whole chart. Shrinking re-walks, because
  // narrower labels can un-wrap rows. Where the legend already fits, this is `fs`.
  const legendBudget = Math.max(fs, cfg.height - titleH - MIN_PLOT_SIDE);
  const legendFs = (() => {
    let f = fs;
    while (f > MIN_LABEL_FS && blockH(f, walk(f)[labels.length - 1].row + 1) > legendBudget)
      f = Math.max(MIN_LABEL_FS, f - 0.5);
    return f;
  })();
  const slots = walk(legendFs);
  // Rows stack upward from the plot: the last row sits where a single row does.
  const rows = slots[slots.length - 1].row + 1;
  // Stacking upward can push the top row off the chart when the plot was pulled up on a short frame, so the block is
  // held down far enough for its top row, and no further down than its bottom row can afford (the shrink above makes
  // that reachable). The floor is the title's bottom, not the canvas top: the title is a full-width band.
  const legendY = Math.min(
    Math.max(legendTop, titleH + (rows - 1) * legendFs * 1.8 + legendFs * 1.55),
    cfg.height - legendFs * 1.4 + legendFs * 1.55,
  );
  groupIds.forEach((g, gi) => {
    const chip = legendFs * 0.7;
    const label = `Group ${g}`;
    lx = slots[gi].x;
    const dy = -(rows - 1 - slots[gi].row) * legendFs * 1.8;
    // Under a colour scale the chip's colour would mislead, so the shape carries the legend in neutral ink.
    const chipFill = colorScale ? style.mutedText : paletteColor(cfg.style?.palette ?? PALETTE, g - 1);
    // The chip is drawn like the points it explains (area-matched), so advance by the width actually drawn.
    const drawn = markers ? markerExtent(markerFor(g), chip / 2) * 2 : chip;
    nodes.push(
      markers
        ? markerNode(
            markerFor(g),
            lx + drawn / 2,
            legendY + dy - legendFs * 1.2 + chip / 2,
            chip / 2,
            chipFill,
            style.background,
            0,
            `legend-chip-${g}`,
          )
        : {
            kind: "rect",
            x: lx,
            y: legendY + dy - legendFs * 1.2,
            w: chip,
            h: chip,
            fill: chipFill,
            name: `legend-chip-${g}`,
          },
      {
        kind: "text",
        x: lx + drawn + 3,
        y: legendY + dy - legendFs * 1.55,
        w: textWidth(label, legendFs) + 6,
        h: legendFs * 1.4,
        text: label,
        fontSize: legendFs,
        color: style.text,
        align: "left",
        valign: "middle",
        name: `legend-${g}`,
      },
    );
    right = Math.max(right, lx + drawn + 3 + textWidth(label, legendFs));
  });
  return { nodes, right };
}

/** Bubble radius: area ∝ size, max radius 9% of the smaller plot dimension. */
interface BubbleScale {
  maxSize: number;
  maxR: number;
  radius: (p: ScatterPoint) => number;
}

function bubbleScale(cfg: ChartConfig, pts: readonly ScatterPoint[], plot: PlotRect): BubbleScale {
  const maxSize = Math.max(1e-9, maxOf(pts.map((p) => Math.abs(p.size ?? 0))));
  const maxR = Math.min(plot.w, plot.h) * 0.09;
  const radius = (p: ScatterPoint) =>
    cfg.kind === "bubble" && p.size != null ? Math.max(2.5, Math.sqrt(Math.abs(p.size) / maxSize) * maxR) : 3;
  return { maxSize, maxR, radius };
}

/**
 * Where each point is drawn: its exact position plus any disclosed overlap-relief nudge on the spread axis (the cross
 * axis stays exact, and only where a marker is drawn changes, never which point it is), held far enough inside the
 * frame for the glyph to fit.
 *
 * The clamp uses the glyph's own extent (a diamond reaches 1.25x its data radius), so a marker already inside does
 * not move. A clamped mark is a point drawn a couple of points off its value, the trade `fitPlot` makes for the plot
 * itself; neither PowerPoint renderer clips, so the alternative is a mark on whatever sits beside the chart.
 */
function markerPlacement(
  cfg: ChartConfig,
  pts: readonly ScatterPoint[],
  frame: ScatterFrame,
  bubbles: BubbleScale,
  enc: PointEncoding,
): { px: (p: ScatterPoint, i: number) => number; py: (p: ScatterPoint, i: number) => number } {
  const { plot, xAxis, yAxis } = frame;
  const cap = spreadCap(cfg);
  const spread = new Map<number, number>();
  if (cap) {
    const byX = cap.axis === "x";
    // The cap is quoted in data units; the relaxation works in px.
    const limitPx = byX
      ? (cap.limit / (xAxis.hi - xAxis.lo || 1)) * plot.w
      : (cap.limit / (yAxis.hi - yAxis.lo || 1)) * plot.h;
    const disp = spreadAlongAxis(
      pts.map((p) => ({
        m: byX ? xAxis.to(p.x) : yAxis.to(p.y),
        c: byX ? yAxis.to(p.y) : xAxis.to(p.x),
        r: bubbles.radius(p),
      })),
      byX
        ? { limit: limitPx, min: plot.x, max: plot.x + plot.w }
        : { limit: limitPx, min: plot.y, max: plot.y + plot.h },
    );
    disp.forEach((d, i) => spread.set(i, d));
  }
  const inset = (p: ScatterPoint) => drawnRadius(p, enc, bubbles);
  const px = (p: ScatterPoint, i: number) => {
    const e = inset(p);
    const at = xAxis.to(p.x) + (cap?.axis === "x" ? (spread.get(i) ?? 0) : 0);
    return Math.min(Math.max(at, e), Math.max(e, cfg.width - e));
  };
  const py = (p: ScatterPoint, i: number) => {
    const e = inset(p);
    const at = yAxis.to(p.y) + (cap?.axis === "y" ? (spread.get(i) ?? 0) : 0);
    return Math.min(Math.max(at, e), Math.max(e, cfg.height - e));
  };
  return { px, py };
}

/**
 * Bubble size key: two outline reference circles (a nice maximum and its half), without which bubble area is
 * unreadable. It takes the first corner (top right, top left, bottom right, bottom left) that is clear of the
 * bubbles, the trendline and its text, the group legend and the quadrants' names, else the one with least under it
 * (`pickKeyCorner`). Point labels are placed afterwards and keep clear of the key (`boxes`); `settledSizeKey` decides
 * what that may cost them. `legends` is how far right and down the legends over the plot reach (`groupLegendNodes`,
 * `colorLegendNodes`). `corner` forces a corner (0 is the usual one); `picked` says which was taken, and `corners`
 * lists them by what is under them.
 */
function sizeLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: readonly ScatterPoint[],
  bubbles: BubbleScale,
  frame: ScatterFrame,
  legends: { right: number; bottom: number },
  obstacles: KeyObstacles,
  corner?: number,
): SizeKey {
  const { plot, mTop } = frame;
  const { maxSize, maxR } = bubbles;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const boxes: Box[] = [];
  const none: SizeKey = { nodes: [], boxes: [], picked: 0, corners: [] };
  // An all-zero `Size` row has nothing to key: `maxSize` is floored to an epsilon, so both rings would read "0.00".
  if (cfg.kind !== "bubble" || !pts.some((p) => Math.abs(p.size ?? 0) > 0)) return none;
  // The `Size` row is its own metric too: `suffix`/`forceSign` are left behind (see the colour legend).
  const refMax = niceTicks(0, maxSize, 3).pop()!;
  const refs = [refMax, refMax / 2];
  // From the two rings, not from the sizes: half of 15 is 7.5, which whole sizes would print as "8".
  const sizeFmt = resolveAxisFormat(refs, chartWideFormat(cfg.numberFormat));
  // Each number is fitted to its own circle, since a centred number wider than that spills onto the neighbouring ring's. Where even
  // the largest ring cannot carry its number the key is dropped whole: rings whose values cannot be read explain nothing, and an
  // empty circle is how a negative bubble is drawn.
  const numberFs = (v: number, r: number) => bandFontSize(fs * 0.8, r * 2, textWidth(formatNumber(v, sizeFmt), 1));
  // The numbers hang `fs * 1.35` above the tallest ring. The key moves down by any shortfall rather than being
  // dropped, since it already overlays the top of the plot by design; zero where the numbers already fit.
  const refMaxR = Math.max(2.5, Math.sqrt(refMax / maxSize) * maxR);
  if (!(numberFs(refMax, refMaxR) > 0)) return none;
  // Clear of the title always, and of the group legend only where the two meet: the legend fills its row from the
  // left and the key sits at the right, so clearing the legend's whole band moved keys that were well placed.
  const keyLeft = plot.x + plot.w - 4 - 4 * refMaxR;
  // And of the bars over the plot (`marginals`), which stand between it and the legend.
  const clearOf = (x: number) => (mTop > 0 ? plot.y : legends.right > x ? legends.bottom : titleInkBottom(cfg, style));
  const clearTo = clearOf(keyLeft);
  const legendShift = Math.max(0, clearTo + refMaxR + fs * 1.35 - fs * 0.36 - (plot.y + maxR * 1.1));
  // The shift has a ceiling too: the key belongs inside the plot, so where the shifted circles do not fit between its
  // top and bottom the key is dropped too.
  if (maxR * 1.1 + legendShift + refMaxR > plot.h) return none;
  const top = Math.sqrt(refMax / maxSize) * maxR;
  const shiftLeft = Math.max(0, clearOf(plot.x) + refMaxR + fs * 1.35 - fs * 0.36 - (plot.y + maxR * 1.1));
  const rings = (right: boolean, bottom: boolean) =>
    keyRings(
      plot,
      refs,
      maxSize,
      maxR,
      fs,
      right,
      bottom ? plot.y + plot.h - 4 - top : plot.y + maxR * 1.1 + (right ? legendShift : shiftLeft),
    );
  // The corners in the order they are tried, the top right first.
  const fitsLow = 2 * refMaxR + fs * 1.4 + 4 < plot.h;
  const corners = [
    { right: true, bottom: false },
    { right: false, bottom: false },
    ...(fitsLow
      ? [
          { right: true, bottom: true },
          { right: false, bottom: true },
        ]
      : []),
  ];
  const labelOf = (v: number) => formatNumber(v, sizeFmt);
  const keys = corners.map((c) => rings(c.right, c.bottom));
  const foot = (ks: KeyRing[]): KeyFootprint => ({
    circles: ks,
    numbers: ks.map((k) => {
      const w = Math.min(k.r * 2, textWidth(labelOf(k.v), fs * 0.8));
      return { x: k.cx - w / 2, y: k.cy - top - fs * 1.35, w, h: fs * 1.2 };
    }),
  });
  const feet = keys.map(foot);
  const pick = corner ?? pickKeyCorner(feet, obstacles);
  if (!keys[pick]) return none;
  keys[pick].forEach((k, i) => {
    const { cx, cy, r, v } = k;
    nodes.push({
      kind: "ellipse",
      cx,
      cy,
      rx: r,
      ry: r,
      fill: "none",
      stroke: style.mutedText,
      strokeWidth: 1,
      name: `size-legend-${i}`,
    });
    // The smaller ring can lose its number; the ring still shows the size.
    const keyFs = numberFs(v, r);
    if (keyFs > 0)
      nodes.push({
        kind: "text",
        x: cx - r,
        y: cy - top - fs * 1.35,
        w: r * 2,
        h: fs * 1.2,
        text: labelOf(v),
        fontSize: keyFs,
        color: style.mutedText,
        align: "center",
        valign: "bottom",
        name: `size-legend-label-${i}`,
      });
    boxes.push({ x: cx - r, y: cy - r - fs * 1.4, w: r * 2, h: r * 2 + fs * 1.4 });
  });
  const under = feet.map((f) => keyOverlap(f, obstacles));
  return { nodes, boxes, picked: pick, corners: under.map((_, i) => i).sort((a, b) => under[a] - under[b]) };
}

/** The bubble size key as drawn: its nodes, the boxes labels keep off, its corner, and all corners, the clearest first. */
interface SizeKey {
  nodes: SceneNode[];
  boxes: Box[];
  picked: number;
  corners: number[];
}

/**
 * The size key where it costs the points nothing. A key that left its corner to clear a bubble can take the room
 * another bubble's name stood in. The name is the data and the key is chrome, so the key moves only where as many
 * points are still named (`labelsWith` counts them for a given key).
 */
function settledSizeKey(keyAt: (corner?: number) => SizeKey, labelsWith: (key: SizeKey) => number): SizeKey {
  const key = keyAt();
  if (key.picked === 0) return key;
  const usual = keyAt(0);
  return labelsWith(key) < labelsWith(usual) ? usual : key;
}

/**
 * The size key, the quadrants' names and the points' labels, each clear of the others. A quadrant's name goes to a corner of its
 * zone the labels and the key leave free; where there is none, a point's label keeps off it. Where the key's numbers still stand
 * on a name, the key goes to its other corners, the clearest first, and is left out where every one has a name in it, which was
 * typed, or takes a label from a point.
 */
function settleKeyAndNames(
  first: SizeKey,
  keyIn: (corner: number) => SizeKey,
  labelsAround: (key: SizeKey, offNames?: boolean) => TextNode[],
  quadrants: readonly SceneNode[],
  marks: Box[],
): { key: SizeKey; labels: TextNode[] } {
  const names = quadrants.filter((n): n is TextNode => n.kind === "text");
  const homes = names.map(({ align, valign, y }) => ({ align, valign, y }));
  const onName = (boxes: Box[]) => names.map(tightBox).some((name) => boxes.some((b) => overlaps(b, name)));
  const numbersOf = (key: SizeKey) => key.nodes.filter((n) => n.kind === "text").map(tightBox);
  const labelsWith = (drawn: SizeKey): TextNode[] => {
    names.forEach((n, i) => Object.assign(n, homes[i]));
    // A smaller ring's number hangs level with the tallest one's, above the ring's own box.
    const key = { ...drawn, boxes: [...drawn.boxes, ...numbersOf(drawn)] };
    const labels = labelsAround(key);
    const texts = [...key.boxes, ...labels.map(tightBox)];
    if (!onName(texts)) return labels;
    settleQuadrantNames(quadrants, marks, texts);
    return labelsAround(key, true);
  };
  const none: SizeKey = { nodes: [], boxes: [], picked: 0, corners: [] };
  const labels = labelsWith(first);
  if (!onName(numbersOf(first))) return { key: first, labels };
  const most = labelsWith(none).length;
  for (const corner of first.corners.filter((c) => c !== first.picked)) {
    const key = keyIn(corner);
    const around = labelsWith(key);
    if (around.length >= most && !onName(numbersOf(key))) return { key, labels: around };
  }
  return { key: none, labels: labelsWith(none) };
}

/** One reference ring of the size key, and the value it stands for. */
interface KeyRing extends KeyCircle {
  v: number;
}

/**
 * The size key's rings at one corner of the plot, the largest against the edge and the rest running in from it,
 * bottom-aligned. `c0` is the centre line of the largest ring's row: the circles hang from it at the top of the plot
 * and stand on it at the foot.
 */
function keyRings(
  plot: PlotRect,
  refs: number[],
  maxSize: number,
  maxR: number,
  fs: number,
  right: boolean,
  c0: number,
): KeyRing[] {
  let lx = right ? plot.x + plot.w - 4 : plot.x + 4;
  const top = Math.sqrt(refs[0] / maxSize) * maxR;
  return refs.map((v) => {
    const r = Math.max(2.5, Math.sqrt(v / maxSize) * maxR);
    const cx = right ? lx - r : lx + r;
    lx = right ? cx - r - fs * 0.8 : cx + r + fs * 0.8;
    return { cx, cy: c0 + (top - r), r, v };
  });
}

/**
 * How far a point's mark reaches as drawn: an area-matched diamond about 1.25x its data radius. One rule for the box labels keep off
 * and the spots a label is tried at: a name tried at the data radius lay on its own diamond everywhere, and was dropped.
 */
const drawnRadius = (p: ScatterPoint, enc: PointEncoding, bubbles: BubbleScale): number =>
  markerExtent(enc.markerFor(p.group), bubbles.radius(p));

/**
 * The point marks, painted largest first so that a big bubble cannot bury a smaller one, and the boxes labels must
 * keep off. Paint order only: every marker keeps its datasheet index in its name and its exact position. Ties keep
 * datasheet order (Array.sort is stable).
 */
function markNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  pts: readonly ScatterPoint[],
  enc: PointEncoding,
  bubbles: BubbleScale,
  place: ReturnType<typeof markerPlacement>,
): { nodes: SceneNode[]; boxes: Obstacle[] } {
  const { colorScale, markerFor } = enc;
  const nodes: SceneNode[] = [];
  const boxes: Obstacle[] = [];
  const paintOrder = pts.map((_, i) => i).sort((a, b) => bubbles.radius(pts[b]) - bubbles.radius(pts[a]));
  for (const i of paintOrder) {
    const p = pts[i];
    const r = bubbles.radius(p);
    const gi = p.group - 1;
    const fill =
      colorScale && p.color != null
        ? colorScale.of(p.color)
        : colorScale
          ? style.mutedText
          : paletteColor(cfg.style?.palette ?? PALETTE, gi);
    const [markFill, markStroke, markWidth] = bubblePaint(p.size, fill, style.background);
    nodes.push(
      markerNode(markerFor(p.group), place.px(p, i), place.py(p, i), r, markFill, markStroke, markWidth, `point-${i}`),
    );
    const mr = drawnRadius(p, enc, bubbles);
    const round = markerFor(p.group) === "circle";
    boxes.push({ x: place.px(p, i) - mr, y: place.py(p, i) - mr, w: mr * 2, h: mr * 2, round });
  }
  return { nodes, boxes };
}

/** A line as the small boxes along it, some air included, so that a slanted one covers its own stroke and not the plot. */
function alongLine(l: LineNode, fs: number): Box[] {
  const [dx, dy] = [l.x2 - l.x1, l.y2 - l.y1];
  const n = dx && dy ? Math.max(1, Math.ceil(Math.hypot(dx, dy) / Math.max(2, fs / 2))) : 1;
  const air = dx && dy ? 1 : 3;
  return Array.from({ length: n }, (_, i) => {
    const [x, y] = [l.x1 + (dx * i) / n, l.y1 + (dy * i) / n];
    const [ex, ey] = [l.x1 + (dx * (i + 1)) / n, l.y1 + (dy * (i + 1)) / n];
    return {
      x: Math.min(x, ex) - air,
      y: Math.min(y, ey) - air,
      w: Math.abs(ex - x) + 2 * air,
      h: Math.abs(ey - y) + 2 * air,
    };
  });
}

/** Whether the trajectory is so long that dodging it costs more than drawing the chart. */
function trailCoversPlot(nodes: readonly SceneNode[], fs: number): boolean {
  let length = 0;
  for (const n of nodes)
    if (n.kind === "line" && /^trajectory-/.test(n.name ?? "")) length += Math.hypot(n.x2 - n.x1, n.y2 - n.y1);
  return length / Math.max(2, fs / 2) > 20_000;
}

/** What a point's label says: its category (default), optionally with "(x, y)". */
function pointLabeller(
  cfg: ChartConfig,
  decor: Decorations,
  pts: readonly ScatterPoint[],
): (p: ScatterPoint) => string {
  // A format for each axis, not for each point: one point's 4 is written as the next one's 3.5.
  const fmtX = resolveFormat(
    pts.map((p) => p.x),
    cfg.numberFormat,
  );
  const fmtY = resolveFormat(
    pts.map((p) => p.y),
    cfg.numberFormat,
  );
  return (p) => {
    // A list: a config that wrote a bare `"value"` would otherwise throw. `segmentLabel` coerces the same key, but
    // scatter builds its own label.
    const raw = decor.labelContent ?? ["category"];
    const parts = Array.isArray(raw) ? raw : typeof raw === "string" ? [raw] : [];
    return parts
      .map((part) =>
        part === "category"
          ? p.label
          : part === "value"
            ? `(${formatNumber(p.x, fmtX)}${decimalMarkOf(fmtX.locale) === "," ? "; " : ", "}${formatNumber(p.y, fmtY)})`
            : null,
      )
      .filter(Boolean)
      .join(" ");
  };
}

/**
 * Greedy label placement, biggest bubbles first so important points win. Reads
 * the axis tick numbers off `nodes` (what has been drawn so far) as soft obstacles.
 */
function pointLabelNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  pts: readonly ScatterPoint[],
  enc: PointEncoding,
  bubbles: BubbleScale,
  place: ReturnType<typeof markerPlacement>,
  { plot, mRight }: ScatterFrame,
  markerBoxes: readonly Obstacle[],
  nodes: readonly SceneNode[],
  offNames: boolean,
): TextNode[] {
  const fs = style.fontSize;
  const out: TextNode[] = [];
  if (decor.segmentLabels === false) return out;
  const order = pts.map((_, i) => i).sort((a, b) => bubbles.radius(pts[b]) - bubbles.radius(pts[a]));
  const pointLabel = pointLabeller(cfg, decor, pts);
  // Anchored to the mark as drawn (px/py): spread relief separates co-located points, so the spot a spread point
  // vacated is typically taken by a neighbour. A label with a line break is as wide as its widest line and as tall as
  // all of them, so the placer finds it a spot that holds the whole of it.
  const reqs: LabelRequest[] = order.map((i) => {
    const text = pointLabel(pts[i]);
    return {
      cx: place.px(pts[i], i),
      cy: place.py(pts[i], i),
      r: drawnRadius(pts[i], enc, bubbles),
      w: widestLine(text, fs, false) + 2,
      h: fs * 1.3 + extraLinesHeight(lineCount(text), fs),
    };
  });
  // The band is a line and a half taller than the plot on purpose: that strip holds the x-axis tick labels, so a point
  // label at the foot of the plot may be drawn on one. A point's label is data and a tick label is chrome, so the
  // chrome yields; confining the band to the plot dropped point labels on ordinary charts. It starts below the
  // title's ink, which only bites when the plot was squeezed into the title.
  const bandTop = Math.max(plot.y, titleInkBottom(cfg, style));
  // Up to the bars right of the plot, where there are some (`marginals`).
  const right = mRight > 0 ? plot.x + plot.w : cfg.width;
  const band = { x: 0, y: bandTop, w: right, h: plot.y + plot.h + fs * 1.5 - bandTop };
  /**
   * Tick numbers as soft obstacles: avoided if there is anywhere else to go, overwritten if there is not. A
   * quadrant's name is one of them until it has gone to its best corner, and then a hard one, as a mark is
   * (`offNames`): it stays on the chart, so a point's name over it leaves neither to be read.
   *
   * The axis labels are deliberately not hard obstacles: the placer would drop point labels (data) to protect tick
   * labels (chrome). Instead what can dodge a tick number is placed first, then the rest with the ticks not counted.
   */
  const textBoxes = (names: RegExp): Box[] =>
    nodes.filter((n): n is TextNode => n.kind === "text" && names.test(n.name ?? "") && !!n.text).map(tightBox);
  const tickBoxes = textBoxes(offNames ? /^[xy]-axis$/ : /^([xy]-axis$|quadrant-label-)/);
  // While a quadrant's name can still make way, a name goes in its place sooner than half beside its mark.
  const settled = offNames || !nodes.some((n) => n.kind === "text" && /^quadrant-label-/.test(n.name ?? ""));
  const hard = offNames ? [...markerBoxes, ...textBoxes(/^quadrant-label-/)] : markerBoxes;
  // The lines across the plot are the same soft kind: a label crossing one is a place to leave if there is another. The trend's and
  // the trajectory's are the first to be given up: the points lie along them, so there is not always another.
  const strokesOf = (names: RegExp) =>
    nodes.flatMap((n) => (n.kind === "line" && names.test(n.name ?? "") ? alongLine(n, fs) : []));
  const across = strokesOf(/^(quadrant-[xy]|[xy]-line)$/);
  const trend = strokesOf(trailCoversPlot(nodes, fs) ? /^trend(-seg-\d+)?$/ : /^(trend(-seg-\d+)?|trajectory-\d+)$/);
  // However many passes there are, they cost what one may. The last ones, which dodge nothing, have a part of their own: they put the
  // labels on the chart that the others found no place for.
  const [dodging, last] = [placeBudget(7_500_000), placeBudget(7_500_000)];
  /** The labels that dodge each set of soft obstacles in turn, and last the ones that dodge none (`forced` of them). */
  const placeAll = (softs: Box[][]) => {
    const placed: PlacedLabel[] = [];
    let left = reqs.map((_, i) => i);
    let forced = 0;
    for (const soft of [...softs, []]) {
      const taken = [...hard, ...placed.map((p) => p.box), ...soft];
      const pass = (from: number[]) =>
        placeLabels(
          from.map((i) => reqs[i]),
          band,
          taken,
          2,
          soft.length > 0,
          soft.length > 0 && settled,
          soft.length ? dodging : last,
        ).map((p) => ({ ...p, index: from[p.index] }));
      let found = pass(left);
      if (soft.length && found.length < left.length) {
        // The ones left over go first: a neighbour with a choice may have taken the only clear spot one of them had.
        const had = new Set(found.map((p) => p.index));
        const again = pass([...left.filter((i) => !had.has(i)), ...left.filter((i) => had.has(i))]);
        if (again.length > found.length) found = again;
      }
      if (!soft.length) forced = found.length;
      for (const p of found) placed.push(p);
      const done = new Set(found.map((p) => p.index));
      left = left.filter((i) => !done.has(i));
    }
    return { placed, forced };
  };
  // Dodging the trend must cost no label, nor print one more over the tick numbers.
  const plain = placeAll([[...tickBoxes, ...across]]);
  const dodged = trend.length
    ? placeAll([
        [...tickBoxes, ...across, ...trend],
        [...tickBoxes, ...across],
      ])
    : plain;
  const { placed } = dodged.placed.length >= plain.placed.length && dodged.forced <= plain.forced ? dodged : plain;
  for (const at of placed) {
    const p = pts[order[at.index]];
    out.push({
      kind: "text",
      x: at.box.x,
      y: at.box.y,
      w: at.box.w,
      h: at.box.h,
      text: pointLabel(p),
      fontSize: fs,
      color: style.text,
      align: "left",
      valign: "middle",
      name: `label-${order[at.index]}`,
    });
  }
  return out;
}

/**
 * The fit's statistics yield to the points and their labels, and this is the only place they can. `trend-stats` is
 * placed before the points and their labels exist, and scatter is in `DECORLESS_KINDS` (chart.ts), which skips the
 * global de-collision pass (`resolveLabelCollisions`). It is the label that gives way because it names no datum: R²
 * describes the fit and reads correctly from anywhere inside the plot.
 */
function settleTrendStats(nodes: SceneNode[], marks: readonly Box[], plot: PlotRect, fs: number): void {
  const stat = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "trend-stats");
  if (!stat) return;
  const texts = nodes
    .filter((n): n is TextNode => n.kind === "text" && n !== stat && !!String(n.text).trim())
    .map(tightBox);
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^(trend|quadrant)/.test(n.name ?? ""));
  // The size key and the group and colour legends, which kept off the statistics where they first stood.
  const keys = nodes
    .filter((n) => /^(?:size-legend|legend|color-legend)-/.test(n.name ?? ""))
    .flatMap((n) =>
      n.kind === "rect"
        ? [n]
        : n.kind === "ellipse"
          ? [{ x: n.cx - n.rx, y: n.cy - n.ry, w: 2 * n.rx, h: 2 * n.ry }]
          : [],
    );
  const from = stat.y;
  const clearOf = (y: number, boxes: readonly Box[], strokes: readonly LineNode[]) => {
    const b = tightBox({ ...stat, y });
    return (
      !boxes.some((o) => b.x < o.x + o.w && b.x + b.w > o.x && b.y < o.y + o.h && b.y + b.h > o.y) &&
      !strokes.some((l) => lineMeetsBox(l, b))
    );
  };
  // Both ways, nearest first: the box already picks a side from the trend's slope, so neither direction is the wrong one.
  // Clamped into the plot, because a statistic outside the plot labels nothing.
  const spots = [0, 1, -1, 2, -2, 3, -3, 4, -4, 5, -5, 6, -6, 7, -7, 8, -8, 9, -9, 10, -10, 11, -11, 12, -12]
    .map((k) => from + k * fs * 0.65)
    .filter((y, i) => i === 0 || (y >= plot.y && y + stat.h <= plot.y + plot.h));
  // Clear of everything, else of the texts and points (a line through it still reads), else of the texts. It stays where nothing is.
  const points = [...texts, ...marks, ...keys];
  stat.y =
    spots.find((y) => clearOf(y, points, lines)) ??
    spots.find((y) => clearOf(y, points, [])) ??
    spots.find((y) => clearOf(y, [...texts, ...keys], [])) ??
    spots.find((y) => clearOf(y, texts, [])) ??
    from;
}

/**
 * The frame, with both axes widened by the largest bubble. `markerPlacement` clamps every mark inside the chart,
 * which would pull a big bubble near the plot's edge off its value. The radius is a length on the page and the axis
 * is in data units, so the plot is laid out once to learn the radius and again over a domain widened by
 * `pad = r * span / (len - 2r)`, which puts the extreme centre exactly r in from the edge. The clamp stays as the
 * last resort for a frame too small to pay for it.
 */
function bubbleClearFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  pts: readonly ScatterPoint[],
  enc: PointEncoding,
): ScatterFrame {
  const first = scatterFrame(cfg, style, decor, pts, enc);
  if (cfg.kind !== "bubble" || !pts.some((p) => p.size != null)) return first;
  const bubbles = bubbleScale(cfg, pts, first.plot);
  const e = Math.max(0, maxOf(pts.map((p) => drawnRadius(p, enc, bubbles))));
  const padFor = (axis: "x" | "y", len: number) => {
    const [lo, hi] = scatterDomain(cfg, axis);
    return len > 4 * e ? (e * (hi - lo)) / (len - 2 * e) : 0;
  };
  const pad = { x: padFor("x", first.plot.w), y: padFor("y", first.plot.h) };
  return pad.x > 0 || pad.y > 0 ? scatterFrame(cfg, style, decor, pts, enc, pad) : first;
}

/**
 * Scatter / bubble chart: categories are point labels; rows named X, Y (and Size for bubbles) carry coordinates, and
 * a row named Group (values 1..k) colours points by group. Point labels are placed by a greedy collision-avoiding
 * placer and hidden when the chart gets too dense.
 */
export function layoutScatter(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const fs = style.fontSize;
  const { pts, xLines, yLines, wantTrend } = readScatterPoints(cfg);
  const enc = pointEncoding(cfg, style, pts);
  const frame = bubbleClearFrame(cfg, style, decor, pts, enc);
  const { plot, xAxis, yAxis } = frame;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Push order is paint order.
  const quadrants = decor.quadrants ? quadrantNodes(decor.quadrants, xAxis, yAxis, plot, style, fs) : [];
  // A band over the quadrants' tints and under their names and lines, which it hid.
  const tint = (n: SceneNode) => n.kind === "rect";
  pushAll(nodes, quadrants.filter(tint));
  const bands = decor.bands ? bandNodes(decor, xAxis, yAxis, plot, style, fs) : [];
  pushAll(nodes, bands);
  pushAll(
    nodes,
    quadrants.filter((n) => !tint(n)),
  );
  pushAll(nodes, axisNodes(xAxis, yAxis, plot, style, fs, cfg));
  pushAll(nodes, partitionLineNodes(xLines, yLines, xAxis, yAxis, plot, style));
  const trend = wantTrend ? trendNodes(cfg, style, pts, xAxis, yAxis, plot) : [];
  pushAll(nodes, trend);
  const colorLegend = enc.colorScale ? colorLegendNodes(cfg, style, enc.colorScale, frame) : [];
  pushAll(nodes, colorLegend);
  const groupLegend = groupLegendNodes(cfg, style, pts, enc, frame);
  pushAll(nodes, groupLegend.nodes);

  const bubbles = bubbleScale(cfg, pts, plot);
  const place = markerPlacement(cfg, pts, frame, bubbles, enc);
  const marks = markNodes(cfg, style, pts, enc, bubbles, place);
  // Before the size legend and the point labels, which keep off the names where they stand.
  settleQuadrantNames(quadrants, marks.boxes);
  const names = [...quadrants, ...bands].filter((n) => n.kind === "text");
  const keyObstacles: KeyObstacles = {
    circles: pts.map((p, i) => ({ cx: place.px(p, i), cy: place.py(p, i), r: bubbles.radius(p) })),
    ...nodeObstacles([...trend, ...colorLegend, ...groupLegend.nodes, ...names]),
  };
  const labelsAround = (key: SizeKey, offNames = false) =>
    pointLabelNodes(
      cfg,
      style,
      decor,
      pts,
      enc,
      bubbles,
      place,
      frame,
      [...key.boxes, ...marks.boxes],
      nodes,
      offNames,
    );
  // How far the legends over the plot reach: the groups' and the colour ramp's.
  const legends = [...colorLegend, ...groupLegend.nodes].filter((n) => n.kind === "rect" || n.kind === "text");
  const legendRight = colorLegend.reduce(
    (r, n) => (n.kind === "rect" || n.kind === "text" ? Math.max(r, n.x + n.w) : r),
    groupLegend.right,
  );
  const legendBottom = maxOf(
    legends.map((n) => n.y + n.h),
    frame.legendTop,
  );
  const keyIn = (corner?: number) =>
    sizeLegendNodes(
      cfg,
      style,
      pts,
      bubbles,
      frame,
      { right: legendRight, bottom: legendBottom },
      keyObstacles,
      corner,
    );
  // Put in here, behind the marks, once its corner is settled with the names.
  const keyIndex = nodes.length;

  // Both go behind the markers: `nodes` is z-ordered by push order.
  if (decor.trajectory && pts.length > 1) pushAll(nodes, trajectoryNodes(pts, place, style, cfg));
  if (frame.mTop > 0 || frame.mRight > 0)
    pushAll(
      nodes,
      marginalNodes(
        pts,
        xAxis,
        yAxis,
        plot,
        { top: frame.mTop, right: frame.mRight },
        lerpColor(style.background, flatOver((cfg.style?.palette ?? PALETTE)[0], style.background), 0.35),
      ),
    );

  // Pushed one by one: a spread of a per-point array overflows the call stack on a large cloud.
  for (const n of marks.nodes) nodes.push(n);
  const { key, labels } = settleKeyAndNames(
    settledSizeKey(keyIn, (k) => labelsAround(k).length),
    keyIn,
    labelsAround,
    quadrants,
    marks.boxes,
  );
  key.nodes.forEach((n, i) => nodes.splice(keyIndex + i, 0, n));
  for (const n of labels) nodes.push(n);
  settleTrendStats(nodes, marks.boxes, plot, fs);

  return {
    nodes,
    anchors: {
      categoryX: pts.map((p) => xAxis.to(p.x)),
      categoryWidth: pts.map((p) => bubbles.radius(p) * 2),
      columnTop: pts.map((p) => yAxis.to(p.y)),
      columnValue: pts.map((p) => p.y),
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}
