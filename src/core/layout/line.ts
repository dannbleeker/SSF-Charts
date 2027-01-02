import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { maxOf, minOf, pushAll, settle } from "../agg";
import {
  textWidth,
  type SceneNode,
  type TextNode,
  extraLinesHeight,
  inkLines,
  lineCount,
  maxLineCount,
} from "../scene";
import { overlaps, standingTexts, tightBox, type Box } from "../collide";
import { formatNumber, forwardDays, resolveFormat, tickStepFloor } from "../format";
import { DEFAULT_DECOR, seriesColor } from "../style";
import { inkOnCanvas, lerpColor, flatOver } from "../color";
import { clipToWidth } from "../elements";
import {
  MIN_LABEL_FS,
  aboveMarkFontSize,
  baselineNode,
  categorySlots,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  differenceLead,
  drawsLogAxis,
  onLogAxis,
  fitPlot,
  footnoteH,
  labelBesidePoint,
  pointLabelBox,
  markInFrame,
  titleFontSize,
  titleInkBottom,
  widestLine,
  pointLabelLines,
  pointLabelText,
  logFloor,
  titleHeight,
  titleNode,
  valueScale,
  type Frame,
  type ValueScale,
  nameGutter,
  printedSeriesName,
  pointLabelNumber,
  bandFontSize,
} from "./frame";
import { horizontalChrome, namesWithoutMark, seriesLabelNodes, type LayoutResult } from "./column";
import { columnHasData } from "./totals";
import {
  areaBands,
  areaSlabNodes,
  drawLineSeries,
  firstSeriesHasData,
  forecastDivider,
  lineShape,
  ownValueLevels,
  ribbonsOf,
  splitBandRows,
  slabSteps,
  splineSegments,
  type LineSeriesDraw,
} from "./line-draw";
import { separateNeighbourLabels, separatePointLabels, separateSidewaysLabels, underZero } from "./line-labels";
import { sidewaysBaselineNode } from "./column-chrome";
import { checkNodeBudget } from "../node-budget";
import { POINT_WIDTH, arrowBandH, layoutSlope, periodHeaderNodes, placeEndLabels, valueRange } from "./line-slope";

// Re-exported for tests.
export { splineSegments };

/**
 * The levels `layoutLine` starts from, for the decorations that name a series (`difference.series`,
 * `callouts[].series`, `cagr.series`). Lines stand on the baseline, so a line's level is its own value; an area
 * stacks, so its level is the running sum, which the area loop fills in. NaN until then, for a row that draws no
 * mark at all (a band row on an area chart), and for a point a logarithmic axis has no place for.
 */
const lineLevels = (cfg: ChartConfig, area: boolean): number[][] => {
  if (area) return cfg.data.categories.map(() => cfg.data.series.map(() => NaN));
  const own = ownValueLevels(cfg.data);
  return drawsLogAxis(cfg) ? own.map((row) => row.map((v) => onLogAxis(v) ?? NaN)) : own;
};

/**
 * `columnValue` and `columnHasData` for a line or an area, upright and sideways. An area's value is the stack's sum,
 * which exists wherever ANY series has a cell; a line's is the first series' own, which exists only where that one does.
 */
const valueAnchors = ({ data, area, stackedPos, stackedNeg }: ReturnType<typeof lineShape>) => ({
  columnValue: data.categories.map((_, c) =>
    area ? settle(stackedPos[c] + stackedNeg[c], stackedPos[c]) : (data.series[0]?.values[c] ?? 0),
  ),
  columnHasData: area ? data.categories.map((_, c) => columnHasData(data.series, c)) : firstSeriesHasData(data),
});

/**
 * Where date categories sit along the axis, as a 0..1 fraction of its span, or null for "evenly spaced, in the order
 * given".
 *
 * Date spacing is only a time axis while the dates RUN FORWARD: everything else a line chart does with its categories
 * is indexed in the order written (the line joins `c` to `c + 1`, the forecast divider, the ribbon slabs), so days that
 * do not strictly increase would draw the line backwards and give ribbons a negative width. The test is on the PARSED
 * DAYS, not the spelling (a year-less "Jan 24" parses as a day), so a newest-first list or a duplicate date falls back
 * to even spacing and keeps the author's order.
 */
function dateSpacing({ data, numberFormat }: ChartConfig): number[] | null {
  const days = forwardDays(data.categories, numberFormat?.locale);
  if (!days) return null;
  const d0 = days[0] as number;
  const d1 = days[days.length - 1] as number;
  return days.map((d) => ((d as number) - d0) / (d1 - d0));
}

/**
 * The value scale of a line or area chart as a function of the frame, because `computeFrame` sizes the value-axis
 * column from the ticks the scale prints. The arguments are the DRAWN scale's, the log floor and `logOn` above all
 * (data topping out at 2,000,000 ends a log axis at 10,000,000), or the column is sized for an axis the chart does not
 * have. The ticks follow the data and `cfg.scale`, not the frame.
 */
function lineScaleOf(
  cfg: ChartConfig,
  all: readonly number[],
  dataMin: number,
  dataMax: number,
  logOn: boolean,
): (frame: Frame) => ValueScale {
  const lo = logOn ? logFloor(all, dataMin) : dataMin;
  return (f) => valueScale(f, lo, dataMax, cfg.scale, undefined, logOn, undefined, tickStepFloor(cfg.numberFormat));
}

/**
 * The label of an upright line point: above its mark, never above the canvas. One that would stand on the chart's title takes the
 * size the room under the title leaves it, and is not drawn where that is none. A point just under the zero line `zero`
 * takes its label below it, where the line does not run through the number.
 */
function uprightPointLabel(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  p: { fmt: NumberFormat; categories: string[] },
  zero: number,
  bottom: number,
  marks?: Map<string, number>,
): LineSeriesDraw["label"] {
  const titleInk = titleInkBottom(cfg, style);
  const titleW = cfg.title ? widestLine(String(cfg.title), titleFontSize(cfg, style), true) : 0;
  return (s, si, c, v, pt, cellColor) => {
    const text = pointLabelText(decor, v, printedSeriesName(s), p.categories[c], p.fmt);
    const underTitle = !!cfg.title && pt.x - textWidth(text, style.fontSize, !!cellColor) / 2 < titleW;
    const fs = underTitle ? aboveMarkFontSize(style.fontSize, pt.y, titleInk, 0.5 + inkLines(text)) : style.fontSize;
    if (!fs) return null;
    marks?.set(`label-${si}-${c}`, pt.y);
    // Centred on its point, and as far inward as the canvas asks: cut at the edge it would lose its end, which is the number.
    const ink = textWidth(text, fs, !!cellColor) + 4;
    const box = pointLabelBox(pt.x, ink, cfg.width);
    const under = underZero(pt.y, fs, zero, bottom);
    // Measured with all its lines here: the labels are spread by their boxes.
    const more = extraLinesHeight(lineCount(text), fs);
    return {
      kind: "text",
      x: box.x,
      // Never above the canvas: the label sits `fs * 1.65` over its point. Clamped rather than dropped, like a column
      // total, because it is the only place that point's value appears.
      y: under ? pt.y + fs * 0.25 : Math.max(0, pt.y - fs * 1.65 - more),
      w: box.w,
      h: fs * 1.4 + more,
      text,
      number: pointLabelNumber(decor, v, p.fmt),
      fontSize: fs,
      bold: !!cellColor,
      color: inkOnCanvas(cellColor ?? style.text, style.background, style.text),
      align: "center",
      valign: under ? "top" : "bottom",
      name: `label-${si}-${c}`,
    };
  };
}

/** The plot's frame. A point label stands 1.65 em over its mark: a series reaching the top of the axis gets that much room above the plot, or its label lands on the mark. */
function lineFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  shape: ReturnType<typeof lineShape>,
  scaleOf: (frame: Frame) => ValueScale,
): Frame {
  const names = decor.seriesLabels ? shape.data.series.map(printedSeriesName) : [];
  const { frame } = computeFrame(cfg, style, decor, names, scaleOf);
  if (shape.area || !decor.segmentLabels) return frame;
  const lines = pointLabelLines(decor, shape.data.series.map(printedSeriesName), cfg.data.categories);
  const over = style.fontSize * 1.65 + extraLinesHeight(lines, style.fontSize);
  const short = over - scaleOf(frame).toY(shape.dataMax);
  return short > 0 ? computeFrame(cfg, style, decor, names, scaleOf, short).frame : frame;
}

/** Is this chart a sparkline, or a table of them? The option stays with a chart whose kind changes, and no other kind takes notice of it. */
export const drawsSparkline = ({ kind, decorations }: Pick<ChartConfig, "kind" | "decorations">): boolean =>
  (kind === "line" || kind === "area") && !!decorations?.sparkline;

/** Is this line chart drawn as a slope chart? A sparkline comes first. */
export const drawsSlope = ({ kind, decorations, data }: ChartConfig): boolean =>
  kind === "line" && !!decorations?.slope && !decorations.sparkline && data.categories.length >= 2;

/** Is this line chart drawn as a bump chart: its values as ranks, on an axis of their own? A sparkline or a slope comes first. */
export const drawsBump = ({ kind, decorations, data }: ChartConfig): boolean =>
  kind === "line" && !!decorations?.bump && !decorations.sparkline && !decorations.slope && data.categories.length >= 2;

/** The chart without its band rows, which are never series. */
const withoutBandRows = (cfg: ChartConfig): ChartConfig => ({ ...cfg, data: splitBandRows(cfg.data).data });

/** The sparkline, slope or bump chart these options make of a line chart; null for an ordinary one. None of them has a ribbon. */
function lineVariant(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult | null {
  const draw = decor.sparkline ? layoutSparkline : drawsSlope(cfg) ? layoutSlope : drawsBump(cfg) ? layoutBump : null;
  if (!draw) return null;
  const drawn = draw(withoutBandRows(cfg), style, decor);
  // The levels are asked for by the config's own series index, which counts the band rows.
  if (drawn.anchors.seriesLevels) drawn.anchors.seriesLevels = ownValueLevels(cfg.data, false);
  return drawn;
}

/** Line and area charts over categories. Lines are 2pt with ≥3pt markers. */
export function layoutLine(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const variant = lineVariant(cfg, style, decor);
  if (variant) return variant;
  if ((cfg.kind === "line" || cfg.kind === "area") && cfg.horizontal) {
    return layoutLineHorizontal(cfg, style, decor);
  }
  const shape = lineShape(cfg);
  const { data, drawn, n, area, all, fmt, dataMin, dataMax } = shape;

  const logOn = drawsLogAxis(cfg);
  const scaleOf = lineScaleOf(cfg, all, dataMin, dataMax, logOn);
  const frame = lineFrame(cfg, style, decor, shape, scaleOf);
  const slots = categorySlots(frame, n, 0);
  // Date categories ("2024-03", "Jan 2025", …) space x proportionally to time —
  // while they run forward; see `dateSpacing`.
  const dateAt = area ? null : dateSpacing(cfg);
  if (dateAt) {
    const inset = slots.slotWidth / 2;
    for (let c = 0; c < n; c++) slots.centers[c] = frame.x + inset + dateAt[c] * (frame.w - inset * 2);
  }
  const scale = scaleOf(frame);
  const y0 = scale.toY(0);
  // A value a log axis has no place for is a gap, as a null is, and `bridgeGaps` bridges it.
  const plottable = (v: number | null | undefined): number | null => (logOn ? onLogAxis(v) : (v ?? null));

  const nodes: SceneNode[] = chromeNodes(cfg, style, decor, frame, slots.centers, scale);
  const lastSegMid: (number | null)[] = data.series.map(() => null);
  // The highest point of each category, above the zero line or below it; a category with none stands on the line.
  const columnTop: number[] = data.categories.map(() => Infinity);
  // Where each series tops out, for the decorations that name one (see `lineLevels`). An area fills its in below.
  const seriesLevels = lineLevels(cfg, area);

  const along = { centers: slots.centers, pos: scale.toY, sideways: false };
  pushAll(nodes, ribbonsOf(shape, style, decor, { ...along, plottable, decor }, nodes.length));

  if (area) {
    const drawing = { ...along, slot: slots.slotWidth, stepped: decor.stepped };
    const { bands, top } = areaBands(shape, drawing);
    const slabs = areaSlabNodes(shape, drawing, (si) => seriesColor(style, si, data.series[si].color), nodes.length);
    data.series.forEach((s, si) => {
      const band = bands[si];
      // The far edge of this series' own band, as the column layout publishes a segment's.
      band.reach.forEach((reach, c) => (seriesLevels[c][cfg.data.series.indexOf(s)] = reach));
      pushAll(nodes, slabs[si]);
      // A series with no data at all is not named (see `namesWithoutMark`).
      lastSegMid[si] =
        n > 0 && namesWithoutMark(s, seriesColor(style, si, s.color))
          ? scale.toY((band.lower[n - 1] + band.upper[n - 1]) / 2)
          : null;
    });
    for (let c = 0; c < n; c++) columnTop[c] = scale.toY(top[c]);
  } else {
    // Forecast boundary: categories from this index on draw dashed with
    // hollow markers; a subtle divider marks the actuals/forecast split.
    const divider = forecastDivider({ sideways: false, frame, centers: slots.centers }, decor.forecastFrom, style, n);
    if (divider) nodes.push(divider);
    const pointMarks = new Map<string, number>();
    const lines: LineSeriesDraw = {
      cfg,
      style,
      decor,
      nodes,
      sideways: false,
      n,
      pointAt: (v, c) => {
        const pv = plottable(v);
        return pv == null ? null : { x: slots.centers[c], y: scale.toY(pv) };
      },
      label: uprightPointLabel(
        cfg,
        style,
        decor,
        { fmt, categories: data.categories },
        y0,
        frame.y + frame.h,
        pointMarks,
      ),
      onPoint: (si, c, pt) => {
        columnTop[c] = Math.min(columnTop[c], pt.y);
        // The LAST DRAWN point, which is the last category only when the line reaches it: a line that stopped early
        // is still named (`namesWithoutMark`), level with where it ended.
        lastSegMid[si] = pt.y;
      },
    };
    data.series.forEach((s, si) => drawLineSeries(lines, s, si));
    // No number is moved up into the title: its own size was fitted under it, and so is every place it is moved to.
    const ink = titleInkBottom(cfg, style);
    const titleW = cfg.title ? widestLine(String(cfg.title), titleFontSize(cfg, style), true) : 0;
    // Nor onto a number of the value axis, where neither could be read.
    const standing = standingTexts(nodes.filter((n) => n.name?.startsWith("value-axis")));
    const fixed = (b: Box) => (b.y < ink && b.x < titleW) || standing(b);
    const bottom = frame.y + frame.h;
    separatePointLabels(nodes, pointMarks, style.fontSize, bottom, fixed);
    separateNeighbourLabels(nodes, pointMarks, style.fontSize, bottom, cfg.kind !== "area", fixed);
  }

  nodes.push(baselineNode(frame, y0, style));
  // The FILTERED series list, because `lastSegMid` is indexed by it: `cfg` would pair the line's end with a
  // `Band low` row's name.
  if (decor.seriesLabels)
    pushAll(nodes, seriesLabelNodes(drawn, style, nameGutter(frame, cfg, style, decor), lastSegMid));

  return {
    nodes,
    anchors: {
      categoryX: slots.centers,
      categoryWidth: data.categories.map(() => slots.colWidth || 10),
      pointWidth: POINT_WIDTH,
      columnTop: columnTop.map((y) => (y === Infinity ? y0 : y)),
      ...valueAnchors(shape),
      seriesLevels,
      baselineY: y0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: scale.toY,
    },
  };
}

/** The y of the highest point drawn at each category; `none` where no series has one. */
function highestPoints(data: ChartConfig["data"], toY: (v: number) => number, none: number): number[] {
  return data.categories.map((_, c) => {
    const ys = data.series.flatMap((s) => (s.values[c] == null ? [] : [toY(s.values[c]!)]));
    return ys.length ? minOf(ys) : none;
  });
}

/**
 * The sparkline's leading label. The gutter is capped at 38% of the width, so a descriptive title can be wider than
 * the room reserved for it: shrunk first (to three quarters of the font, never below the 5pt floor), then clipped with
 * an ellipsis to the room. A title that already fits is untouched.
 */
function sparkLabelNode(
  cfg: ChartConfig,
  label: string,
  labelW: number,
  plot: { y: number; h: number },
  style: ChartStyle,
): SceneNode {
  const fs = style.fontSize;
  const room = Math.max(1, labelW - 6);
  const labelFloor = Math.max(MIN_LABEL_FS, fs * 0.75);
  let labelFs = fs;
  while (labelFs > labelFloor && textWidth(label, labelFs) > room) labelFs = Math.max(labelFloor, labelFs - 0.5);
  return {
    kind: "text",
    x: 0,
    y: sparkTextY(cfg, plot.y + plot.h / 2, fs),
    w: room,
    h: fs * 1.5,
    text: clipToWidth(label, labelFs, room),
    fontSize: labelFs,
    color: style.text,
    align: "left",
    valign: "middle",
    name: "spark-label",
  };
}

/** Where a text of a sparkline starts so its middle is at `mid`, or as near as its ink stays on the canvas: a row of a table is hardly taller. */
function sparkTextY(cfg: ChartConfig, mid: number, fs: number): number {
  const half = Math.min(fs * 0.6, cfg.height / 2);
  return Math.min(Math.max(mid, half), cfg.height - half) - fs * 0.75;
}

/** The room a sparkline keeps for its leading label and for its trailing last value. */
export interface SparkGutters {
  labelW: number;
  endW: number;
}

/** What one sparkline needs of both, and the text of each. */
export function sparkGutters(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations = { ...DEFAULT_DECOR, ...cfg.decorations },
): SparkGutters & { label: string; endText: string } {
  const { series } = withoutBandRows(cfg).data;
  const fs = style.fontSize;
  const single = series.length === 1;
  const label = cfg.title ?? (single ? printedSeriesName(series[0]) : "");
  const all = series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const last = single ? series[0].values.filter((v): v is number => v != null).pop() : undefined;
  const endText = last === undefined ? "" : formatNumber(last, resolveFormat(all, cfg.numberFormat));
  const labelW = label ? Math.min(cfg.width * 0.38, textWidth(label, fs) + 8) : 0;
  const endW = endText ? textWidth(endText, fs) + 8 : 0;
  return {
    label,
    endText,
    labelW,
    endW: endW + differenceLead(cfg, decor, style, labelW + endW + 4),
  };
}

/** The gutters every row of a table of sparklines shares, so that a period stands under the same period; set around the build of one row. */
let sharedGutters: SparkGutters | undefined;
export function withSparkGutters<T>(gutters: SparkGutters | undefined, build: () => T): T {
  const outer = sharedGutters;
  sharedGutters = gutters;
  try {
    return build();
  } finally {
    sharedGutters = outer;
  }
}

/**
 * The dots of one sparkline series: its lowest, highest and last value where it is the only series, to stay uncluttered. A value with a
 * gap on both sides, as a series of one value, has no line to be on, so it has a dot beside others too, or it would not be there.
 */
function sparkDots(
  pts: { x: number; y: number; v: number; c: number }[],
  si: number,
  single: boolean,
  color: string,
  style: ChartStyle,
  colors?: Series["colors"],
): SceneNode[] {
  if (!pts.length) return [];
  let minP = pts[0];
  let maxP = pts[0];
  for (const p of pts) {
    if (p.v < minP.v) minP = p;
    if (p.v > maxP.v) maxP = p;
  }
  const last = pts[pts.length - 1];
  const dot = (p: { x: number; y: number }, r: number, fill: string, name: string): SceneNode => ({
    kind: "ellipse",
    // With no leading label the first value stands on the chart's edge, where half its dot would be off it.
    cx: Math.max(r, p.x),
    cy: p.y,
    rx: r,
    ry: r,
    fill,
    name,
  });
  const ends = [dot(minP, 1.9, style.negative, `spark-min-${si}`), dot(maxP, 1.9, "#1a9e6e", `spark-max-${si}`)];
  const lone = pts.flatMap((p, i) =>
    p !== last && !(pts[i - 1]?.c === p.c - 1) && !(pts[i + 1]?.c === p.c + 1)
      ? [dot(p, 2.1, color, `spark-lone-${si}-${p.c}`)]
      : [],
  );
  const lastDot = single || pts.length === 1 || pts[pts.length - 2].c < last.c - 1;
  // A cell with a colour of its own is dotted in it, over the others.
  const cells = pts.flatMap((p) => (colors?.[p.c] ? [dot(p, 2.4, colors[p.c]!, `spark-cell-${si}-${p.c}`)] : []));
  return [...lone, ...(single ? ends : []), ...(lastDot ? [dot(last, 2.1, color, `spark-last-${si}`)] : []), ...cells];
}

/** Light area fill under a sparkline's line (area kind only): per-segment rects to the floor, none across a gap. */
function sparkFill(
  pts: { x: number; y: number; c: number }[],
  si: number,
  fill: string,
  floor: number,
  held: SceneNode[],
): SceneNode[] {
  const out: SceneNode[] = [];
  for (let i = 0; i < pts.length - 1; i++) {
    checkNodeBudget(held.length + out.length, held);
    if (pts[i + 1].c > pts[i].c + 1) continue;
    const span = pts[i + 1].x - pts[i].x;
    // Capped at 8: `slabSteps`' 24 is the column/area budget, and a sparkline exists to stay well under the
    // Office.js shape budget.
    const steps = Math.min(8, slabSteps(span));
    const w = span / steps;
    for (let k = 0; k < steps; k++) {
      const t = (k + 0.5) / steps;
      const y = pts[i].y + (pts[i + 1].y - pts[i].y) * t;
      const h = Math.max(0, floor - y);
      out.push({ kind: "rect", x: pts[i].x + k * w, y, w: w + 0.5, h, fill, name: `spark-fill-${si}-${i}-${k}` });
    }
  }
  return out;
}

/**
 * Sparkline: a compact, chrome-less trend line sized to sit inline. No axes, gridlines or category labels: a thin
 * line, an optional leading label (the title / series name) and a trailing value, with dots on the min (red), max
 * (green) and last points.
 */
function layoutSparkline(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const area = cfg.kind === "area";
  const single = data.series.length === 1;
  const all = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const { lo, hi } = valueRange(cfg, all);
  const span = hi - lo || 1;

  // Leading label (title/series name) and trailing last value reserve gutters.
  const own = sparkGutters(cfg, style, decor);
  const { label, endText } = own;
  const { labelW, endW } = sharedGutters ?? own;
  const padY = Math.max(2, cfg.height * 0.16);
  const top = padY + (decor.headroom ?? 0);
  const plot = {
    x: labelW,
    y: top,
    w: Math.max(10, cfg.width - labelW - endW - 4),
    // The label and the last value reach a little out of the plot, and a footnote stands under them.
    h: Math.max(4, cfg.height - top - Math.max(padY, footnoteH(cfg, style, decor) + 4)),
  };
  const xs = data.categories.map((_, c) => plot.x + (n === 1 ? plot.w / 2 : (c / (n - 1)) * plot.w));
  // Clipped to the range, as `valueScale`'s `toY` is: a scale narrower than the data must not let it run off the end.
  const toY = (v: number) => plot.y + (1 - (Math.max(lo, Math.min(hi, v)) - lo) / span) * plot.h;

  const nodes: SceneNode[] = [];
  if (label) nodes.push(sparkLabelNode(cfg, label, labelW, plot, style));

  const points = data.series.map((s) =>
    s.values
      .map((v, c) => (v == null ? null : { x: xs[c], y: toY(v), v, c }))
      .filter((p): p is { x: number; y: number; v: number; c: number } => p != null),
  );
  // Every series' fill before any series' line, or a later fill paints over an earlier line.
  if (area)
    points.forEach((pts, si) =>
      pushAll(
        nodes,
        sparkFill(
          pts,
          si,
          lerpColor(style.background, flatOver(seriesColor(style, si, data.series[si].color), style.background), 0.16),
          plot.y + plot.h,
          nodes,
        ),
      ),
    );
  data.series.forEach((s, si) => {
    const color = seriesColor(style, si, s.color);
    const pts = points[si];
    for (let i = 0; i < pts.length - 1; i++) {
      checkNodeBudget(nodes.length, nodes);
      // A missing value is a gap, as on a line chart (**Bridge gaps** is not for a sparkline).
      if (pts[i + 1].c > pts[i].c + 1) continue;
      nodes.push({
        kind: "line",
        x1: pts[i].x,
        y1: pts[i].y,
        x2: pts[i + 1].x,
        y2: pts[i + 1].y,
        stroke: color,
        strokeWidth: 1.25,
        name: `spark-${si}-${pts[i + 1].c}`,
      });
    }
    pushAll(nodes, sparkDots(pts, si, single, color, style, s.colors));
    if (endText && pts.length) {
      nodes.push({
        kind: "text",
        x: plot.x + plot.w + 4,
        y: sparkTextY(cfg, pts[pts.length - 1].y, fs),
        w: endW,
        h: fs * 1.5,
        text: endText,
        fontSize: fs,
        bold: true,
        color: inkOnCanvas(color, style.background, style.text),
        align: "left",
        valign: "middle",
        name: `spark-end-${si}`,
      });
    }
  });

  return {
    nodes,
    anchors: {
      categoryX: xs,
      categoryWidth: data.categories.map(() => plot.w / Math.max(1, n)),
      pointWidth: POINT_WIDTH,
      columnTop: highestPoints(data, toY, plot.y),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      columnHasData: firstSeriesHasData(data),
      seriesLevels: ownValueLevels(data),
      baselineY: plot.y + plot.h,
      plot,
      valueToY: toY,
    },
  };
}

/**
 * The two name gutters of a bump chart, capped at about a third of the width each (the plot is what is left after both, so uncapped
 * it goes negative on a narrow chart at a large font), with the names shrunk to what the cap leaves and clipped past the floor.
 */
function bumpNames(cfg: ChartConfig, style: ChartStyle, decor: Decorations) {
  const { series } = cfg.data;
  const fs = style.fontSize;
  const nameW = Math.min(
    cfg.width * 0.34,
    Math.max(fs * 3, maxOf(series.map((s) => textWidth(printedSeriesName(s), fs)))) + fs,
  );
  const nameRoom = Math.max(1, nameW - fs * 0.5);
  let nameFs = fs;
  while (nameFs > MIN_LABEL_FS && series.some((s) => textWidth(printedSeriesName(s), nameFs) > nameRoom))
    nameFs = Math.max(MIN_LABEL_FS, nameFs - 0.5);
  // The names at the right start past a difference arrow that ends at the last period.
  return { nameW, nameRoom, nameFs, lead: differenceLead(cfg, decor, style, nameW * 2) };
}

/**
 * Bump chart: rank-over-time. Categories are periods (x); each series is an
 * entity whose values are ranks (1 = best). Ranks map onto an inverted integer
 * axis (rank 1 at the top) with thick lines, round markers and a "Name" label
 * at both ends of every line.
 */
function layoutBump(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const titleH = titleHeight(cfg, style);
  const { nameW, nameRoom, nameFs, lead } = bumpNames(cfg, style, decor);
  // A name of several lines stands half its height above the top row and under the last.
  const nameMore = extraLinesHeight(maxLineCount(data.series.map(printedSeriesName)), nameFs);
  const headerH = fs * 2.2 + extraLinesHeight(maxLineCount(data.categories), fs) + nameMore / 2;
  const arrowH = arrowBandH(cfg, style, decor);
  const ranks = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const maxRank = maxOf(ranks, 1);
  // The last row's names reach a little under it, and a footnote stands under them.
  const footH = Math.max(fs * 1.6, footnoteH(cfg, style, decor) + fs * 0.7) + nameMore / 2;
  // The top row is rank 1 unless the data holds something lower (a 0-based ranking, a negative). The range starts at
  // the lowest value there is, so every rank stays on the chart in its own row; clamping to 1 would put two ranks on
  // one row. Seeded with 1, so the documented ranking is unchanged.
  const minRank = minOf(ranks, 1);
  const plot = fitPlot(cfg, {
    x: nameW,
    y: titleH + headerH + arrowH,
    w: cfg.width - nameW * 2 - lead,
    h: cfg.height - titleH - headerH - arrowH - footH,
  });
  const xs = data.categories.map((_, c) => plot.x + (n === 1 ? 0 : (c / (n - 1)) * plot.w));
  const toY = (rank: number) =>
    plot.y + (maxRank === minRank ? plot.h / 2 : ((rank - minRank) / (maxRank - minRank)) * plot.h);

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Period headers along the top, where the band they sit in is ON the canvas: chrome that cannot be paid for is not
  // drawn; the ranks and their end labels are the chart.
  const headerFits = titleH + headerH <= cfg.height;
  if (headerFits)
    pushAll(
      nodes,
      periodHeaderNodes(cfg, style, xs, plot.w, titleH, headerH - nameMore / 2, {
        bold: true,
        color: style.text,
        name: (c) => `period-${c}`,
      }),
    );

  // Two lines that end on one rank have their names under each other, not on each other. Ranks a row apart stay where they are.
  const nameGap = Math.min(nameFs * 1.25 + nameMore, maxRank === minRank ? Infinity : plot.h / (maxRank - minRank));
  const nameYs = (rankOf: (values: (number | null)[]) => number | null | undefined) =>
    placeEndLabels(
      data.series.map((s) => {
        const rank = rankOf(s.values);
        return rank == null ? null : toY(rank);
      }),
      plot,
      fs,
      cfg.height,
      nameGap,
      nameMore,
    );
  // A name stands at an edge its line reaches: beside the last column, the name of a line that stopped earlier read as its rank
  // there. A line that reaches neither edge is named on the right, or it would have no name at all.
  const leftYs = nameYs((values) => values[0]);
  const rightYs = nameYs(
    (values) => values[n - 1] ?? (values[0] == null ? values.filter((v) => v != null).pop() : null),
  );

  data.series.forEach((s, si) => {
    const color = seriesColor(style, si, s.color);
    // The name is written on the canvas: the line's colour where it reads there, else the chart's text colour.
    const nameInk = inkOnCanvas(color, style.background, style.text);
    let prev: { x: number; y: number } | null = null;
    s.values.forEach((v, c) => {
      checkNodeBudget(nodes.length, nodes);
      if (v == null) {
        if (!decor.bridgeGaps) prev = null;
        return;
      }
      const pt = { x: xs[c], y: toY(v) };
      if (prev)
        nodes.push({
          kind: "line",
          x1: prev.x,
          y1: prev.y,
          x2: pt.x,
          y2: pt.y,
          stroke: color,
          strokeWidth: 3.5,
          name: `bump-${si}-${c}`,
        });
      prev = pt;
    });
    s.values.forEach((v, c) => {
      checkNodeBudget(nodes.length, nodes);
      if (v == null) return;
      const cellColor = s.colors?.[c];
      const br = markInFrame(cfg, xs[c], toY(v), cellColor ? 5 : 4);
      if (br > 0)
        nodes.push({
          kind: "ellipse",
          cx: xs[c],
          cy: toY(v),
          rx: br,
          ry: br,
          fill: cellColor ?? color,
          stroke: style.background,
          strokeWidth: 1.5,
          name: `bump-marker-${si}-${c}`,
        });
    });
    // The name at both ends of the line.
    const ends = [
      { side: "l", y: leftYs[si], x: 0, align: "right" },
      { side: "r", y: rightYs[si], x: plot.x + plot.w + lead + fs * 0.5, align: "left" },
    ] as const;
    for (const { side, y, x, align } of ends)
      if (y != null)
        nodes.push({
          kind: "text",
          x,
          // Clamped into the canvas: the top rank sits at the plot's own top edge.
          y: Math.max(0, Math.min(y - fs * 0.75, cfg.height - fs * 1.5)),
          w: nameRoom,
          h: fs * 1.5,
          text: clipToWidth(printedSeriesName(s), nameFs, nameRoom),
          fontSize: nameFs,
          bold: true,
          color: nameInk,
          align,
          valign: "middle",
          name: side === "l" ? `bump-label-l-${si}` : `bump-label-r-${si}`,
        });
  });

  return {
    nodes,
    anchors: {
      namesFoot: titleH + headerH,
      ranks: true,
      categoryX: xs,
      categoryWidth: data.categories.map(() => fs * 2),
      pointWidth: POINT_WIDTH,
      columnTop: highestPoints(data, toY, plot.y),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      columnHasData: firstSeriesHasData(data),
      seriesLevels: ownValueLevels(data),
      baselineY: plot.y + plot.h,
      plot,
      valueToY: toY,
    },
  };
}

/**
 * Date spacing puts some rows close together and leaves the rest wide apart. Only a number that would print over
 * one on a row above is left out: the size stays that of an even row.
 */
function dropNumbersPrintedOver(nodes: SceneNode[], marks: ReadonlyMap<string, number>): void {
  const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && marks.has(n.name ?? ""));
  numbers.sort((a, b) => a.y - b.y);
  const kept: Box[] = [];
  const dropped = new Set<SceneNode>();
  for (const number of numbers) {
    const box = tightBox(number);
    if (kept.some((o) => overlaps(o, box))) dropped.add(number);
    else kept.push(box);
  }
  let held = 0;
  for (const node of nodes) if (!dropped.has(node)) nodes[held++] = node;
  nodes.length = held;
}

/** The y of each category's row on a sideways line chart. Date categories space proportionally to time, as upright,
 * while they run forward (see `dateSpacing`). */
function sidewaysRows(cfg: ChartConfig, frame: Frame, n: number, area: boolean): number[] {
  const slot = frame.h / Math.max(1, n);
  const dateAt = area ? null : dateSpacing(cfg);
  if (!dateAt) return cfg.data.categories.map((_, c) => frame.y + slot * (c + 0.5));
  return dateAt.slice(0, n).map((at) => frame.y + slot / 2 + at * (frame.h - slot));
}

/**
 * Horizontal "profile chart": line / area rotated 90°, categories down the left axis and values extending to the
 * right. Kept separate from the vertical path so that stays byte-identical.
 */
function layoutLineHorizontal(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  // The chrome legends `cfg.data.series`, so it has to see the list the plot draws (`drawn`), or a band row that is
  // not drawn would still get a legend chip.
  const shape = lineShape(cfg);
  const { data, drawn, n, area, fmt, dataMin, dataMax } = shape;
  const fs = style.fontSize;

  const frame = computeFrameHorizontal(drawn, style, decor);
  const scale = valueScale(
    frame,
    dataMin,
    dataMax,
    cfg.scale,
    undefined,
    undefined,
    undefined,
    tickStepFloor(cfg.numberFormat),
  );
  // Clamped like `scale.toY` is: a manual scale narrower than the data must not extrapolate off the slide.
  const toX = (v: number) =>
    frame.x + Math.max(0, Math.min(frame.w, ((v - scale.min) / (scale.max - scale.min || 1)) * frame.w));
  const slotH = frame.h / Math.max(1, n);
  const centers = sidewaysRows(cfg, frame, n, area);
  const x0 = toX(0);

  // No legend block here: `horizontalChrome` already draws the shared, wrapping one.
  const nodes: SceneNode[] = horizontalChrome(drawn, style, decor, frame, centers, scale, (v) => toX(v) - frame.x);
  const columnTop: number[] = data.categories.map(() => x0);

  // The confidence band and the plan-vs-actual ribbon.
  const along = { centers, pos: toX, sideways: true };
  pushAll(nodes, ribbonsOf(shape, style, decor, { ...along, plottable: (v) => v ?? null, decor }, nodes.length));

  if (area) {
    const drawing = { ...along, slot: slotH, stepped: decor.stepped };
    const { top } = areaBands(shape, drawing);
    for (const slabs of areaSlabNodes(
      shape,
      drawing,
      (si) => seriesColor(style, si, data.series[si].color),
      nodes.length,
    ))
      pushAll(nodes, slabs);
    for (let c = 0; c < n; c++) columnTop[c] = toX(top[c]);
  } else {
    // The actuals/forecast divider: a HORIZONTAL rule, because the categories run down the side.
    const divider = forecastDivider({ sideways: true, frame, centers }, decor.forecastFrom, style, n);
    if (divider) nodes.push(divider);
    const pointMarks = new Map<string, number>();
    const pointLines = pointLabelLines(decor, data.series.map(printedSeriesName), data.categories);
    const pointFs = bandFontSize(fs, slotH, 1.4 + extraLinesHeight(pointLines, 1));
    const lines: LineSeriesDraw = {
      cfg,
      style,
      decor,
      nodes,
      sideways: true,
      n,
      pointAt: (v, c) => (v == null ? null : { x: toX(v), y: centers[c] }),
      label: (s, si, c, v, pt, cellColor) => {
        if (!pointFs) return null;
        // `labelContent` is read here as it is upright.
        const text = pointLabelText(decor, v, printedSeriesName(s), data.categories[c], fmt);
        const name = `label-${si}-${c}`;
        pointMarks.set(name, pt.x);
        const more = extraLinesHeight(lineCount(text), pointFs);
        return {
          kind: "text",
          ...labelBesidePoint(pt.x, text, pointFs, 4, cfg.width, pointFs * 3),
          // With all its lines, so the spreading and the canvas clamp see what is drawn.
          y: Math.max(0, Math.min(pt.y - pointFs * 0.75 - more / 2, cfg.height - pointFs * 1.5 - more)),
          h: pointFs * 1.5 + more,
          text,
          number: pointLabelNumber(decor, v, fmt),
          fontSize: pointFs,
          // A cell with a colour of its own writes its number in it, not bold: sideways the wider writing cost numbers
          // their places.
          color: inkOnCanvas(cellColor ?? style.text, style.background, style.text),
          valign: "middle",
          name,
        };
      },
      onPoint: (_si, c, pt) => {
        columnTop[c] = Math.max(columnTop[c], pt.x);
      },
    };
    data.series.forEach((s, si) => drawLineSeries(lines, s, si));
    separateSidewaysLabels(nodes, pointMarks, pointFs, frame.x, cfg.width, cfg.height);
    dropNumbersPrintedOver(nodes, pointMarks);
  }

  nodes.push(sidewaysBaselineNode(frame, x0, style));

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => slotH * 0.6),
      pointWidth: POINT_WIDTH,
      columnTop,
      ...valueAnchors(shape),
      baselineY: x0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      // Published because `Error` and `Target` rows are extracted whatever the orientation and need a map to be drawn back.
      valueToX: toX,
    },
  };
}
