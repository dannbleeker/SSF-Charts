import type { ChartConfig, ChartData, ChartStyle, Decorations, NumberFormat } from "../types";
import { maxOf, minOf, pushAll } from "../agg";
import { textWidth, type SceneNode } from "../scene";
import { formatNumber, forwardDays, resolveFormat, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { inkOnCanvas, lerpColor } from "../color";
import { clipToWidth } from "../elements";
import {
  MIN_LABEL_FS,
  baselineNode,
  categorySlots,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  fitPlot,
  labelBesidePoint,
  markInFrame,
  pointLabelText,
  logFloor,
  titleHeight,
  titleNode,
  valueScale,
  type Frame,
  type ValueScale,
  nameGutter,
  printedSeriesName,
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
  slabSteps,
  splineSegments,
  type LineSeriesDraw,
} from "./line-draw";
import { separateNeighbourLabels, separatePointLabels, separateSidewaysLabels } from "./line-labels";
import { checkNodeBudget } from "../node-budget";
import { layoutSlope, periodHeaderNodes, placeEndLabels, valueRange } from "./line-slope";

// The sampler lives in `line-draw.ts`, shared with the sideways layout; tests and other
// layouts import it from here.
export { splineSegments };

/**
 * The levels `layoutLine` starts from, for the decorations that name a series
 * (`difference.series`, `callouts[].series`, `cagr.series`).
 *
 * THIS LAYOUT PUBLISHED NONE, so on a line chart `series: 1` was ignored and the
 * arrow compared series 0 — "+100%" for a flat series — and on an area chart
 * every series below the top one was given the stack total. Lines stand on the
 * baseline, so a line's level is its own value; an area stacks, so its level is
 * the running sum, which the area loop fills in as it stacks. NaN until then, and
 * for a row that draws no mark at all (a band row on an area chart) — see
 * `levelOf` in `decor.ts`.
 */
const lineLevels = (cfg: ChartConfig, area: boolean): number[][] =>
  area ? cfg.data.categories.map(() => cfg.data.series.map(() => NaN)) : ownValueLevels(cfg.data);

/**
 * `columnHasData` and `seriesLevels` for `layoutLine`'s anchors. An area's value
 * is the stack's sum, which exists wherever ANY series has a cell; a line's is the
 * first series' own, which exists only where that one does. Each answers for the
 * number it sits beside.
 */
const measuredAnchors = (data: ChartData, area: boolean, seriesLevels: number[][]) => ({
  columnHasData: area ? data.categories.map((_, c) => columnHasData(data.series, c)) : firstSeriesHasData(data),
  seriesLevels,
});

/**
 * Where date categories sit along the axis, as a 0..1 fraction of its span — or
 * null, which means "evenly spaced, in the order given".
 *
 * Date spacing is only a time axis while the dates RUN FORWARD. Every other
 * thing a line chart does with its categories is indexed in the order they were
 * written — the line joins point `c` to point `c + 1`, the forecast divider sits
 * between `forecastFrom - 1` and `forecastFrom`, a ribbon slab marches from one
 * centre to the next — so a list whose days do not strictly increase drew its
 * line backwards across the plot and gave the ribbons a negative width.
 *
 * Measured 2026-10-24 on `Oct 23, Nov 23, Dec 23, Jan 24, Feb 24`: the parser
 * reads "Jan 24" as 24 January in V8's default year, so the new year's two
 * months landed at x 45 and 79 and the three before them at 343 to 410 — the
 * line ran 413 -> 48 across the whole plot between December and January.
 * `format.ts` fixed that for "Jan-24" only, and its comment is explicit that the
 * space form is left to `Date.parse` because it is ambiguous with a day. Labels
 * with no year at all are not ambiguous and break the same way: Excel's own
 * d-mmm display ("28-Dec", "4-Jan") and "28 Dec" / "4 Jan" put the December
 * points of a weekly series into 14pt at the right edge. Out-of-order dates
 * zigzag, and a duplicate date puts two points on one x.
 *
 * So the test is on the PARSED DAYS rather than on the spelling: this layout
 * cannot tell a wrapped year from a mistyped one, and does not need to. Where the
 * days do not strictly increase it falls back to the even spacing every other
 * category list gets, which keeps the categories in the order the author gave
 * them. A newest-first list is in that group on purpose — it used to be laid out
 * oldest-first with its line drawn right to left, a reordering nothing else in
 * the chart agreed with.
 */
function dateSpacing(categories: string[]): number[] | null {
  const days = forwardDays(categories);
  if (!days) return null;
  const d0 = days[0] as number;
  const d1 = days[days.length - 1] as number;
  return days.map((d) => ((d as number) - d0) / (d1 - d0));
}

/**
 * The value scale of a line or area chart as a function of the frame it is drawn
 * against.
 *
 * A function of the frame because the frame needs it: `computeFrame` sizes the
 * value-axis column from the ticks the scale prints, and the scale maps onto the
 * plot that column leaves (the column chart's `scaleOf`, the waterfall's). The
 * arguments are the DRAWN scale's — the log floor and `logOn` above all, since data
 * topping out at 2,000,000 ends a linear axis there and a log axis at the decade
 * above, 10,000,000 — or the column is sized for an axis the chart does not have
 * (`test/fix-v1-value-axis-gutters.test.ts`). The ticks follow the data and
 * `cfg.scale`, not the frame, so the scale asked at the usual column width prints
 * the ticks the one asked at the width it settles on does.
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

/** The label of an upright line point: above its mark, never above the canvas. */
function uprightPointLabel(
  style: ChartStyle,
  decor: Decorations,
  p: { fmt: NumberFormat; categories: string[] },
  marks?: Map<string, number>,
): LineSeriesDraw["label"] {
  const fs = style.fontSize;
  return (s, si, c, v, pt, cellColor) => {
    marks?.set(`label-${si}-${c}`, pt.y);
    return {
      kind: "text",
      x: pt.x - 30,
      // Never above the canvas. The label sits `fs * 1.65` over its own
      // point, so a series touching the top of the plot put it off the
      // chart — 39.2pt past the top at a 32pt font. Clamped rather than
      // dropped, on the same reasoning as a column total: this is the
      // value of ITS point and appears nowhere else, and an overlapping
      // label still reads where an off-canvas one is lost.
      y: Math.max(0, pt.y - fs * 1.65),
      w: 60,
      h: fs * 1.4,
      text: pointLabelText(decor, v, printedSeriesName(s), p.categories[c], p.fmt),
      fontSize: fs,
      bold: !!cellColor,
      color: cellColor ?? style.text,
      align: "center",
      valign: "bottom",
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
  const short = style.fontSize * 1.65 - scaleOf(frame).toY(shape.dataMax);
  return short > 0 ? computeFrame(cfg, style, decor, names, scaleOf, short).frame : frame;
}

/** Line and area charts over categories. Lines are 2pt with ≥3pt markers. */
export function layoutLine(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  if ((cfg.kind === "line" || cfg.kind === "area") && decor.sparkline) {
    return layoutSparkline(cfg, style, decor);
  }
  if (cfg.kind === "line" && decor.slope && cfg.data.categories.length >= 2) {
    return layoutSlope(cfg, style, decor);
  }
  if (cfg.kind === "line" && decor.bump && cfg.data.categories.length >= 2) {
    return layoutBump(cfg, style, decor);
  }
  if ((cfg.kind === "line" || cfg.kind === "area") && cfg.horizontal) {
    return layoutLineHorizontal(cfg, style, decor);
  }
  const shape = lineShape(cfg);
  const { data, drawn, n, area, all, fmt, dataMin, dataMax } = shape;

  const logOn = !area && !!cfg.logScale;
  const scaleOf = lineScaleOf(cfg, all, dataMin, dataMax, logOn);
  const frame = lineFrame(cfg, style, decor, shape, scaleOf);
  const slots = categorySlots(frame, n, 0);
  // Date categories ("2024-03", "Jan 2025", …) space x proportionally to time —
  // while they run forward; see `dateSpacing`.
  const dateAt = area ? null : dateSpacing(data.categories);
  if (dateAt) {
    const inset = slots.slotWidth / 2;
    for (let c = 0; c < n; c++) slots.centers[c] = frame.x + inset + dateAt[c] * (frame.w - inset * 2);
  }
  const scale = scaleOf(frame);
  const y0 = scale.toY(0);
  /**
   * A value a log axis has no place for, read as a gap.
   *
   * `valueScale`'s log `toY` clamps with `Math.max(v, min)`, which is right for
   * a bar — it starts at the floor, so a value under the axis draws nothing —
   * and a LIE for a point: zero and every negative landed exactly on the bottom
   * decade line, drawn as a marker at `10` and joined to its neighbours by a
   * line, indistinguishable from a genuine 10. A series that starts at zero is
   * an ordinary thing to log-scale, and the chart said it started at the axis
   * minimum instead.
   *
   * A gap rather than a clamp, because that is what this layout already does
   * with a value it cannot place (`null`), and a break in the line is visible
   * where a point on the floor is not. `bridgeGaps` still bridges it, which is
   * the caller saying they would rather have the connection.
   */
  const plottable = (v: number | null | undefined): number | null => (v == null || (logOn && v <= 0) ? null : v);

  const nodes: SceneNode[] = chromeNodes(cfg, style, decor, frame, slots.centers, scale);
  const lastSegMid: (number | null)[] = data.series.map(() => null);
  const columnTop: number[] = data.categories.map(() => y0);
  // Where each series tops out, for the decorations that name one — see
  // `lineLevels`. An area fills its in below, as it stacks.
  const seriesLevels = lineLevels(cfg, area);

  const along = { centers: slots.centers, pos: scale.toY, sideways: false };
  pushAll(nodes, ribbonsOf(shape, style, decor, along, nodes.length));

  if (area) {
    // Stacked areas drawn as per-category slabs (the live add-in has no polygon fill).
    const { bands, top } = areaBands(shape);
    data.series.forEach((s, si) => {
      checkNodeBudget(nodes.length, nodes);
      const band = bands[si];
      // The stack's reach AFTER this series — the same sum the column layout
      // publishes, so a level arrow on an area chart reads like one on a stack.
      band.reach.forEach((reach, c) => (seriesLevels[c][cfg.data.series.indexOf(s)] = reach));
      // A series with no value at all draws no slabs: its band is a zero-height sliver per
      // category, a shape on the slide that is nothing.
      if (s.values.some((v) => v != null))
        pushAll(
          nodes,
          areaSlabNodes(
            { ...along, n, stepped: decor.stepped },
            band,
            seriesColor(style, si, s.color),
            si,
            nodes.length,
          ),
        );
      // A series with no data at all is not named — see `namesWithoutMark`.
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
      label: uprightPointLabel(style, decor, { fmt, categories: data.categories }, pointMarks),
      onPoint: (si, c, pt) => {
        columnTop[c] = Math.min(columnTop[c], pt.y);
        // The LAST DRAWN point, which is the last category only when the line
        // reaches it. Taken from the last category alone, a line that stopped one
        // period early (a blank last cell) was named nowhere — upright there is no
        // legend — see `namesWithoutMark`. A gap is not a value a stand-in could
        // be drawn at, so the name is level with where the line ended.
        lastSegMid[si] = pt.y;
      },
    };
    data.series.forEach((s, si) => drawLineSeries(lines, s, si));
    separatePointLabels(nodes, pointMarks, style.fontSize, frame.y + frame.h);
    separateNeighbourLabels(nodes, pointMarks, style.fontSize, frame.y + frame.h, cfg.kind !== "area");
  }

  nodes.push(baselineNode(frame, y0, style));
  // The FILTERED series list, because `lastSegMid` is indexed by it. Handing
  // over `cfg` paired the drawn line's end-y with `cfg.data.series[0].name`, so
  // a chart whose `Band low` / `Band high` rows came first labelled its one
  // drawn line "Band low" — a row the reference says is never drawn as a line
  // at all.
  if (decor.seriesLabels)
    pushAll(nodes, seriesLabelNodes(drawn, style, nameGutter(frame, cfg, style, decor), lastSegMid));

  return {
    nodes,
    anchors: {
      categoryX: slots.centers,
      categoryWidth: data.categories.map(() => slots.colWidth || 10),
      columnTop,
      columnValue: area
        ? data.categories.map((_, c) => shape.stackedPos[c] + shape.stackedNeg[c])
        : data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      ...measuredAnchors(data, area, seriesLevels),
      baselineY: y0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: scale.toY,
    },
  };
}

/**
 * The sparkline's leading label. The gutter is capped at 38% of the width, so a descriptive title is
 * wider than the room reserved for it and ran under the plot. Shrunk first (to three quarters of the
 * font, never below the 5pt floor), then clipped with an ellipsis to the room; a title that already
 * fits is untouched.
 */
function sparkLabelNode(label: string, labelW: number, plot: { y: number; h: number }, style: ChartStyle): SceneNode {
  const fs = style.fontSize;
  const room = Math.max(1, labelW - 6);
  const labelFloor = Math.max(MIN_LABEL_FS, fs * 0.75);
  let labelFs = fs;
  while (labelFs > labelFloor && textWidth(label, labelFs) > room) labelFs = Math.max(labelFloor, labelFs - 0.5);
  return {
    kind: "text",
    x: 0,
    y: plot.y + plot.h / 2 - fs * 0.75,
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

/**
 * Sparkline: a compact, chrome-less trend line sized to sit inline (think
 * Tufte's "word-sized graphic"). No axes, gridlines or category labels — just
 * a thin line, an optional leading label (the title / series name) and a
 * trailing value, with dots on the min (red), max (green) and last points.
 * Pair with `multiples` to get a table of sparklines, one per series.
 */
function layoutSparkline(cfg: ChartConfig, style: ChartStyle, _decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const area = cfg.kind === "area";
  const single = data.series.length === 1;
  const all = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const fmt = resolveFormat(all, cfg.numberFormat);
  const { lo, hi } = valueRange(cfg, all);
  const span = hi - lo || 1;

  // Leading label (title/series name) and trailing last value reserve gutters.
  const label = cfg.title ?? (single ? data.series[0].name : "");
  const labelW = label ? Math.min(cfg.width * 0.38, textWidth(label, fs) + 8) : 0;
  const lastVal = single ? ([...data.series[0].values].reverse().find((v): v is number => v != null) ?? null) : null;
  const endText = lastVal != null ? formatNumber(lastVal, fmt) : "";
  const endW = endText ? textWidth(endText, fs) + 8 : 0;
  const padY = Math.max(2, cfg.height * 0.16);
  const plot = {
    x: labelW,
    y: padY,
    w: Math.max(10, cfg.width - labelW - endW - 4),
    h: Math.max(4, cfg.height - padY * 2),
  };
  const xs = data.categories.map((_, c) => plot.x + (n === 1 ? plot.w / 2 : (c / (n - 1)) * plot.w));
  // Clipped to the range, as `valueScale`'s `toY` clips to the plot: a scale
  // narrower than the data is a scale the data runs off the end of. The value is
  // clipped rather than the result so that a value inside the range maps through
  // exactly the arithmetic it always did.
  const toY = (v: number) => plot.y + (1 - (Math.max(lo, Math.min(hi, v)) - lo) / span) * plot.h;

  const nodes: SceneNode[] = [];
  if (label) nodes.push(sparkLabelNode(label, labelW, plot, style));

  data.series.forEach((s, si) => {
    const color = seriesColor(style, si, s.color);
    const pts = s.values
      .map((v, c) => (v == null ? null : { x: xs[c], y: toY(v), v, c }))
      .filter((p): p is { x: number; y: number; v: number; c: number } => p != null);
    // Light area fill under the line (area kind only), per-segment rects to the floor.
    if (area) {
      const fill = lerpColor(style.background, color, 0.16);
      const floor = plot.y + plot.h;
      for (let i = 0; i < pts.length - 1; i++) {
        checkNodeBudget(nodes.length, nodes);
        const span = pts[i + 1].x - pts[i].x;
        // Cap at the sparkline's pre-#128 fixed count: slabSteps' 24 is the
        // column/area budget, so a wide sparkline segment tripled its shape count
        // and blew the Office.js budget a sparkline exists to stay well under.
        const steps = Math.min(8, slabSteps(span));
        const w = span / steps;
        for (let k = 0; k < steps; k++) {
          const t = (k + 0.5) / steps;
          const y = pts[i].y + (pts[i + 1].y - pts[i].y) * t;
          nodes.push({
            kind: "rect",
            x: pts[i].x + k * w,
            y,
            w: w + 0.5,
            h: Math.max(0, floor - y),
            fill,
            name: `spark-fill-${si}-${i}-${k}`,
          });
        }
      }
    }
    for (let i = 0; i < pts.length - 1; i++) {
      checkNodeBudget(nodes.length, nodes);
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
    // Min / max / last dots (single-series only, to stay uncluttered).
    if (single && pts.length) {
      let minP = pts[0];
      let maxP = pts[0];
      for (const p of pts) {
        if (p.v < minP.v) minP = p;
        if (p.v > maxP.v) maxP = p;
      }
      const last = pts[pts.length - 1];
      nodes.push(
        { kind: "ellipse", cx: minP.x, cy: minP.y, rx: 1.9, ry: 1.9, fill: style.negative, name: `spark-min-${si}` },
        { kind: "ellipse", cx: maxP.x, cy: maxP.y, rx: 1.9, ry: 1.9, fill: "#1a9e6e", name: `spark-max-${si}` },
        { kind: "ellipse", cx: last.x, cy: last.y, rx: 2.1, ry: 2.1, fill: color, name: `spark-last-${si}` },
      );
      if (endText) {
        nodes.push({
          kind: "text",
          x: plot.x + plot.w + 4,
          y: last.y - fs * 0.75,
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
    }
  });

  return {
    nodes,
    anchors: {
      categoryX: xs,
      categoryWidth: data.categories.map(() => plot.w / Math.max(1, n)),
      columnTop: data.categories.map(() => plot.y),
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
  const headerH = fs * 2.2;
  const ranks = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const maxRank = maxOf(ranks, 1);
  /**
   * The top row is rank 1 — unless the data holds something lower.
   *
   * `toY` below measured every rank from 1, so a rank below it went ABOVE the
   * plot by a whole row pitch or more: a 0-based ranking, a typo'd 0 among five
   * 1-based ranks, a negative, or bump switched on over ordinary line data with
   * negatives in it. The markers were dropped by `markInFrame` and the line
   * segments were kept at the raw y. Measured 2026-10-24 at 480x300: a 0-based
   * ranking of three drew lines from y = -252, a -3 to y = -1056, and one 0 among
   * five ranks to y = -51 — ink on the slide above the chart, which
   * `frame-fit.test.ts` says nothing a chart draws may be.
   *
   * Not clamped to 1, which would put 0 and 1 on the same row and call two
   * different ranks the same. The range simply starts at the lowest value there
   * is, so a 0-based ranking reads top-down from 0 and every rank stays on the
   * chart in its own row. Seeded with 1, so for every ranking that starts at 1
   * — the documented one — `minRank` is 1 and nothing moves.
   */
  const minRank = minOf(ranks, 1);
  /**
   * The two name gutters, and the size the names in them are drawn at.
   *
   * `max(fs * 3, …widest name) + fs` was uncapped, and the plot is what is left
   * after TWO of them — so at a 32pt font on an 80pt-wide chart the gutters
   * wanted 256 points of 80 and the plot came out NEGATIVE. Every rank marker
   * then landed to the right of the chart: 77pt past the edge, drawn onto
   * whatever sits beside it on the slide.
   *
   * Capped at a third of the width each, as the slope chart's gutters already
   * are, with the names shrunk to what the cap leaves and clipped past the
   * floor. Where the cap does not bite — every comfortable chart — the gutter is
   * the widest name plus `fs` and nothing moves.
   */
  const nameW = Math.min(cfg.width * 0.34, Math.max(fs * 3, maxOf(data.series.map((s) => textWidth(s.name, fs)))) + fs);
  const nameRoom = Math.max(1, nameW - fs * 0.5);
  let nameFs = fs;
  while (nameFs > MIN_LABEL_FS && data.series.some((s) => textWidth(s.name, nameFs) > nameRoom))
    nameFs = Math.max(MIN_LABEL_FS, nameFs - 0.5);
  const plot = fitPlot(cfg, {
    x: nameW,
    y: titleH + headerH,
    w: cfg.width - nameW * 2,
    h: cfg.height - titleH - headerH - fs * 1.6,
  });
  const xs = data.categories.map((_, c) => plot.x + (n === 1 ? 0 : (c / (n - 1)) * plot.w));
  const toY = (rank: number) =>
    plot.y + (maxRank === minRank ? plot.h / 2 : ((rank - minRank) / (maxRank - minRank)) * plot.h);

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Period headers along the top — where the band they sit in is ON the canvas.
  // `titleH + headerH` is a fixed number of points priced in the font, so at a
  // 32pt font on a 60pt-tall chart the header band alone ends 34pt below the
  // foot of the chart and every header was drawn there. Chrome that cannot be
  // paid for is not drawn; the ranks and their end labels are the chart.
  const headerFits = titleH + headerH <= cfg.height;
  if (headerFits)
    pushAll(
      nodes,
      periodHeaderNodes(cfg, style, xs, plot.w, titleH, headerH, {
        bold: true,
        color: style.text,
        name: (c) => `period-${c}`,
      }),
    );

  // Two lines that end on one rank have their names under each other, not on each other. Ranks a row apart stay where they are.
  const nameGap = Math.min(nameFs * 1.25, maxRank === minRank ? Infinity : plot.h / (maxRank - minRank));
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
      const br = markInFrame(cfg, xs[c], toY(v), 4);
      if (br > 0)
        nodes.push({
          kind: "ellipse",
          cx: xs[c],
          cy: toY(v),
          rx: br,
          ry: br,
          fill: color,
          stroke: style.background,
          strokeWidth: 1.5,
          name: `bump-marker-${si}-${c}`,
        });
    });
    // The name at both ends of the line.
    const ends = [
      { side: "l", y: leftYs[si], x: 0, align: "right" },
      { side: "r", y: rightYs[si], x: plot.x + plot.w + fs * 0.5, align: "left" },
    ] as const;
    for (const { side, y, x, align } of ends)
      if (y != null)
        nodes.push({
          kind: "text",
          x,
          // Clamped into the canvas: the label is centred on its line's rank, and
          // the top rank sits at the plot's own top edge, so `- fs * 0.75` put it
          // above the chart at a large font.
          y: Math.max(0, Math.min(y - fs * 0.75, cfg.height - fs * 1.5)),
          w: nameRoom,
          h: fs * 1.5,
          text: clipToWidth(s.name, nameFs, nameRoom),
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
      categoryX: xs,
      categoryWidth: data.categories.map(() => fs * 2),
      columnTop: data.categories.map(() => plot.y),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      columnHasData: firstSeriesHasData(data),
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}

/**
 * Horizontal "profile chart": line / area rotated 90° — categories run down
 * the left axis and values extend to the right (think-cell parity). Kept
 * separate from the vertical path so that stays byte-identical.
 */
function layoutLineHorizontal(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  // The chrome legends `cfg.data.series`, so it has to see the same list the
  // plot draws (`drawn`) — otherwise a band row that is (correctly) not drawn
  // still gets a legend chip.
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
  // Clamped like `scale.toY` is — see the note on the same map in column.ts. A
  // manual scale narrower than the data extrapolated off the slide here too.
  const toX = (v: number) =>
    frame.x + Math.max(0, Math.min(frame.w, ((v - scale.min) / (scale.max - scale.min || 1)) * frame.w));
  const slotH = frame.h / Math.max(1, n);
  const centers = data.categories.map((_, c) => frame.y + slotH * (c + 0.5));
  // Date categories space proportionally to time — the same rule the manual
  // states for line charts without qualifying it by orientation, and the same
  // arithmetic the vertical path runs along x. Sideways it was simply absent,
  // so "2024-01, 2024-02, 2024-12" sat in three equal rows and a reader saw a
  // steady march where the data has a ten-month gap.
  // …and only while the dates run forward, for the reason `dateSpacing` gives.
  const dateAt = area ? null : dateSpacing(data.categories);
  if (dateAt) {
    const inset = slotH / 2;
    for (let c = 0; c < n; c++) centers[c] = frame.y + inset + dateAt[c] * (frame.h - inset * 2);
  }
  const x0 = toX(0);

  // NO legend block here. `horizontalChrome` already draws one (`legendRow`,
  // shared with every other sideways chart) under the same condition, so this
  // path had TWO: the shipped showcase slide "Horizontal profile chart
  // (stacked area)" carried both, 2.5pt apart, and rendered every series name
  // as a smear. The shared one is also the better one — it wraps to a second
  // row via `legendWrapWalk`, matching what `computeFrameHorizontal` reserved,
  // and its chips carry the series' pattern/scenario paint rather than the bare
  // colour.
  const nodes: SceneNode[] = horizontalChrome(drawn, style, decor, frame, centers, scale, (v) => toX(v) - frame.x);
  const columnTop: number[] = data.categories.map(() => x0);

  // The confidence band and the plan-vs-actual ribbon. Sideways those rows were
  // never split off the series list at all, and `fillBetween` was a byte-identical
  // no-op — the band a reader is meant to see as the GAP between plan and actual
  // was not drawn.
  const along = { centers, pos: toX, sideways: true };
  pushAll(nodes, ribbonsOf(shape, style, decor, along, nodes.length));

  if (area) {
    const { bands, top } = areaBands(shape);
    data.series.forEach((s, si) => {
      checkNodeBudget(nodes.length, nodes);
      if (s.values.some((v) => v != null))
        pushAll(
          nodes,
          areaSlabNodes(
            { ...along, n, stepped: decor.stepped },
            bands[si],
            seriesColor(style, si, s.color),
            si,
            nodes.length,
          ),
        );
    });
    for (let c = 0; c < n; c++) columnTop[c] = toX(top[c]);
  } else {
    // The actuals/forecast divider, mirroring the vertical path: a HORIZONTAL
    // rule here, because the categories run down the side.
    const divider = forecastDivider({ sideways: true, frame, centers }, decor.forecastFrom, style, n);
    if (divider) nodes.push(divider);
    const pointMarks = new Map<string, number>();
    const lines: LineSeriesDraw = {
      cfg,
      style,
      decor,
      nodes,
      sideways: true,
      n,
      pointAt: (v, c) => (v == null ? null : { x: toX(v), y: centers[c] }),
      label: (s, si, c, v, pt) => {
        // `labelContent` is read here as it is upright: this emitter printed
        // `formatNumber(v)` whatever the pane's "Label content" said, so
        // rotating a chart silently discarded the setting.
        const text = pointLabelText(decor, v, printedSeriesName(s), data.categories[c], fmt);
        const name = `label-${si}-${c}`;
        pointMarks.set(name, pt.x);
        return {
          kind: "text",
          ...labelBesidePoint(pt.x, text, fs, 4, cfg.width, fs * 3),
          y: pt.y - fs * 0.75,
          h: fs * 1.5,
          text,
          fontSize: fs,
          color: style.text,
          valign: "middle",
          name,
        };
      },
      onPoint: (_si, c, pt) => {
        columnTop[c] = Math.max(columnTop[c], pt.x);
      },
    };
    data.series.forEach((s, si) => drawLineSeries(lines, s, si));
    separateSidewaysLabels(nodes, pointMarks, fs, frame.x, cfg.width);
  }

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => slotH * 0.6),
      columnTop,
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      columnHasData: firstSeriesHasData(data),
      baselineY: x0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      // Published for the same reason the column and waterfall layouts publish
      // it: `Error` and `Target` rows are extracted from the data whatever the
      // orientation, and with no map to draw them back they simply vanish.
      valueToX: toX,
    },
  };
}
