import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import {
  contrastInk,
  cutLabel,
  textWidth,
  type SceneNode,
  maxLineInk,
  inkLines,
  extraLinesHeight,
  lineCount,
  maxLineCount,
} from "../scene";
import { clipToWidth } from "../elements";
import {
  authoredDecimals,
  formatNumber,
  labelNumber,
  niceTicks,
  resolveAxisFormat,
  resolveFormat,
  segmentLabel,
  tickStepFloor,
} from "../format";
import { seriesColor } from "../style";
import { inkOnCanvas } from "../color";
import { legendRow, type LayoutResult, type LegendEntry } from "./column";
import {
  DATAMARK_LENGTH,
  MIN_LABEL_FS,
  MIN_PLOT_SIDE,
  bandFontSize,
  fitPlot,
  footnoteH,
  labelsClear,
  legendRowCount,
  titleHeight,
  titleNode,
  valueAxisTicks,
} from "./frame";
import { maxOf, pushAll, settle, settledSum } from "../agg";

/**
 * One size for the whole strip, fitted to the distance between its ticks. This kind skips the decoration stage, so
 * nothing else de-collides the labels. The strip is asked left to right (the left flank's ticks mirrored outward, then
 * the right's), so the two zeroes either side of the gutter are a pair like any other, with the 2pt of air the
 * sideways value axis asks for. Shrunk together to the floor, then dropped whole with the gridlines kept.
 */
function tickStrip(
  ticks: number[],
  format: (tk: number) => string,
  qOf: (tk: number) => number,
  leftEdge: number,
  rightEdge: number,
  start: number,
): { shown: number[]; labels: string[]; fs: number } {
  const labels = ticks.map(format);
  const strip = [...labels].reverse().concat(labels);
  const centres = [...ticks.map((tk) => leftEdge - qOf(tk)).reverse(), ...ticks.map((tk) => rightEdge + qOf(tk))];
  const clears = (f: number) =>
    labelsClear(
      centres,
      strip.map((l) => textWidth(l, f)),
      2,
    );
  let fs = start;
  while (fs > MIN_LABEL_FS && !clears(fs)) fs = Math.max(MIN_LABEL_FS, fs - 0.5);
  return { shown: clears(fs) ? ticks : [], labels, fs };
}

/** One series on a flank, with its position in the datasheet (colours and names follow it). */
type FlankSeries = { s: Series; si: number };

/** How many of a butterfly's `n` series are drawn: all of them stacked by `split`, else the classic two. */
export const butterflyDraws = (butterfly: ChartConfig["butterfly"], n: number): number =>
  butterfly?.split != null ? n : Math.min(n, 2);

/** The two flanks' series: classic series 0 / series 1, or `butterfly.split` stacks. */
function flanksOf(cfg: ChartConfig): { left: FlankSeries[]; right: FlankSeries[]; stacked: boolean } {
  // Flanks: with butterfly.split, the first `split` series stack on the left
  // and the rest on the right; otherwise the classic series 0 / series 1.
  const { series } = cfg.data;
  const withIdx = series.slice(0, butterflyDraws(cfg.butterfly, series.length)).map((s, si) => ({ s, si }));
  const split = cfg.butterfly?.split ?? 1;
  const left = withIdx.slice(0, split);
  const right = withIdx.slice(split);
  return { left, right, stacked: left.length > 1 || right.length > 1 };
}

const stackSum = (series: FlankSeries[], c: number) => series.reduce((a, { s }) => a + Math.abs(s.values[c] ?? 0), 0);
const signedSum = (series: FlankSeries[], c: number) => settledSum(series.map(({ s }) => s.values[c] ?? 0));

/** The reserved strips of a butterfly, and the plot they leave. */
interface ButterflyFrame {
  titleH: number;
  /** Width of the value strip on each flank. */
  valueW: number;
  /** Width of the category gutter down the middle. */
  gutterW: number;
  /** Height of the header band (series names or the stacked legend). */
  headerH: number;
  /** Height of the bottom tick strip; 0 when the frame cannot pay for it. */
  axisH: number;
  /** How far a datamark's dash reaches into that strip: 0 on a plain axis. */
  dash: number;
  /** The stacked legend is drawn (the frame can pay for all of its rows). */
  legendFits: boolean;
  legendEntries: LegendEntry[];
  plot: { x: number; y: number; w: number; h: number };
  /** Width of each half's bars at full scale. */
  halfW: number;
  /** Right edge of the left half, and left edge of the right half. */
  leftEdge: number;
  rightEdge: number;
}

/** Everything the frame reserves around the bars, and the plot that is left. */
function butterflyFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  left: FlankSeries[],
  right: FlankSeries[],
  stacked: boolean,
  /** What the numbers past the bars' ends need, where the rows are too thin to hold them inside (`outsideRoom`). */
  outsideW: number,
): ButterflyFrame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  // Room for outside value labels on each flank. Scaled down below, with the
  // category gutter, when the two together would leave the BARS nothing.
  const valueW0 = Math.max(fs * 3.4, outsideW);
  const gutterW0 = Math.min(cfg.width * 0.3, Math.max(0, maxOf(cfg.data.categories.map((c) => textWidth(c, fs)))) + 12);
  // The chrome (a value strip on each flank and the category gutter) is priced in font sizes and label widths, so on a
  // small frame it takes the chart. The bars are what a butterfly is read by, so the chrome is scaled to fit inside
  // HALF the width; where it already fits, the scale is 1.
  const chromeBudget = cfg.width * 0.5;
  const chrome = valueW0 * 2 + gutterW0;
  const chromeScale = chrome > chromeBudget ? chromeBudget / chrome : 1;
  const valueW = valueW0 * chromeScale;
  const gutterW = gutterW0 * chromeScale;
  // Stacked flanks legend the whole series set across the top; it wraps (shared
  // walk), so the header band has to be as tall as the rows it will occupy.
  const legendEntries: LegendEntry[] = stacked
    ? [...left, ...right].map(({ s, si }) => ({
        label: s.name,
        color: seriesColor(style, si, s.color),
        name: `legend-${si}`,
      }))
    : [];
  // Counted from `valueW` and drawn from `plot.x` below: the same place to within the last bit of a float. Deliberately
  // not unified into one variable, which would move every stacked-flank legend by that last digit.
  const legendRows = legendRowCount(
    legendEntries.map((e) => e.label),
    fs,
    valueW,
    cfg.width - 4,
  );
  const footH = footnoteH(cfg, style, decor);
  /**
   * The stacked legend is drawn only if the frame can pay for ALL of its rows. A narrow chart wraps the names onto
   * several rows of `fs * 1.6`, and `fitPlot` floors the plot at `MIN_PLOT_SIDE` and grows it back UP from the bottom
   * edge, so the plot would rise through a legend whose rows keep walking down. Chrome that cannot be paid for is not
   * drawn. The test is the value axis's below (the plot it leaves must reach `MIN_PLOT_SIDE`), with the footnote
   * subtracted as the plot itself subtracts it.
   */
  const legendFits =
    stacked && decor.seriesLabels && cfg.height - titleH - fs * 1.6 * legendRows - 6 - footH >= MIN_PLOT_SIDE;
  // The classic two-series butterfly reserves one row for its two headers; a
  // stacked one reserves the rows it will draw, or none when it draws no legend.
  // A header of two lines has a band of two.
  const headers = fs * 1.6 + extraLinesHeight(maxLineCount(cfg.data.series.slice(0, 2).map((s) => s.name)), fs);
  const headerH = stacked ? (legendFits ? fs * 1.6 * Math.max(1, legendRows) : 0) : decor.seriesLabels ? headers : 0;
  /**
   * A value axis reserves a strip at the bottom for tick labels on both flanks, only when the frame can pay for it:
   * `fitPlot` grows a floored plot back UP from the bottom edge, so on a frame too short for its chrome the ticks
   * would be drawn BELOW the chart. Dropped rather than squeezed. The draw reads THIS value, not `decor.valueAxis`, so
   * the strip reserved and the strip drawn cannot come apart.
   */
  const dash = valueAxisTicks(decor).marks ? DATAMARK_LENGTH : 0;
  const strip = dash + fs * 1.5;
  const axisH = decor.valueAxis && cfg.height - titleH - headerH - 6 - strip >= MIN_PLOT_SIDE ? strip : 0;
  const plot = fitPlot(cfg, {
    x: valueW,
    y: titleH + headerH + 2,
    w: Math.max(0, cfg.width - valueW * 2),
    // Floored at 0, so a chart too short for its chrome does not give every bar rect a NEGATIVE height (SVG drops it,
    // PowerPoint clamps it to a sliver). The footnote is chrome too: `footnoteNode` is added centrally and reserves
    // nothing, so it is subtracted here.
    h: Math.max(0, cfg.height - titleH - headerH - 6 - axisH - footH),
  });
  // Floor at 0: a very narrow frame can drive plot.w below the gutter, which
  // would give the header texts and bar rects negative widths.
  const halfW = Math.max(0, (plot.w - gutterW) / 2);
  const leftEdge = plot.x + halfW; // right edge of the left half
  const rightEdge = leftEdge + gutterW; // left edge of the right half
  return { titleH, valueW, gutterW, headerH, axisH, dash, legendFits, legendEntries, plot, halfW, leftEdge, rightEdge };
}

/** The series name above each half (classic two-series butterfly). */
function headerNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: ButterflyFrame,
  left: FlankSeries,
  right: FlankSeries,
): SceneNode[] {
  const fs = style.fontSize;
  const { titleH, headerH, plot, leftEdge, rightEdge } = frame;
  const nodes: SceneNode[] = [];
  (
    [
      [left, plot.x, leftEdge],
      [right, rightEdge, plot.x + plot.w],
    ] as const
  ).forEach(([entry, x0, x1], i) => {
    // Fitted to the HALF it names: shrunk to the room, floored at 5 like the category gutter, and dropped below that
    // rather than drawn across the other series' header. Also fitted to the band the frame actually leaves (the band is
    // `fs * 1.6` whatever the frame is), and dropped when that cannot carry a readable name.
    const half = Math.max(0, x1 - x0);
    const name = entry?.s.name ?? "";
    // The footnote is subtracted as the plot subtracts it: it is drawn at the foot whether or not room was reserved.
    const band = Math.max(0, Math.min(headerH, cfg.height - titleH - footnoteH(cfg, style, decor)));
    let hf = bandFontSize(fs, band, 1.6 + extraLinesHeight(lineCount(name), 1));
    if (!hf) return;
    while (hf > MIN_LABEL_FS && textWidth(name, hf, true) > half - 2) hf = Math.max(MIN_LABEL_FS, hf - 0.5);
    if (textWidth(name, hf, true) > half - 2) return;
    nodes.push({
      kind: "text",
      x: x0,
      y: titleH,
      w: half,
      h: band,
      text: name,
      fontSize: hf,
      bold: true,
      color: inkOnCanvas(seriesColor(style, entry?.si ?? i, entry?.s.color), style.background, style.text),
      align: "center",
      valign: "middle",
      name: `header-${i}`,
    });
  });
  return nodes;
}

/** Value gridlines mirrored on both flanks, drawn behind the bars. */
function gridlineNodes(
  style: ChartStyle,
  frame: ButterflyFrame,
  ticks: number[],
  qOf: (v: number) => number,
): SceneNode[] {
  const { plot, leftEdge, rightEdge } = frame;
  const nodes: SceneNode[] = [];
  for (const tk of ticks) {
    if (tk <= 0) continue;
    const q = qOf(tk);
    for (const x of [leftEdge - q, rightEdge + q]) {
      nodes.push({
        kind: "line",
        x1: x,
        y1: plot.y,
        x2: x,
        y2: plot.y + plot.h,
        stroke: style.gridline,
        strokeWidth: 1,
        name: `gridline-${tk}`,
      });
    }
  }
  return nodes;
}

/**
 * The size of the category names: one for every row, bounded by BOTH the gutter they are centred in (the width, which
 * may have been scaled down above, so a wider name would overhang both flanks) and the row they name (`rowFs`, the
 * height). Shrunk together so every row reads at one size, then clipped; where the names already fit, this is `fs`.
 */
function categoryFontSize(categories: string[], fs: number, gutterW: number, rowFs: number): number {
  let f = fs;
  while (f > MIN_LABEL_FS && categories.some((c) => textWidth(c, f) > gutterW)) f = Math.max(MIN_LABEL_FS, f - 0.5);
  return rowFs > 0 ? Math.min(f, rowFs) : 0;
}

/** What `flankBars` needs to know about the row it draws in. */
interface RowGeometry {
  c: number;
  cy: number;
  barH: number;
  rowFs: number;
}

/** The label of a series' bar at category `c`, and the number it ends with after a name (`TextNode.number`). */
type BarLabel = (s: Series, c: number, v: number) => { text: string; number?: string };

/** The height of a row's bar, as a share of the row's own. */
const BAR_SHARE = 2 / 3;

/**
 * The room past the longest bar for the number of a row too thin to hold it inside: the widest number, at the size the row prints it.
 * 0 where the rows hold their numbers. A name before the number may be cut, so it is not counted.
 */
function outsideRoom(rowH: number, fs: number, decor: Decorations, flanks: FlankSeries[], labelOf: BarLabel): number {
  const rowFs = bandFontSize(fs, rowH, 1.5);
  if (!decor.segmentLabels || !rowFs || rowH * BAR_SHARE >= fs * 1.25) return 0;
  const inks = flanks.flatMap(({ s }) =>
    s.values.map((v, c) => {
      if (v == null) return 0;
      const { text, number = text } = labelOf(s, c, v);
      return textWidth(number, rowFs);
    }),
  );
  return Math.max(0, maxOf(inks)) + 3;
}

/** One flank's bars for one row, stacked outward from `edge`, with their value labels. */
function flankBars(
  style: ChartStyle,
  decor: Decorations,
  labelOf: BarLabel,
  qOf: (v: number) => number,
  row: RowGeometry,
  series: FlankSeries[],
  dir: -1 | 1,
  edge: number,
  /** The edge of the canvas on this side, which a label past its bar may reach. */
  end: number,
): SceneNode[] {
  const fs = style.fontSize;
  const { c, cy, barH, rowFs } = row;
  const nodes: SceneNode[] = [];
  let offset = 0;
  for (const { s, si } of series) {
    const v = s.values[c];
    if (v == null) continue;
    const len = qOf(v);
    const x = dir < 0 ? edge - offset - len : edge + offset;
    const fill = seriesColor(style, si, s.colors?.[c] ?? s.color);
    nodes.push({ kind: "rect", x, y: cy - barH / 2, w: len, h: barH, fill, name: `seg-${si}-${c}` });
    if (decor.segmentLabels) {
      const { text: label, number } = labelOf(s, c, v);
      const single = series.length === 1;
      const inside = len >= textWidth(label, fs) + 4 && barH >= fs * (0.25 + inkLines(label));
      // Stacked segments only label when the value fits inside; single
      // flanks fall back to an outside label (classic behaviour).
      const tip = dir < 0 ? x - 2 : x + len + 2;
      const room = Math.max(1, Math.abs(end - tip));
      // Where the frame could not pay for the whole number it is printed smaller, not cut.
      // A label of two lines has that many lines of its row.
      let size = Math.min(rowFs, bandFontSize(fs, barH / BAR_SHARE, 0.5 + inkLines(label)));
      while (!inside && size > MIN_LABEL_FS && textWidth(number ?? label, size) > room)
        size = Math.max(MIN_LABEL_FS, size - 0.5);
      if (label && (inside || single) && rowFs > 0) {
        nodes.push({
          kind: "text",
          x: inside ? x : dir < 0 ? tip - room : tip,
          y: cy - size * 0.75,
          w: inside ? len : room,
          h: size * 1.5,
          text: inside ? label : cutLabel(label, number, size, false, room),
          number,
          fontSize: size,
          color: inside ? contrastInk(fill, style.background) : style.text,
          align: inside ? "center" : dir < 0 ? "right" : "left",
          valign: "middle",
          name: `label-${si}-${c}`,
        });
      }
    }
    offset += len;
  }
  return nodes;
}

/**
 * Value tick labels, and the dashes of a datamark axis over them, on both flanks, in the reserved bottom strip. Gated by the
 * caller on the reservation, not on the flag, so a frame that could not pay for
 * the strip does not get the labels that live in it.
 */
function valueTickNodes(
  style: ChartStyle,
  frame: ButterflyFrame,
  ticks: number[],
  fmt: ReturnType<typeof resolveFormat>,
  qOf: (v: number) => number,
): SceneNode[] {
  const { plot, leftEdge, rightEdge, valueW, axisH, dash } = frame;
  const nodes: SceneNode[] = [];
  const foot = plot.y + plot.h;
  // 0 sits at the inner edges (the gutter sides); other ticks mirror outward.
  const placesOf = (tk: number) => (tk === 0 ? [leftEdge, rightEdge] : [leftEdge - qOf(tk), rightEdge + qOf(tk)]);
  if (dash)
    for (const tk of ticks)
      for (const x of placesOf(tk))
        nodes.push({
          kind: "line",
          x1: x,
          y1: foot,
          x2: x,
          y2: foot + dash,
          stroke: style.axis,
          strokeWidth: 1,
          name: "datamark",
        });
  const strip = tickStrip(ticks, (tk) => formatNumber(tk, fmt), qOf, leftEdge, rightEdge, style.fontSize * 0.85);
  for (const [ti, tk] of strip.shown.entries()) {
    placesOf(tk).forEach((x, side) => {
      nodes.push({
        kind: "text",
        x: x - valueW / 2,
        y: foot + dash + 1,
        w: valueW,
        h: axisH - dash,
        text: strip.labels[ti],
        fontSize: strip.fs,
        color: style.mutedText,
        align: "center",
        valign: "middle",
        name: `tick-${tk}-${side === 0 ? "l" : "r"}`,
      });
    });
  }
  return nodes;
}

/**
 * Butterfly (tornado) chart: two bar charts back-to-back sharing one scale, the left rotated 180°. Uses the first two
 * series (or `butterfly.split` stacks); category labels sit in the centre gutter.
 */
export function layoutButterfly(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const { left, right, stacked } = flanksOf(cfg);
  // Of the rows it draws: a third one (Men, Women, Total) prints nothing here, and its size is not to round the labels of the others.
  const all = [...left, ...right].flatMap(({ s }) => s.values.filter((v): v is number => v != null)).map(Math.abs);
  const sums = data.categories.flatMap((_, c) => [stackSum(left, c), stackSum(right, c)]);
  // Floored at 0, not 1: `niceTicks(0, 0)` already guards an all-zero chart, and a floor of 1 would force every chart
  // with data below 1 onto a 0..1 axis.
  const ticks = niceTicks(0, Math.max(0, maxOf(sums)), 4, tickStepFloor(cfg.numberFormat));
  const max = ticks[ticks.length - 1];
  const fmt = resolveFormat(all, cfg.numberFormat);
  const parts = decor.labelContent ?? ["value"];
  const rowTotals = data.categories.map((_, c) => stackSum(left, c) + stackSum(right, c));
  const labelOf: BarLabel = (s, c, value) => {
    const rowTotal = rowTotals[c];
    const cell = {
      value,
      fraction: rowTotal > 0 ? value / rowTotal : null,
      series: s.name,
      category: data.categories[c],
      fmt,
      percentDecimals: authoredDecimals(cfg.numberFormat),
    };
    return { text: segmentLabel(parts, cell), number: labelNumber(parts, cell) || undefined };
  };
  const frameFor = (outsideW: number) => butterflyFrame(cfg, style, decor, left, right, stacked, outsideW);
  // The rows are as tall whatever stands beside them, so the first frame tells what the second has to keep free. A stack's numbers
  // are inside it or nowhere, and a lone series facing a stack still prints past its bars.
  const first = frameFor(0);
  const lone = [left, right].flatMap((side) => (side.length === 1 ? side : []));
  const outsideW = outsideRoom(first.plot.h / Math.max(1, n), fs, decor, lone, labelOf);
  const frame = outsideW > fs * 3.4 ? frameFor(outsideW) : first;
  const { titleH, gutterW, axisH, legendFits, legendEntries, plot, halfW, leftEdge, rightEdge } = frame;
  const qOf = (v: number) => (Math.abs(v) / max) * halfW;

  const slotH = plot.h / Math.max(1, n);
  // A value label is centred on its row in a box `fs * 1.5` tall, so the font is bound by the row it labels, or the
  // labels overlap each other and the last leaves the plot. Where the font fits its row this is `fs`.
  const rowFs = bandFontSize(fs, slotH, 1.5);
  const barH = slotH * BAR_SHARE;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  if (!stacked) {
    if (decor.seriesLabels) pushAll(nodes, headerNodes(cfg, style, decor, frame, left[0], right[0]));
  } else if (legendFits) {
    // Stacked flanks: one legend of all series across the top via the shared wrapping row, gated by the predicate that
    // reserved its rows (`legendFits`).
    pushAll(nodes, legendRow(cfg, style, plot.x, titleH, { maxX: cfg.width - 4, entries: legendEntries }));
  }
  if (decor.gridlines) pushAll(nodes, gridlineNodes(style, frame, ticks, qOf));

  // A name with line breaks takes that many lines of its row, or it runs into the next row's name.
  const nameRoom = bandFontSize(fs, slotH, 0.5 + maxLineInk(data.categories));
  const nameFs = categoryFontSize(data.categories, fs, gutterW, nameRoom);
  const columnTop: number[] = [];
  for (let c = 0; c < n; c++) {
    const cy = plot.y + slotH * (c + 0.5);
    columnTop.push(cy - barH / 2);
    // Category label in the center gutter. Dropped when the row cannot carry a
    // legible one, rather than drawn at a size OOXML will not accept.
    if (nameFs > 0 && decor.categoryAxis)
      nodes.push({
        kind: "text",
        x: leftEdge,
        y: cy - nameFs * 0.75,
        w: gutterW,
        h: nameFs * 1.5,
        text: clipToWidth(data.categories[c], nameFs, gutterW),
        fontSize: nameFs,
        color: style.text,
        align: "center",
        valign: "middle",
        name: `category-${c}`,
      });
    const row = {
      c,
      cy,
      barH,
      rowFs,
    };
    pushAll(nodes, flankBars(style, decor, labelOf, qOf, row, left, -1, leftEdge, 0));
    pushAll(nodes, flankBars(style, decor, labelOf, qOf, row, right, 1, rightEdge, cfg.width));
  }

  // Center axis lines flanking the gutter.
  for (const x of [leftEdge, rightEdge]) {
    nodes.push({
      kind: "line",
      x1: x,
      y1: plot.y,
      x2: x,
      y2: plot.y + plot.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "baseline",
    });
  }

  if (axisH > 0) {
    const shown = valueAxisTicks(decor, { min: 0, max, ticks }).ticks;
    pushAll(nodes, valueTickNodes(style, frame, shown, resolveAxisFormat(shown, cfg.numberFormat), qOf));
  }

  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => plot.y + slotH * (c + 0.5)),
      categoryWidth: data.categories.map(() => barH),
      columnTop,
      columnValue: data.categories.map((_, c) => settle(signedSum(right, c) - signedSum(left, c), signedSum(left, c))),
      baselineY: leftEdge,
      plot,
    },
  };
}
