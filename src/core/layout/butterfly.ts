import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { authoredDecimals, formatNumber, niceTicks, resolveFormat, segmentLabel, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { inkOnCanvas } from "../color";
import { legendRow, type LayoutResult, type LegendEntry } from "./column";
import {
  MIN_LABEL_FS,
  MIN_PLOT_SIDE,
  bandFontSize,
  fitPlot,
  footnoteH,
  labelsClear,
  legendRowCount,
  titleHeight,
  titleNode,
} from "./frame";
import { maxOf, pushAll } from "../agg";

/**
 * One size for the whole strip, fitted to the distance between its ticks.
 *
 * Each label is centred on its tick and nothing measured it against the next
 * one, and this kind skips the decoration stage, so nothing de-collided them
 * either: the sample's numbers x1e6 at 480x300 put "200,000,000" and
 * "400,000,000" (50.5pt of ink) 46.6pt apart, and x1000 on a 320x200 chart ran
 * "200,000" into "400,000", on both flanks. Asked of the whole strip left to
 * right — the left flank's ticks mirrored outward, then the right's — so the
 * two zeroes either side of the gutter are a pair like any other, with the
 * 2pt of air the sideways value axis asks for. Shrunk together to the floor,
 * then dropped whole with the gridlines kept, as that axis does. At any size
 * where the labels already clear, this is `fs * 0.85` and nothing moves.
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

/** The two flanks' series: classic series 0 / series 1, or `butterfly.split` stacks. */
function flanksOf(cfg: ChartConfig): { left: FlankSeries[]; right: FlankSeries[]; stacked: boolean } {
  // Flanks: with butterfly.split, the first `split` series stack on the left
  // and the rest on the right; otherwise the classic series 0 / series 1.
  const withIdx = cfg.data.series.map((s, si) => ({ s, si }));
  const split = cfg.butterfly?.split;
  const left = split != null ? withIdx.slice(0, split) : withIdx.slice(0, 1);
  const right = split != null ? withIdx.slice(split) : withIdx.slice(1, 2);
  return { left, right, stacked: left.length > 1 || right.length > 1 };
}

const stackSum = (series: FlankSeries[], c: number) => series.reduce((a, { s }) => a + Math.abs(s.values[c] ?? 0), 0);
const signedSum = (series: FlankSeries[], c: number) => series.reduce((a, { s }) => a + (s.values[c] ?? 0), 0);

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
): ButterflyFrame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  // Room for outside value labels on each flank. Scaled down below, with the
  // category gutter, when the two together would leave the BARS nothing.
  const valueW0 = fs * 3.4;
  const gutterW0 = Math.min(cfg.width * 0.3, Math.max(0, maxOf(cfg.data.categories.map((c) => textWidth(c, fs)))) + 12);
  // The chrome — a value strip on each flank and the category gutter down the
  // middle — is priced in font sizes and label widths, so on a small frame it
  // takes the chart: 84 of 120 points at a thumbnail, leaving both sets of bars
  // 36 between them and the longest one 18pt. The bars are what a butterfly is
  // read by, so the chrome is scaled to fit inside HALF the width, the same way
  // the gantt scales its three text gutters into a budget. At any size where it
  // already fits, the scale is 1 and nothing moves.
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
  // Counted from `valueW` and drawn from `plot.x` below: the same place, to within
  // the last bit of a float, because `fitPlot` only moves a plot it has to floor
  // and the chrome budget above keeps the plot at least half the chart wide. Not
  // unified into one variable on purpose — `plot.x` is `valueW + plot.w - plot.w`
  // and differs from it in the last digit on 3,375 of 4,305 widths and fonts
  // tried, which would move every stacked-flank legend by that much in the deck.
  const legendRows = legendRowCount(
    legendEntries.map((e) => e.label),
    fs,
    valueW,
    cfg.width - 4,
  );
  const footH = footnoteH(cfg, style, decor);
  /**
   * The stacked legend is drawn only if the frame can pay for ALL of its rows.
   *
   * Reserving them was never the gap — the rows counted and the rows drawn agree,
   * to the row, in every cell the sweep flagged. What nothing asked is whether the
   * reservation fits the frame. The band is priced in rows of `fs * 1.6`, so a
   * narrow chart wraps three names onto three rows (48pt at the default font, 86
   * at 18) and the title above it takes another 22 to 35: on an 80x60 chart that
   * is 70pt of chrome for 60pt of chart, and the third row is drawn 8pt below the
   * foot of it (57.6 at 18pt, 27.6 on a 120x90) — six of the 32 cells of the
   * `butterfly.split` sweep, none of them at 480x300 or 960x540.
   *
   * A fit and a clamp, and the clamp wins: `fitPlot` floors the plot at
   * `MIN_PLOT_SIDE` and grows it back UP from the bottom edge, so the plot rises
   * through the legend that was reserved above it while the legend's rows keep
   * walking down. Chrome that cannot be paid for is not drawn — the answer the
   * tile map's glyph key, the scatter's group legend and the radar's key give. The
   * test is the one the value axis below already makes (the plot it leaves must
   * reach `MIN_PLOT_SIDE`), taken with the footnote subtracted as the plot itself
   * subtracts it, so a legend that is kept is a legend whose every row is on the
   * chart. A chart whose legend leaves a plot keeps it: over a grid of 11,020
   * widths, heights, fonts and series counts, the cells whose legend or bars moved
   * are exactly the ones that lost their legend.
   */
  const legendFits =
    stacked && decor.seriesLabels && cfg.height - titleH - fs * 1.6 * legendRows - 6 - footH >= MIN_PLOT_SIDE;
  // The classic two-series butterfly reserves one row for its two headers; a
  // stacked one reserves the rows it will draw, or none when it draws no legend.
  const headerH = stacked ? (legendFits ? fs * 1.6 * Math.max(1, legendRows) : 0) : decor.seriesLabels ? fs * 1.6 : 0;
  /**
   * A value axis reserves a strip at the bottom for tick labels on both flanks —
   * and only when the frame can pay for it.
   *
   * `fitPlot` floors the plot's height and grows it back UP from the bottom edge
   * it was given, so on a frame too short for its own chrome `plot.y + plot.h`
   * runs past where this strip was meant to start, and the ticks were drawn
   * BELOW the chart: y 68-83 on a 60pt-tall frame at an 18pt font, y 103-131 on
   * a 90pt one at 32pt. Off the chart is off the slide's chart and onto whatever
   * sits under it, since neither PowerPoint renderer clips.
   *
   * Dropped rather than squeezed, which is the answer every other reservation in
   * this engine gives when it cannot be met. The draw below reads THIS value
   * rather than `decor.valueAxis`, so the strip that is reserved and the strip
   * that is drawn cannot come apart.
   */
  const axisH = decor.valueAxis && cfg.height - titleH - headerH - 6 - fs * 1.5 >= MIN_PLOT_SIDE ? fs * 1.5 : 0;
  const plot = fitPlot(cfg, {
    x: valueW,
    y: titleH + headerH + 2,
    w: Math.max(0, cfg.width - valueW * 2),
    // Floor at 0 for the same reason halfW is floored below: a chart too short
    // for its title/header/axis chrome would otherwise give every bar rect a
    // NEGATIVE height, which SVG drops and PowerPoint clamps to a sliver.
    //
    // AND THE FOOTNOTE IS CHROME TOO, which this was the one cartesian kind not
    // to say. `footnoteNode` is added centrally, so a butterfly with a footnote
    // drew one and reserved nothing for it: the bottom rows' names and values
    // were laid over the source line. 22 pairs in the variant sweep, all of them
    // this kind. Every sibling that builds its own plot — the funnel, the
    // waffle, the treemap, the gantt — already subtracts it here.
    h: Math.max(0, cfg.height - titleH - headerH - 6 - axisH - footH),
  });
  // Floor at 0: a very narrow frame can drive plot.w below the gutter, which
  // would give the header texts and bar rects negative widths.
  const halfW = Math.max(0, (plot.w - gutterW) / 2);
  const leftEdge = plot.x + halfW; // right edge of the left half
  const rightEdge = leftEdge + gutterW; // left edge of the right half
  return { titleH, valueW, gutterW, headerH, axisH, legendFits, legendEntries, plot, halfW, leftEdge, rightEdge };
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
    // Fitted to the HALF it names. The box is `x1 - x0` and the name was drawn
    // at the chart font whatever that came to — so on a 60pt-wide butterfly
    // each half is about twenty points and the two series names met in the
    // middle. Shrunk to the room, floored at 5 the way this file's category
    // gutter already is, and dropped below that rather than drawn across the
    // other series' header.
    //
    // The HALF was only one axis of it. The band is `fs * 1.6` whatever the
    // frame is, so a title and a header together outgrew a 60pt-tall chart at
    // 24pt and the two names were drawn 41pt below its foot — centred in a box
    // that starts inside the chart and ends outside it. Fitted to the band the
    // frame actually leaves as well, and dropped when that band cannot carry a
    // readable name: the same shrink-then-drop the heatmap's column headers
    // and the tilemap's legend take.
    const half = Math.max(0, x1 - x0);
    const name = entry?.s.name ?? "";
    // AND THE FOOTNOTE, for the same reason the plot subtracts it: this band is
    // what is left of the chart above the bars, and a footnote is drawn at the
    // foot whether or not anything reserved room for it. On an 80x60 butterfly
    // at 18pt the two names and the source line were laid over each other.
    const band = Math.max(0, Math.min(headerH, cfg.height - titleH - footnoteH(cfg, style, decor)));
    let hf = bandFontSize(fs, band, 1.6);
    if (!hf) return;
    while (hf > MIN_LABEL_FS && textWidth(name, hf) > half - 2) hf = Math.max(MIN_LABEL_FS, hf - 0.5);
    if (textWidth(name, hf) > half - 2) return;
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
 * The size of the category names: one for every row, fitted to the gutter AND to
 * the row they name.
 *
 * The gutter holds the category names, and it may have been scaled down above to
 * keep the bars a chart — so the names have to come with it or they spill onto
 * the bars they are naming (they are CENTRED in the gutter, so a name wider than
 * it overhangs both flanks). Shrunk together so every row reads at one size,
 * then clipped; at any size where the names already fit, this is `fs` and
 * nothing moves.
 *
 * A category name is bounded by BOTH the gutter it is centred in and the row it
 * names: the gutter is the width, `rowFs` the height. Fitting only the width left
 * the names overlapping each other vertically at a big font, which is the same
 * defect as the value labels beside them and wants the same bound.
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
  /** The category name, and the sum of the row's bars over both flanks (what `percent` is a share of). */
  category: string;
  rowTotal: number;
  percentDecimals: number | undefined;
}

/** One flank's bars for one row, stacked outward from `edge`, with their value labels. */
function flankBars(
  style: ChartStyle,
  decor: Decorations,
  fmt: ReturnType<typeof resolveFormat>,
  qOf: (v: number) => number,
  row: RowGeometry,
  series: FlankSeries[],
  dir: -1 | 1,
  edge: number,
): SceneNode[] {
  const fs = style.fontSize;
  const { c, cy, barH, rowFs } = row;
  const authoredContent = decor.labelContent !== undefined;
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
      const label = segmentLabel(decor.labelContent ?? ["value"], {
        value: v,
        fraction: row.rowTotal > 0 ? Math.abs(v) / row.rowTotal : null,
        series: s.name,
        category: row.category,
        fmt,
        percentDecimals: row.percentDecimals,
      });
      const single = series.length === 1;
      const inside = len >= textWidth(label, fs) + 4 && barH >= fs * 1.25;
      // Stacked segments only label when the value fits inside; single
      // flanks fall back to an outside label (classic behaviour).
      if (label && (inside || single) && rowFs > 0) {
        nodes.push({
          kind: "text",
          x: inside ? x : dir < 0 ? x - fs * 3.4 - 2 : x + len + 2,
          y: cy - rowFs * 0.75,
          w: inside ? len : fs * 3.4,
          h: rowFs * 1.5,
          text: authoredContent && !inside ? clipToWidth(label, rowFs, fs * 3.4) : label,
          fontSize: rowFs,
          color: inside ? contrastInk(fill) : style.text,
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
 * Value tick labels on both flanks, in the reserved bottom strip. Gated by the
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
  const { plot, leftEdge, rightEdge, valueW, axisH } = frame;
  const nodes: SceneNode[] = [];
  const ty = plot.y + plot.h + 1;
  const strip = tickStrip(ticks, (tk) => formatNumber(tk, fmt), qOf, leftEdge, rightEdge, style.fontSize * 0.85);
  for (const [ti, tk] of strip.shown.entries()) {
    const q = qOf(tk);
    // 0 sits at the inner edges (the gutter sides); other ticks mirror outward.
    const xs = tk === 0 ? [leftEdge, rightEdge] : [leftEdge - q, rightEdge + q];
    xs.forEach((x, side) => {
      nodes.push({
        kind: "text",
        x: x - valueW / 2,
        y: ty,
        w: valueW,
        h: axisH,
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
 * Butterfly (tornado) chart: think-cell models this as two bar charts placed
 * back-to-back, one rotated 180°, sharing the same scale. Uses the first two
 * series; category labels sit in the center gutter.
 */
export function layoutButterfly(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const { left, right, stacked } = flanksOf(cfg);
  const frame = butterflyFrame(cfg, style, decor, left, right, stacked);
  const { titleH, gutterW, axisH, legendFits, legendEntries, plot, halfW, leftEdge, rightEdge } = frame;

  const all = data.series.flatMap((s) => s.values.filter((v): v is number => v != null)).map((v) => Math.abs(v));
  const sums = data.categories.flatMap((_, c) => [stackSum(left, c), stackSum(right, c)]);
  // Floored at 0, not 1. `niceTicks(0, 0)` already answers [0, 1], so an all-zero
  // chart has its guard; a floor of 1 on top forced every chart whose data is
  // BELOW 1 onto a 0..1 axis. Shares and rates typed as 0.08 drew their longest
  // bar at 22pt where the same numbers as 8 drew 149 — the unit set the picture.
  const ticks = niceTicks(0, Math.max(0, maxOf(sums)), 4, tickStepFloor(cfg.numberFormat));
  const max = ticks[ticks.length - 1];
  const fmt = resolveFormat(all, cfg.numberFormat);
  const qOf = (v: number) => (Math.abs(v) / max) * halfW;

  const slotH = plot.h / Math.max(1, n);
  // A value label is centred on its row in a box `fs * 1.5` tall, so once the
  // font outgrows the row pitch the labels overlap each OTHER and the last one
  // leaves the plot — 10.7pt past a 200x150 frame at a 32pt font, and colliding
  // at any frame size once the font is big enough for the row count. Bound by
  // the row it labels, which is the same thing that stops both. Last resort: at
  // any font that already fits its row this is `fs` and nothing moves.
  const rowFs = bandFontSize(fs, slotH, 1.5);
  const barH = slotH * (2 / 3);

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  if (!stacked) {
    if (decor.seriesLabels) pushAll(nodes, headerNodes(cfg, style, decor, frame, left[0], right[0]));
  } else if (legendFits) {
    // Stacked flanks: one legend of all series across the top, via the shared
    // wrapping row — the forked single-row walk marched chips off the canvas.
    // Gated by the predicate that reserved its rows (see `legendFits`).
    pushAll(nodes, legendRow(cfg, style, plot.x, titleH, { maxX: cfg.width - 4, entries: legendEntries }));
  }
  if (decor.gridlines) pushAll(nodes, gridlineNodes(style, frame, ticks, qOf));

  const nameFs = categoryFontSize(data.categories, fs, gutterW, rowFs);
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
      category: data.categories[c],
      rowTotal: stackSum(left, c) + stackSum(right, c),
      percentDecimals: authoredDecimals(cfg.numberFormat),
    };
    pushAll(nodes, flankBars(style, decor, fmt, qOf, row, left, -1, leftEdge));
    pushAll(nodes, flankBars(style, decor, fmt, qOf, row, right, 1, rightEdge));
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

  if (axisH > 0) pushAll(nodes, valueTickNodes(style, frame, ticks, fmt, qOf));

  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => plot.y + slotH * (c + 0.5)),
      categoryWidth: data.categories.map(() => barH),
      columnTop,
      columnValue: data.categories.map((_, c) => signedSum(right, c) - signedSum(left, c)),
      baselineY: leftEdge,
      plot,
    },
  };
}
