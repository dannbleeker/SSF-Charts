import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, isoWeekday, parseDateToken, resolveFormat } from "../format";
import { divergingScale, lerpColor, noDataFill, sequentialScale, zoneFill } from "../color";
import { maxOf, minOf, pushAll } from "../agg";
import {
  bandFontSize,
  CLIP_SLACK,
  fitPlot,
  footnoteH,
  MIN_LABEL_FS,
  STRIP_CAP,
  stripWidth,
  titleHeight,
  titleNode,
  titleInkBottom,
} from "./frame";
import type { LayoutResult } from "./column";
import { noDataKeyNodes } from "./tilemap";
import { seriesColor } from "../style";
import { checkNodeBudget } from "../node-budget";

/**
 * How far the gradient legend's ink reaches below its top, in font sizes: the strip plus its end labels.
 * The clamp that keeps the legend inside the frame is expressed in it.
 */
const LEGEND_INK = 2.15;

/**
 * The +/− mark for one cell, or null for zero or a blank: the diverging scale paints zero in the canvas colour, so a sign would contradict it.
 *
 * `box` is the cell as drawn (sizeEncode shrinks it), so the mark never spills into a neighbour.
 */
function signMark(
  v: number | null | undefined,
  box: { x: number; y: number; w: number; h: number },
  fill: string,
  name: string,
): SceneNode | null {
  if (v == null || v === 0) return null;
  const gs = Math.min(box.w, box.h) * 0.3;
  // Below this the mark is a smudge, not a sign.
  if (!(gs > 0.4)) return null;
  const ink = contrastInk(fill);
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  return v > 0
    ? { kind: "symbol", shape: "plus", cx, cy, size: gs, fill: ink, name }
    : // The minus is the plus's horizontal arm: same bar, same weight.
      { kind: "rect", x: cx - gs, y: cy - gs / 2, w: gs * 2, h: gs, fill: ink, name };
}

const sum = (vals: (number | null)[]) => vals.reduce((a: number, v) => a + (v ?? 0), 0);
/**
 * Whether a margin has anything to total. `sum` counts a blank as zero, which would print "0" for a row or column nobody filled in.
 */
const anyData = (vals: (number | null)[]) => vals.some((v) => typeof v === "number" && Number.isFinite(v));

/** Each margin's total as it is printed ("" for a margin with nothing in it), and the widest one's bold ink at `fs`. */
function marginTotals(margins: (number | null)[][], fmt: NumberFormat, fs: number): { text: string[]; ink: number } {
  const text = margins.map((vals) => (anyData(vals) ? formatNumber(sum(vals), fmt) : ""));
  return { text, ink: Math.max(0, maxOf(text.map((t) => textWidth(t, fs, true)))) };
}

/**
 * One margin's grey box and, at a legible size, its total: bold and centred in a box `textW` wide over the
 * background's `bgW`. Below the legibility floor only the box is drawn; `text` is "" for a margin with nothing in it.
 */
function marginTotal(
  name: string,
  [x, y, bgW, textW, h]: [number, number, number, number, number],
  text: string,
  fontSize: number,
  style: ChartStyle,
): SceneNode[] {
  // A strip squeezed to nothing keeps its place at zero size: a negative extent is an invalid shape.
  const bg: SceneNode = {
    kind: "rect",
    x,
    y,
    w: Math.max(0, bgW),
    h: Math.max(0, h),
    fill: zoneFill(style.background, "#f0efec"),
    name: name.replace("-total-", "-total-bg-"),
  };
  if (fontSize < MIN_LABEL_FS) return [bg];
  const ink = { text, fontSize, bold: true, color: style.text, align: "center" as const, valign: "middle" as const };
  return [bg, { kind: "text", x, y, w: Math.max(0, textW), h: Math.max(0, h), ...ink, name }];
}

/** `fs`, or the size at which ink measured at `fs` fills `room` when it is wider than room plus `slack`. */
const shrunkTo = (ink: number, room: number, fs: number, slack = 0) => (ink > room + slack ? fs * (room / ink) : fs);

/**
 * The most rows the clustering runs on: the sweep is ~O(rows³) and a bigger dendrogram is unreadable,
 * so above it the rows stay in input order.
 */
const MAX_CLUSTER_ROWS = 64;

/** The one colour scale the grid (or the calendar) is read on, with the numbers it was derived from. */
interface HeatScale {
  all: number[];
  min: number;
  max: number;
  mode: "sequential" | "diverging";
  /** No data, or every value the same: a flat mid-tone beats a zero-width ramp. */
  constant: boolean;
  colorOf: (v: number) => string;
  fmt: NumberFormat;
  maxAbs: number;
}

/**
 * The scale, read off `scaled`: all the series for the matrix (one shared scale is what makes its rows comparable),
 * the first alone for the calendar, which draws only that row.
 */
function heatScale(cfg: ChartConfig, style: ChartStyle, scaled: Series[]): HeatScale {
  const opts = cfg.heatmap ?? {};
  const all = scaled.flatMap((s) => s.values.filter((v): v is number => v != null));
  const min = minOf(all);
  const max = maxOf(all);
  const positive = opts.color ?? seriesColor(style, 0);
  const negative = opts.negativeColor ?? style.negative;
  const mode = opts.mode && opts.mode !== "auto" ? opts.mode : min < 0 && max > 0 ? "diverging" : "sequential";
  const constant = !all.length || min === max;
  const colorOf = constant
    ? () => lerpColor(style.background, positive, 0.5)
    : mode === "diverging"
      ? divergingScale(min, max, positive, negative, style.background)
      : sequentialScale(min, max, positive, style.background);
  return {
    all,
    min,
    max,
    mode,
    constant,
    colorOf,
    fmt: resolveFormat(all, cfg.numberFormat),
    maxAbs: Math.max(1e-9, Math.abs(min), Math.abs(max)),
  };
}

/** The grid's frame: the fitted plot, the row/column pitch and the gutters and strips around it. */
interface HeatGrid {
  titleH: number;
  /** Height reserved for the column header row (2 when there is none). */
  headerH: number;
  rowLabelW: number;
  /** Left gutter for the row dendrogram. */
  dendroW: number;
  /** Marginal totals reserve a strip on the right (row sums) / bottom (column sums). */
  totalsW: number;
  totalsH: number;
  /** The marginal totals are drawn bold at this size, so they are measured bold at it. */
  totalFs: number;
  wantRowTotals: boolean;
  wantColTotals: boolean;
  rowTotals: { text: string[]; ink: number };
  plot: { x: number; y: number; w: number; h: number };
  cw: number;
  ch: number;
}

function heatGrid(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  rows: Series[],
  fmt: NumberFormat,
  clusterOn: boolean,
): HeatGrid {
  const { data } = cfg;
  const opts = cfg.heatmap ?? {};
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const headerH = decor.categoryAxis !== false ? fs * 1.5 : 2;
  const rowLabelW = Math.min(cfg.width * 0.28, Math.max(fs, maxOf(data.series.map((s) => textWidth(s.name, fs)))) + 8);
  const legendH = fs * 3;
  const totalFs = fs * 0.95;
  const wantRowTotals = opts.totals === "row" || opts.totals === "both";
  const wantColTotals = opts.totals === "column" || opts.totals === "both";
  const rowTotals = marginTotals(wantRowTotals ? rows.map((s) => s.values) : [], fmt, totalFs);
  // Sized from the widest total, so a long figure is not cut by the frame: `stripWidth` keeps `fs * 4` while the
  // widest fits, capped at `STRIP_CAP` of the chart. What the cap cannot hold is shrunk in `rowTotalNodes`, never cut.
  const totalsW = wantRowTotals ? stripWidth(fs * 4, fs * 4 - 6, rowTotals.ink, 6, cfg.width * STRIP_CAP) : 0;
  const totalsH = wantColTotals ? fs * 1.9 : 0;
  const dendroW = clusterOn ? Math.min(fs * 4, cfg.width * 0.25) : 0;
  const plot = fitPlot(cfg, {
    x: dendroW + rowLabelW,
    y: titleH + headerH,
    w: cfg.width - dendroW - rowLabelW - 2 - totalsW,
    h: cfg.height - titleH - headerH - legendH - totalsH - footnoteH(cfg, style, decor),
  });
  return {
    titleH,
    headerH,
    rowLabelW,
    dendroW,
    totalsW,
    totalsH,
    totalFs,
    wantRowTotals,
    wantColTotals,
    rowTotals,
    plot,
    cw: plot.w / Math.max(1, data.categories.length),
    ch: plot.h / Math.max(1, data.series.length),
  };
}

/**
 * The column header row, fitted to the column: shrunk together so the row reads as one, clipped to the column,
 * and dropped as a set below the legibility floor. Where the title and band cannot be paid for it is not drawn.
 */
function columnHeaderNodes(cfg: ChartConfig, style: ChartStyle, grid: HeatGrid): SceneNode[] {
  const fs = style.fontSize;
  const { plot, cw, headerH, titleH } = grid;
  const widest = Math.max(0, maxOf(cfg.data.categories.map((cat) => textWidth(cat, fs))));
  const wide = widest > cw - 2 && widest > 0 ? fs * ((cw - 2) / widest) : fs;
  // Anchored to the plot, not the title: `fitPlot` can push the plot above `titleH`, and a header moves with its column.
  const headerBand = Math.max(0, Math.min(headerH, plot.y - titleH));
  const headerFs = bandFontSize(wide, headerBand, 1.5);
  if (headerFs < MIN_LABEL_FS) return [];
  return cfg.data.categories.map((cat, c): SceneNode => ({
    kind: "text",
    x: plot.x + c * cw,
    y: plot.y - headerBand,
    w: cw,
    h: headerBand,
    text: clipToWidth(cat, headerFs, cw - 2),
    fontSize: headerFs,
    color: style.text,
    align: "center",
    valign: "middle",
    name: `col-${c}`,
  }));
}

/** A cell's drawn extent: the pitch less the gap, but never under half the pitch, so a huge column count cannot give a negative width. */
function gapped(pitch: number, gap: number): number {
  return Math.max(pitch - gap, pitch / 2);
}

/** The row labels and the coloured cells (with their value labels or sign marks). */
function cellNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  grid: HeatGrid,
  rows: Series[],
  scale: HeatScale,
  wantSign: boolean,
  held: number,
): SceneNode[] {
  const fs = style.fontSize;
  const { plot, cw, ch, dendroW, rowLabelW } = grid;
  const { colorOf, fmt, maxAbs } = scale;
  const sizeEncode = !!cfg.heatmap?.sizeEncode;
  const nodes: SceneNode[] = [];
  // A row label's ink is `fs` tall and centred in a row-high box, so it is bound by the row or names print through each other.
  const rowFs = bandFontSize(fs, ch, 1.15);
  rows.forEach((s, ri) => {
    checkNodeBudget(held + nodes.length, nodes);
    if (rowFs > 0)
      nodes.push({
        kind: "text",
        x: dendroW,
        y: plot.y + ri * ch,
        w: rowLabelW - 4,
        h: ch,
        // Cut to its own box: the tree of a clustered heatmap stands left of it.
        text: clipToWidth(s.name, rowFs, rowLabelW - 4),
        fontSize: rowFs,
        color: style.text,
        align: "right",
        valign: "middle",
        name: `row-${ri}`,
      });
    cfg.data.categories.forEach((_, c) => {
      // Checked per cell, not per row: one row can hold thousands of nodes.
      checkNodeBudget(held + nodes.length, nodes);
      const v = s.values[c];
      const fill = v == null ? noDataFill(style.background) : colorOf(v);
      const x = plot.x + c * cw;
      const y = plot.y + ri * ch;
      // The cell as drawn: sizeEncode shrinks it, and the sign mark has to sit inside it.
      const cellW = gapped(cw, 1);
      const cellH = gapped(ch, 1);
      let box = { x, y, w: cellW, h: cellH };
      if (sizeEncode) {
        // Centred square whose side ∝ √(|v|/maxAbs) so its area tracks magnitude.
        // A blank one is full size, in the grey its legend shows: with no size it could not be told from a zero.
        const frac = v == null ? 1 : Math.sqrt(Math.abs(v) / maxAbs);
        const side = Math.max(0, Math.min(cellW, cellH) * frac);
        box = { x: x + (cellW - side) / 2, y: y + (cellH - side) / 2, w: side, h: side };
      }
      nodes.push({ kind: "rect", ...box, fill, name: `cell-${ri}-${c}` });

      let labelled = false;
      if (v != null && decor.segmentLabels && !sizeEncode) {
        const label = formatNumber(v, fmt);
        if (cw >= textWidth(label, fs) + 4 && ch >= fs * 1.3) {
          labelled = true;
          nodes.push({
            kind: "text",
            x,
            y,
            w: cellW,
            h: cellH,
            text: label,
            fontSize: fs,
            color: contrastInk(fill),
            align: "center",
            valign: "middle",
            name: `cell-label-${ri}-${c}`,
          });
        }
      }
      // Sign marks, for the reader who cannot use the colour, only where no value label is drawn: the label already prints the minus.
      if (wantSign && !labelled) {
        const mark = signMark(v, box, fill, `cell-sign-${ri}-${c}`);
        if (mark) nodes.push(mark);
      }
    });
  });
  return nodes;
}

/**
 * The row-totals strip. One size for the whole column of figures: the drawn size while the widest fits its box,
 * else shrunk to it. The room is also limited by the clip: where `fitPlot` pins the plot left on a narrow frame the
 * box hangs off the right edge, and a centred figure can be only twice its distance from the edge wide.
 */
function rowTotalNodes(cfg: ChartConfig, style: ChartStyle, grid: HeatGrid, rows: Series[]): SceneNode[] {
  const { plot, ch, totalsW, totalFs, rowTotals } = grid;
  const rowBox = totalsW - 6;
  const rowCentre = plot.x + plot.w + 2 + rowBox / 2;
  const rowRoom = Math.min(rowBox, 2 * Math.min(rowCentre, cfg.width - rowCentre));
  // Also bound by the row, as the row names are; zero below the label floor, where the grey box stays and the figure goes.
  const rowTotalFs = Math.min(shrunkTo(rowTotals.ink, rowRoom, totalFs, CLIP_SLACK), bandFontSize(totalFs, ch, 1.15));
  const x = plot.x + plot.w + 2;
  return rows.flatMap((_, ri) =>
    marginTotal(
      `row-total-${ri}`,
      [x, plot.y + ri * ch, totalsW - 4, rowBox, ch - 1],
      rowTotals.text[ri],
      rowTotalFs,
      style,
    ),
  );
}

/**
 * The column-totals strip, fitted to the column as the headers are. The widest total, measured bold, keeps `totalFs`
 * while it fits its box; otherwise all are shrunk together so neighbours abut and never overlap, and below the
 * legibility floor the figures are left out as a set while the strip keeps its shape. A total is never cut.
 */
function colTotalNodes(cfg: ChartConfig, style: ChartStyle, fmt: NumberFormat, grid: HeatGrid): SceneNode[] {
  const { data } = cfg;
  const { plot, cw, totalsH, totalFs } = grid;
  const colTotals = marginTotals(
    data.categories.map((_, c) => data.series.map((s) => s.values[c])),
    fmt,
    totalFs,
  );
  const colBox = cw - 1;
  const colTotalFs = shrunkTo(colTotals.ink, colBox, totalFs);
  const y = plot.y + plot.h + 2;
  return data.categories.flatMap((_, c) =>
    marginTotal(
      `col-total-${c}`,
      [plot.x + c * cw, y, cw - 1, colBox, totalsH - 4],
      colTotals.text[c],
      colTotalFs,
      style,
    ),
  );
}

/** The legend of data that is all one value: one swatch and its number, and the "no data" key when a cell is blank. */
function constantLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  scale: HeatScale,
  x: number,
  ly: number,
  foot: number,
  blanks: boolean,
): SceneNode[] {
  const fs = style.fontSize;
  const { all, min, colorOf, fmt } = scale;
  const nodes: SceneNode[] = [];
  const swatchFs = bandFontSize(fs * 0.9, cfg.height - foot - ly, 1.35);
  const text = all.length ? formatNumber(min, fmt) : "no data";
  const fill = all.length ? colorOf(min) : noDataFill(style.background);
  if (swatchFs > 0)
    nodes.push(
      { kind: "rect", x: x, y: ly, w: fs * 1.6, h: fs * 0.9, fill, name: "legend-swatch" },
      {
        kind: "text",
        x: x + fs * 1.9,
        y: ly - fs * 0.25,
        w: fs * 8,
        h: fs * 1.4,
        text,
        fontSize: swatchFs,
        color: style.mutedText,
        align: "left",
        valign: "middle",
        name: "legend-min",
      },
    );
  // With no value at all the caption already says "no data".
  if (swatchFs > 0 && blanks && all.length)
    pushAll(nodes, noDataKeyNodes(cfg, style, x, fs * 1.9 + textWidth(text, swatchFs), ly));
  return nodes;
}

/**
 * Gradient legend: a strip of small steps with min/max (and 0) labels. It hangs off the bottom of the plot and is
 * clamped to the last position its ink allows on the canvas; the labels are fitted to the band left and dropped below the legibility floor.
 */
function heatLegendNodes(cfg: ChartConfig, style: ChartStyle, decor: Decorations, grid: HeatGrid, scale: HeatScale) {
  const fs = style.fontSize;
  const { plot, totalsH } = grid;
  const { min, max, mode, constant, colorOf, fmt } = scale;
  const nodes: SceneNode[] = [];
  const foot = footnoteH(cfg, style, decor);
  // A blank cell is drawn grey, so the key the tile map gives its grey tiles goes after the colour scale.
  const blanks = cfg.data.series.some((s) => cfg.data.categories.some((_, c) => s.values[c] == null));
  // Floored at the title's ink, not at zero: y=0 is where the title is. Where that floor lifts the legend above the
  // grid it is not drawn (the `ly >= plot.y` guard below).
  const ly = Math.max(
    titleInkBottom(cfg, style),
    Math.min(plot.y + plot.h + totalsH + fs * 0.6, cfg.height - foot - fs * LEGEND_INK),
  );
  // Not drawn once the clamp has walked it above the plot's top edge: it would print over the column headers.
  if (!(ly >= plot.y)) return nodes;
  if (constant) return constantLegendNodes(cfg, style, scale, plot.x, ly, foot, blanks);
  const lw = Math.min(plot.w * 0.5, fs * 14);
  const steps = 24;
  for (let i = 0; i < steps; i++) {
    const v = min + ((max - min) * i) / (steps - 1);
    nodes.push({
      kind: "rect",
      x: plot.x + (lw / steps) * i,
      y: ly,
      w: lw / steps + 0.5,
      h: fs * 0.9,
      fill: colorOf(v),
      name: `legend-step-${i}`,
    });
  }
  // Both ends or neither: a gradient labelled at one end says the wrong thing. Fitted on both axes, because each end
  // owns half the bar and is anchored to its outer edge, so two wide numbers would meet in the middle.
  const endBand = cfg.height - foot - (ly + fs * 0.95);
  const ends = [formatNumber(min, fmt), formatNumber(max, fmt)];
  const widestEnd = maxOf(ends.map((t) => textWidth(t, fs * 0.85)));
  const endFs = Math.min(
    bandFontSize(fs * 0.85, endBand, 1.21),
    widestEnd > 0 ? (fs * 0.85 * (lw / 2)) / widestEnd : fs * 0.85,
  );
  if (endFs >= MIN_LABEL_FS)
    nodes.push(
      {
        kind: "text",
        x: plot.x,
        y: ly + fs * 0.95,
        w: lw / 2,
        h: Math.min(fs * 1.2, endBand),
        text: formatNumber(min, fmt),
        fontSize: endFs,
        color: style.mutedText,
        align: "left",
        valign: "top",
        name: "legend-min",
      },
      {
        kind: "text",
        x: plot.x + lw / 2,
        y: ly + fs * 0.95,
        w: lw / 2,
        h: Math.min(fs * 1.2, endBand),
        text: formatNumber(max, fmt),
        fontSize: endFs,
        color: style.mutedText,
        align: "right",
        valign: "top",
        name: "legend-max",
      },
    );
  if (blanks) pushAll(nodes, noDataKeyNodes(cfg, style, plot.x, lw, ly));
  // Zero is marked only when it lies inside the range: a forced diverging mode over single-signed data would put the tick off the strip.
  if (mode === "diverging" && min < 0 && max > 0) {
    const zx = plot.x + ((0 - min) / (max - min)) * lw;
    /**
     * And only when it clears the two end labels, measured against their ink, not their boxes (each is given half
     * the strip). The ends say what the colours mean; the zero tick only says where the middle is.
     */
    // Printed in the chart's own number format, like the two ends beside it.
    const zeroText = formatNumber(0, fmt);
    const zeroW = textWidth(zeroText, fs * 0.85);
    const zeroInk = { lo: zx - zeroW / 2, hi: zx + zeroW / 2 };
    const minInk = plot.x + textWidth(formatNumber(min, fmt), endFs);
    const maxInk = plot.x + lw - textWidth(formatNumber(max, fmt), endFs);
    if (zeroInk.lo > minInk + 2 && zeroInk.hi < maxInk - 2)
      nodes.push({
        kind: "text",
        x: zx - Math.max(fs, zeroW / 2 + 1),
        y: ly + fs * 0.95,
        w: Math.max(fs * 2, zeroW + 2),
        h: fs * 1.2,
        text: zeroText,
        fontSize: fs * 0.85,
        color: style.mutedText,
        align: "center",
        valign: "top",
        name: "legend-zero",
      });
  }
  return nodes;
}

/** Row dendrogram in the left gutter (leaves next to the labels, root at left). */
function dendrogramNodes(
  cl: { order: number[]; root: ClusterNode; maxH: number },
  grid: HeatGrid,
  style: ChartStyle,
): SceneNode[] {
  const { plot, ch, dendroW } = grid;
  const nodes: SceneNode[] = [];
  const { maxH } = cl;
  const pos = new Map<number, number>();
  cl.order.forEach((leaf, idx) => pos.set(leaf, idx));
  const leafX = dendroW - 3;
  const nodeX = (h: number) => Math.max(2, leafX - (leafX - 2) * (h / maxH));
  const draw = (nd: ClusterNode): number => {
    if (nd.leaf != null) return plot.y + (pos.get(nd.leaf)! + 0.5) * ch;
    const yl = draw(nd.left!);
    const yr = draw(nd.right!);
    const x = nodeX(nd.height);
    const xl = nd.left!.leaf != null ? leafX : nodeX(nd.left!.height);
    const xr = nd.right!.leaf != null ? leafX : nodeX(nd.right!.height);
    nodes.push(
      { kind: "line", x1: x, y1: yl, x2: xl, y2: yl, stroke: style.mutedText, strokeWidth: 0.75, name: "dendro-h" },
      { kind: "line", x1: x, y1: yr, x2: xr, y2: yr, stroke: style.mutedText, strokeWidth: 0.75, name: "dendro-h" },
      { kind: "line", x1: x, y1: yl, x2: x, y2: yr, stroke: style.mutedText, strokeWidth: 0.75, name: "dendro-v" },
    );
    return (yl + yr) / 2;
  };
  draw(cl.root);
  return nodes;
}

/**
 * Heatmap: series = rows, categories = columns, value → color on ONE global scale (comparability across rows is the
 * point). Sequential for one-signed data; diverging through the canvas colour, symmetric around zero, when the data spans zero.
 */
export function layoutHeatmap(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const nCols = data.categories.length;
  const nRows = data.series.length;
  const opts = cfg.heatmap ?? {};

  // Calendar layout: a single daily series with date categories becomes a weekday × week grid.
  const calDays = data.categories.map((c) => parseDateToken(c));
  const calendar = drawsCalendar(cfg);
  const drawn = calendar ? new Set(calendarCells(calDays as number[], data.series[0].values)) : null;
  const daily = drawn && { ...data.series[0], values: data.series[0].values.map((v, i) => (drawn.has(i) ? v : null)) };
  const scale = heatScale(cfg, style, daily ? [daily] : data.series);
  // Sign marks only say something when the data has both signs; on one-signed data every cell would carry the same mark.
  const wantSign = opts.symbols === "sign" && scale.min < 0 && scale.max > 0;
  if (drawn) {
    return calendarLayout(cfg, style, decor, calDays as number[], data.series[0].values, drawn, scale, wantSign);
  }

  // Hierarchical row clustering: rows reordered by average linkage, with a dendrogram in a left gutter.
  // Needs ≥3 rows and ≥2 columns, and at most MAX_CLUSTER_ROWS rows.
  const clusterOn = !!opts.cluster && nRows >= 3 && nCols >= 2 && nRows <= MAX_CLUSTER_ROWS;
  const tree = clusterOn
    ? clusterRows(data.series.map((s) => data.categories.map((_, c) => s.values[c] ?? null)))
    : null;
  // Rows that are all alike have nothing to group: they stay as they were given, with no tree beside them.
  const cl = tree?.maxH ? tree : null;
  const rows = cl ? cl.order.map((i) => data.series[i]) : data.series;

  const grid = heatGrid(cfg, style, decor, rows, scale.fmt, !!cl);
  const { plot, cw } = grid;
  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  if (decor.categoryAxis !== false) pushAll(nodes, columnHeaderNodes(cfg, style, grid));
  // Pushed one by one: a spread of a per-cell array overflows the call stack on a large grid.
  for (const n of cellNodes(cfg, style, decor, grid, rows, scale, wantSign, nodes.length)) nodes.push(n);
  if (grid.wantRowTotals) for (const n of rowTotalNodes(cfg, style, grid, rows)) nodes.push(n);
  if (grid.wantColTotals) for (const n of colTotalNodes(cfg, style, scale.fmt, grid)) nodes.push(n);
  pushAll(nodes, heatLegendNodes(cfg, style, decor, grid, scale));
  if (cl) for (const n of dendrogramNodes(cl, grid, style)) nodes.push(n);

  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => plot.x + (c + 0.5) * cw),
      categoryWidth: data.categories.map(() => cw),
      columnTop: data.categories.map(() => plot.y),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}

/** A node in the row-clustering tree: a leaf (row index) or an internal merge. */
interface ClusterNode {
  height: number;
  members: number[];
  leaf?: number;
  left?: ClusterNode;
  right?: ClusterNode;
}

/**
 * Agglomerative average-linkage clustering of row vectors (Euclidean distance, a blank being no value and not a zero).
 * Returns the leaf order (for reordering rows), the merge tree, and the tallest
 * merge height (for scaling the dendrogram).
 */
function clusterRows(vecs: (number | null)[][]): { order: number[]; root: ClusterNode; maxH: number } {
  // Over the columns both rows have, scaled up to all of them; two rows with none in common are as far apart as from zero.
  const dist = (a: (number | null)[], b: (number | null)[]) => {
    let sum = 0;
    let both = 0;
    a.forEach((v, k) => {
      const w = b[k];
      if (v == null || w == null) return;
      sum += (v - w) ** 2;
      both++;
    });
    if (!both) return Math.sqrt(a.reduce<number>((s, v, k) => s + ((v ?? 0) - (b[k] ?? 0)) ** 2, 0));
    return Math.sqrt(sum * (a.length / both));
  };
  // The row-to-row distances are computed once: the linkage scan re-reads the same pairs on every merge.
  const n = vecs.length;
  const D: number[][] = vecs.map(() => new Array<number>(n));
  for (let i = 0; i < n; i++) {
    D[i][i] = 0;
    for (let j = i + 1; j < n; j++) {
      const d = dist(vecs[i], vecs[j]);
      D[i][j] = d;
      D[j][i] = d;
    }
  }
  let clusters: ClusterNode[] = vecs.map((_, i) => ({ height: 0, members: [i], leaf: i }));
  const linkage = (A: ClusterNode, B: ClusterNode) => {
    let s = 0;
    for (const i of A.members) for (const j of B.members) s += D[i][j];
    return s / (A.members.length * B.members.length);
  };
  let maxH = 0;
  while (clusters.length > 1) {
    let bi = 0;
    let bj = 1;
    let bd = Infinity;
    for (let i = 0; i < clusters.length; i++) {
      for (let j = i + 1; j < clusters.length; j++) {
        const d = linkage(clusters[i], clusters[j]);
        if (d < bd) {
          bd = d;
          bi = i;
          bj = j;
        }
      }
    }
    const merged: ClusterNode = {
      height: bd,
      members: [...clusters[bi].members, ...clusters[bj].members],
      left: clusters[bi],
      right: clusters[bj],
    };
    maxH = Math.max(maxH, bd);
    clusters = clusters.filter((_, k) => k !== bi && k !== bj);
    clusters.push(merged);
  }
  const order: number[] = [];
  const walk = (n: ClusterNode) => {
    if (n.leaf != null) order.push(n.leaf);
    else {
      walk(n.left!);
      walk(n.right!);
    }
  };
  walk(clusters[0]);
  return { order, root: clusters[0], maxH };
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];

/**
 * The most week columns a calendar is drawn with: the engine's category cap (`MAX_CATEGORIES`), since the month-label
 * loop walks every week and one mistyped year would otherwise build a huge scene. `parseDateToken` accepts
 * five-digit years, so nothing upstream bounds the span.
 */
const MAX_CALENDAR_WEEKS = 4096;

/**
 * Do these categories lay out as ONE calendar: every one a date, and no more than `MAX_CALENDAR_WEEKS` apart?
 * Otherwise `layoutHeatmap` draws the ordinary grid, one column per category.
 */
function fitsCalendar(days: (number | null)[]): boolean {
  if (!days.every((d): d is number => d != null)) return false;
  return Math.ceil((maxOf(days) - minOf(days)) / 7) + 1 <= MAX_CALENDAR_WEEKS;
}

/** Is this heatmap drawn as the calendar, which reads its first series only? `layoutHeatmap` and the description share the answer. */
export function drawsCalendar(cfg: ChartConfig): boolean {
  const days = cfg.data.categories.map((c) => parseDateToken(c));
  return !!cfg.heatmap?.calendar && cfg.data.series.length >= 1 && fitsCalendar(days);
}

/** The categories a calendar draws. A day has one square, so of a day listed twice the last with a value counts, as on a tile map. */
function calendarCells(days: number[], values: (number | null)[]): number[] {
  const shown = new Map<number, number>();
  days.forEach((d, i) => {
    if (values[i] != null || !shown.has(d)) shown.set(d, i);
  });
  return [...shown.values()];
}

/** The categories that have a square of their own on a calendar, by index; undefined where the chart is no calendar. */
export function calendarCategories(cfg: ChartConfig): number[] | undefined {
  if (cfg.kind !== "heatmap" || !cfg.heatmap?.calendar || !drawsCalendar(cfg)) return undefined;
  const days = cfg.data.categories.map((c) => parseDateToken(c)!);
  return calendarCells(days, cfg.data.series[0].values).sort((a, b) => a - b);
}

/** The days a calendar is given more than once, as written. */
export function calendarRepeated(cfg: ChartConfig): string[] {
  const cells = calendarCategories(cfg);
  if (!cells) return [];
  const days = cfg.data.categories.map((c) => parseDateToken(c)!);
  if (cells.length === days.length) return [];
  const times = new Map<number, number>();
  for (const d of days) times.set(d, (times.get(d) ?? 0) + 1);
  return cells.filter((i) => times.get(days[i])! > 1).map((i) => String(cfg.data.categories[i]));
}

/** The month names above a calendar, thinned so no two overprint. */
function monthNodes(
  style: ChartStyle,
  titleH: number,
  monthH: number,
  gridX: number,
  cell: number,
  weekStart: number,
  minDay: number,
  nWeeks: number,
  right: number,
): SceneNode[] {
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  // Month labels sit above the week where each month first appears. A column is named for the month of its first
  // day in range, since its Monday can fall in the month before the data starts.
  const monthLabels: { w: number; month: string; year: number }[] = [];
  let lastMonth = -1;
  for (let w = 0; w < nWeeks; w++) {
    const at = new Date(Math.max(minDay, weekStart + w * 7) * 86400000);
    const mon = at.getUTCMonth();
    if (mon !== lastMonth) {
      monthLabels.push({ w, month: MONTHS[mon], year: at.getUTCFullYear() });
      lastMonth = mon;
    }
  }
  // Dense calendars have more months than room: print every k-th, the smallest k at which each printed name's ink clears the next.
  const monthFs = fs * 0.85;
  // Over several years the first name printed in each carries its year.
  const textAt = (i: number, k: number, from: number) => {
    const { month, year } = monthLabels[i];
    const years = monthLabels[from].year !== monthLabels[monthLabels.length - 1].year;
    return years && (i === from || year !== monthLabels[i - k].year) ? `${month} ${year}` : month;
  };
  const monthGap = fs * 0.3;
  const monthsClear = (k: number, from: number): boolean => {
    for (let i = from + k; i < monthLabels.length; i += k) {
      const a = monthLabels[i - k];
      if ((a.w - monthLabels[i].w) * cell + textWidth(textAt(i - k, k, from), monthFs) + monthGap > 0) return false;
    }
    return true;
  };
  const stepFrom = (from: number): number => {
    let k = 1;
    while (k < monthLabels.length && !monthsClear(k, from)) k++;
    return k;
  };
  // A calendar that begins with the last days of a month has a first name with a column or two to stand in: it gives way where that
  // lets more of the others be printed. A month with more of its days here keeps its name.
  const short = monthLabels.length > 1 && monthLabels[1].w - monthLabels[0].w <= 2;
  const first = short && stepFrom(1) < stepFrom(0) ? 1 : 0;
  const monthStep = stepFrom(first);
  for (let i = first; i < monthLabels.length; i += monthStep) {
    const { w, month } = monthLabels[i];
    // At the right edge the name goes without its year, or not at all: "J…" names no month.
    const text = [textAt(i, monthStep, first), month].find((s) => gridX + w * cell + textWidth(s, monthFs) <= right);
    if (!text) continue;
    nodes.push({
      kind: "text",
      x: gridX + w * cell,
      y: titleH,
      w: cell * 5,
      h: monthH,
      text,
      fontSize: monthFs,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: `month-${w}`,
    });
  }
  return nodes;
}

/**
 * Calendar heatmap: a weekday (row) × week (column) grid. Days-since-epoch map to a weekday
 * (Mon=0 … Sun=6, since the epoch was a Thursday) and a week index.
 */
function calendarLayout(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  days: number[],
  values: (number | null)[],
  drawn: ReadonlySet<number>,
  scale: HeatScale,
  wantSign: boolean,
): LayoutResult {
  const { colorOf, min, max, constant } = scale;
  const fs = style.fontSize;
  const weekdayOf = (d: number) => isoWeekday(d) - 1; // Mon=0 … Sun=6
  const minDay = minOf(days);
  const maxDay = maxOf(days);
  const weekStart = minDay - weekdayOf(minDay); // Monday of the first week
  const weekOf = (d: number) => Math.floor((d - weekStart) / 7);
  const nWeeks = weekOf(maxDay) + 1;
  /** Is a day drawn as "no data"? A row that another of its day stands for is not. */
  const gap = values.some((v, i) => v == null && drawn.has(i));

  const titleH = titleHeight(cfg, style);
  // A font too large for the width leaves the weekdays out, so that the days keep some of it.
  const wdLabelW = Math.min(fs * 2.2, cfg.width * 0.3);
  const wdFits = wdLabelW === fs * 2.2;
  const monthH = fs * 1.4;
  const legendH = fs * 2.2;
  const gridX = wdLabelW;
  const gridY = Math.min(titleH + monthH + 2, cfg.height - 1);
  const availW = cfg.width - gridX - 4;
  const availH = cfg.height - gridY - legendH - footnoteH(cfg, style, decor);
  // The 4pt floor is a readability minimum, not a licence to leave the canvas: `nWeeks` is bounded only by
  // `fitsCalendar`, so a long calendar must shrink below it rather than run off the right edge.
  const weekW = availW / Math.max(1, nWeeks);
  const foot = cfg.height - footnoteH(cfg, style, decor);
  // Nor below its foot, where the rows go before the 4pt do.
  const cell = Math.min(Math.max(4, Math.min(weekW, availH / 7)), weekW, Math.max(0.1, (foot - gridY) / 7));

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Weekday labels: every other row to reduce clutter, further apart where the rows are thin, none where even the first and last touch.
  const lastsOn = (r: number) => gridY + (r + 0.5) * cell + fs * 0.45 <= cfg.height;
  const wdStep = [2, 4, 6].find((k) => k * cell >= fs * 0.8 * 1.15) ?? 7;
  for (let r = 0; r < 7; r++) {
    if (wdFits && r % wdStep === 0 && wdStep < 7 && lastsOn(r)) {
      nodes.push({
        kind: "text",
        x: 0,
        y: gridY + r * cell,
        w: wdLabelW - 3,
        h: cell,
        text: WEEKDAYS[r],
        fontSize: fs * 0.8,
        color: style.mutedText,
        align: "right",
        valign: "middle",
        name: `weekday-${r}`,
      });
    }
  }
  pushAll(nodes, monthNodes(style, titleH, monthH, gridX, cell, weekStart, minDay, nWeeks, cfg.width));
  days.forEach((d, i) => {
    if (!drawn.has(i)) return;
    const v = values[i];
    const x = gridX + weekOf(d) * cell;
    const y = gridY + weekdayOf(d) * cell;
    const fill = v == null ? noDataFill(style.background) : colorOf(v);
    const box = { x, y, w: gapped(cell, 1.5), h: gapped(cell, 1.5) };
    nodes.push({ kind: "rect", ...box, fill, name: `cell-${i}` });
    // A calendar never draws value labels, so colour is its only sign carrier and it needs the marks most.
    if (wantSign) {
      const mark = signMark(v, box, fill, `cell-sign-${i}`);
      if (mark) nodes.push(mark);
    }
  });
  const ly = gridY + 7 * cell + fs * 0.5;
  const steps = 12;
  // Chrome that has no room left under or beside the grid is not drawn, as the matrix's own legend is not.
  const legendFits = ly + fs <= foot && gridX + steps * 4 + 2 <= cfg.width;
  if (legendFits && constant) pushAll(nodes, constantLegendNodes(cfg, style, scale, gridX, ly, cfg.height - foot, gap));
  else if (legendFits) {
    // The legend band is a constant reserve while `cell` grows as the range shortens, so the swatch is clamped to
    // the room left below the grid and to the width the strip plus its "More" label may use.
    const sw = Math.max(3, Math.min(cell * 0.8, foot - ly - 1, (cfg.width - gridX - fs * 3.4) / steps - 1));
    nodes.push({
      kind: "text",
      x: gridX - fs * 3,
      y: ly,
      w: fs * 2.6,
      h: sw,
      text: "Less",
      fontSize: fs * 0.8,
      color: style.mutedText,
      align: "right",
      valign: "middle",
      name: "legend-less",
    });
    for (let i = 0; i < steps; i++) {
      nodes.push({
        kind: "rect",
        x: gridX + i * (sw + 1),
        y: ly,
        w: sw,
        h: sw,
        fill: colorOf(min + ((max - min) * i) / (steps - 1)),
        name: `legend-step-${i}`,
      });
    }
    nodes.push({
      kind: "text",
      x: gridX + steps * (sw + 1) + 2,
      y: ly,
      w: fs * 3,
      h: sw,
      text: "More",
      fontSize: fs * 0.8,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: "legend-more",
    });
    if (gap) pushAll(nodes, noDataKeyNodes(cfg, style, gridX, steps * (sw + 1) + 2 + fs * 2.2, ly));
  }

  return {
    nodes,
    anchors: {
      categoryX: days.map((d) => gridX + weekOf(d) * cell + cell / 2),
      categoryWidth: days.map(() => cell),
      columnTop: days.map(() => gridY),
      columnValue: values.map((v) => v ?? 0),
      baselineY: gridY + 7 * cell,
      plot: { x: gridX, y: gridY, w: nWeeks * cell, h: 7 * cell },
    },
  };
}
