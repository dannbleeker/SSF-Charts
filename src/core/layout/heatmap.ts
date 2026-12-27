import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, parseDateToken, resolveFormat } from "../format";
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
 * How far the gradient legend's ink reaches below its own top, in font sizes:
 * the strip is `fs * 0.9`, the end labels sit at `fs * 0.95` under it in a box
 * `fs * 1.2` tall, so the last ink is a shade over `fs * 2` down. Stated once
 * because the clamp that keeps the legend inside the frame is expressed in
 * terms of it.
 */
const LEGEND_INK = 2.15;

/**
 * The +/− mark for one cell, or null where a sign would be a claim the data
 * does not make.
 *
 * Zero gets NOTHING. The diverging scale paints exactly-zero the canvas
 * colour, and a "+" over that would have the two channels contradict each
 * other on the same cell — to the greyscale reader, the only one who needs the
 * mark, the colour is unreadable and the glyph would be the whole story. Zero
 * has no sign, so the honest mark is none.
 *
 * `box` is the cell AS DRAWN: sizeEncode shrinks it, and a mark sized off the
 * slot would spill across its neighbours. It also puts the largest mark on the
 * largest magnitude, which is where the sign matters most.
 *
 * Shared by the grid and calendar layouts so the two cannot drift apart.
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
    : // The minus IS the plus's horizontal arm — same bar, same weight, so the
      // pair matches by construction and needs no second preset.
      { kind: "rect", x: cx - gs, y: cy - gs / 2, w: gs * 2, h: gs, fill: ink, name };
}

const sum = (vals: (number | null)[]) => vals.reduce((a: number, v) => a + (v ?? 0), 0);
/**
 * Whether a margin has anything to total — asked before the number is drawn.
 *
 * `sum` counts a null as zero, which is right for adding up what a row HAS
 * and wrong the moment the answer becomes a label. A row or column whose
 * every cell is blank sums to 0 and printed `row-total = "0"`, telling the
 * reader that quarter measured nothing when the truth is nobody filled the
 * cells in. The same defect as the stacked column's total, one file over —
 * and `test/blank-is-not-zero.test.ts` did not see it at first, because these
 * marginals are `heatmap: { totals }` and not `decorations.totals`.
 */
const anyData = (vals: (number | null)[]) => vals.some((v) => typeof v === "number" && Number.isFinite(v));

/** Each margin's total as it is printed ("" for a margin with nothing in it), and the widest one's bold ink at `fs`. */
function marginTotals(margins: (number | null)[][], fmt: NumberFormat, fs: number): { text: string[]; ink: number } {
  const text = margins.map((vals) => (anyData(vals) ? formatNumber(sum(vals), fmt) : ""));
  return { text, ink: Math.max(0, maxOf(text.map((t) => textWidth(t, fs, true)))) };
}

/**
 * One margin's grey box and, at a legible size, its total: bold and centred in
 * a box `textW` wide over the background's `bgW`. Below the legibility floor
 * the figure is left out and the box keeps its shape, as a blank row's does;
 * a margin with nothing in it has "" for its text (see `anyData`).
 */
function marginTotal(
  name: string,
  [x, y, bgW, textW, h]: [number, number, number, number, number],
  text: string,
  fontSize: number,
  style: ChartStyle,
): SceneNode[] {
  // A strip squeezed to nothing (a 40-column grid on a 60pt chart gives each cell
  // under a point, and the "- 1" gutter below goes negative) keeps its place at
  // zero size: a negative extent is not a smaller box, it is an invalid shape.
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
 * The most rows the row-clustering is run on. The agglomerative sweep is
 * ~O(rows³) and a dendrogram past a few dozen leaves is unreadable anyway, so
 * above the cap the heatmap renders in input order rather than letting an
 * authored row count spin the CPU.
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
 * The scale, read off `scaled` — all the series for the matrix, whose one shared
 * scale is what makes its rows comparable, and the FIRST alone for the calendar,
 * which draws that row and no other. The scale, the diverging mode, `constant`
 * and the sign marks were all read off every row while the grid drew one, so a
 * second row on another scale washed the calendar out to its palest step (14 of
 * 14 days, a calendar that looked empty), and a negative anywhere in it turned
 * the drawn one diverging, put a red step on the legend for a value nobody could
 * see, and — under `symbols: "sign"` — marked every day "+", the uniform noise
 * `wantSign` exists to avoid. Rows past the first stay unread, as `types.ts` says
 * of the calendar: "a single daily series".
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
  /**
   * The row-total strip, sized from the widest total it has to hold.
   *
   * It was a flat `fs * 4`, and a constant cannot know how wide a number is: a
   * seven-figure total ("1,767,200", 49.6pt bold at the default font) in a 34pt
   * box ran past the chart's right edge and the frame clip cut it to
   * "1,767,2…", which reads as another number. `stripWidth` keeps `fs * 4`, to
   * the last bit, while the widest total fits the `totalsW - 6` box it is drawn
   * in; otherwise the ink plus a point of air either side of it inside that box.
   * Capped at the share of the chart every label-sized strip may take; what the
   * cap cannot hold is shrunk below, and left out under the floor — never cut.
   */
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
 * The column header row.
 *
 * Fitted to the COLUMN, which nothing did: the box is `cw` and the name was
 * drawn at the chart font whatever `cw` turned out to be. On a 60pt-wide
 * heatmap a column is a few points across and every header ran across its
 * neighbours — inside the frame, so no overflow gate saw it.
 *
 * Shrunk together so the row still reads as one header row, then clipped to
 * the column, then dropped as a set below the legibility floor. All three
 * are the answers this engine already gives elsewhere; what was missing was
 * any of them.
 *
 * The COLUMN was only half of it. `headerH` is `fs * 1.5` whatever the frame
 * is, so on a 300x60 chart at 32pt the title and the header band together
 * are taller than the chart and the header row was drawn 39pt below its own
 * foot. A band that cannot be paid for is not drawn: the same rule the plot,
 * the radar's ticks and the tilemap's scale ends follow.
 */
function columnHeaderNodes(cfg: ChartConfig, style: ChartStyle, grid: HeatGrid): SceneNode[] {
  const fs = style.fontSize;
  const { plot, cw, headerH, titleH } = grid;
  const widest = Math.max(0, maxOf(cfg.data.categories.map((cat) => textWidth(cat, fs))));
  const wide = widest > cw - 2 && widest > 0 ? fs * ((cw - 2) / widest) : fs;
  // Anchored to the PLOT, not to the title. The header row was drawn at
  // `titleH` whatever `fitPlot` did with the grid, and on an 80x60 frame at
  // 18pt the plot is pushed up ABOVE that — so the headers sat below their own
  // columns, on top of the colour legend. A header names the column under it;
  // it has to move with the column.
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

/**
 * A cell's drawn extent: the pitch less the gap that separates it from its
 * neighbour. A fixed gap outgrew the pitch past ~800 columns (or ~2900 daily
 * calendar weeks), so cells were drawn with a NEGATIVE width; below `2 * gap`
 * the gap now gives way to half the pitch. Wherever the pitch is at least that,
 * nothing moves.
 */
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
  // A row label's BOX is the row, so the boxes never overlap — but its INK is
  // `fs` tall and centred in that box, so once the font outgrows the row the
  // names are drawn through each other. Twenty of the 237 overlapping text pairs
  // a sweep found were this one label. Bound by the row it names, like every
  // other row label in this engine; at any font that already fits, nothing moves.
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
      // Per cell, not per row: a row of 4096 cells with labels is ~8,200 nodes.
      checkNodeBudget(held + nodes.length, nodes);
      const v = s.values[c];
      const fill = v == null ? noDataFill(style.background) : colorOf(v);
      const x = plot.x + c * cw;
      const y = plot.y + ri * ch;
      // The cell as DRAWN — sizeEncode shrinks it, and the sign mark has to sit
      // inside whatever is actually there.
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
      // Sign marks, for the reader who cannot use the color. Only where the
      // value label is absent: the label already prints the minus sign, and a
      // second sign in the same cell is noise that would sit on top of it.
      if (wantSign && !labelled) {
        const mark = signMark(v, box, fill, `cell-sign-${ri}-${c}`);
        if (mark) nodes.push(mark);
      }
    });
  });
  return nodes;
}

/**
 * The row totals strip. One size for it, so it still reads as one column of
 * figures: the drawn size while the widest fits its box (`stripWidth` made the
 * box for it wherever the cap allowed), shrunk to the box where the cap did not.
 *
 * The room is asked in the clip's own terms as well as the box's: on a
 * frame narrower than the strip's own `fs * 4` (60pt wide at 18pt),
 * `fitPlot` pins the plot to the left edge and the box hangs off the right,
 * where a centred figure can only be as wide as twice its distance from the
 * edge. Everywhere else that is wider than the box and changes nothing.
 */
function rowTotalNodes(cfg: ChartConfig, style: ChartStyle, grid: HeatGrid, rows: Series[]): SceneNode[] {
  const { plot, ch, totalsW, totalFs, rowTotals } = grid;
  const rowBox = totalsW - 6;
  const rowCentre = plot.x + plot.w + 2 + rowBox / 2;
  const rowRoom = Math.min(rowBox, 2 * Math.min(rowCentre, cfg.width - rowCentre));
  // Bound by the ROW as well as the strip: the figure is `fs` tall and centred in a
  // row-high box, so on a row shorter than it the totals print through each other
  // (and the first rises past the top). The same bound the row names carry; zero
  // below the label floor, where the grey box stays and the figure goes.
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
 * The column totals strip, fitted to the COLUMN as the headers above it are. Each
 * total was drawn in a box `cw - 1` wide with no fit at all, so on an ordinary
 * 12-month heatmap with six-figure values every total ("113,000", 38.6pt bold in
 * a 32.6pt box) ran into the totals on both sides while the cell labels above it
 * were dropped for not fitting. Heatmap skips the decoration stage, so nothing
 * caught it.
 *
 * Measured BOLD, because that is how the totals are drawn. A strip whose
 * widest total fits its box keeps `fs * 0.95` exactly, so no chart that
 * already fit moves; otherwise the strip is shrunk together, as the headers
 * are, until the widest fills its box — neighbours abut and never overlap,
 * the rule the column chart's and mekko's totals keep — and below the
 * legibility floor the figures are left out as a set while the strip keeps
 * its shape, as a blank column's does. A total is never cut.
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
  if (swatchFs > 0)
    nodes.push(
      { kind: "rect", x: x, y: ly, w: fs * 1.6, h: fs * 0.9, fill: colorOf(min), name: "legend-swatch" },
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
 * Gradient legend: a strip of small steps with min/max (and 0) labels.
 *
 * The strip hangs off the bottom of the plot, and `fitPlot` grows the plot UP
 * from the bottom edge it was given — so on a frame that cannot pay for its
 * chrome the plot's foot is where the reservation put it and the legend below
 * it lands outside the chart: the end labels were drawn 30pt under an 80x60
 * chart at 32pt. Clamped to the last position its own ink allows, exactly as
 * the tilemap's legend already is, and the labels are then fitted to whatever
 * band is left and dropped below the legibility floor. An unlabelled gradient
 * says less; a labelled one drawn off the chart says it somewhere else.
 */
function heatLegendNodes(cfg: ChartConfig, style: ChartStyle, decor: Decorations, grid: HeatGrid, scale: HeatScale) {
  const fs = style.fontSize;
  const { plot, totalsH } = grid;
  const { min, max, mode, constant, colorOf, fmt } = scale;
  const nodes: SceneNode[] = [];
  const foot = footnoteH(cfg, style, decor);
  // A blank cell is drawn grey, so the key the tile map gives its grey tiles goes after the colour scale.
  const blanks = cfg.data.series.some((s) => cfg.data.categories.some((_, c) => s.values[c] == null));
  // FLOORED AT THE TITLE'S INK, not at zero. The clamp below keeps the legend
  // on the canvas; `Math.max(0, …)` then put it at y=0 on a chart whose plot has
  // been squeezed to the ceiling, and y=0 is where the title is — a 300x60
  // heatmap at 18pt drew its colour scale across its own name. The fifth time
  // this engine has clamped a label to zero and found the title already there.
  //
  // The `ly >= plot.y` guard below does the other half: where
  // the floor pushes the legend above the grid, there is nowhere for it and it
  // is not drawn at all.
  const ly = Math.max(
    titleInkBottom(cfg, style),
    Math.min(plot.y + plot.h + totalsH + fs * 0.6, cfg.height - foot - fs * LEGEND_INK),
  );
  /**
   * …and only while that clamp has not walked the legend back INTO the chart.
   *
   * On an 80x60 frame at 18pt the only position left on the canvas is above the
   * plot's own top edge, so the end labels were drawn through the column headers
   * — a colour key over the names of the columns it is meant to explain. The
   * grid and its headers are the chart; the key is chrome, and chrome that
   * cannot be paid for is not drawn.
   */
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
  // Both ends or neither, for the reason the tilemap's pair gives: a gradient
  // labelled at one end says the wrong thing.
  //
  // Fitted on BOTH axes, which the tilemap's pair has always been and this one
  // was not: each end owns half the bar and is anchored to its outer edge, so
  // two numbers wider than `lw / 2` meet in the middle — 60x300 at 18pt, where
  // half the bar is ten points and the numbers are fifteen.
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
  // Only mark zero when it actually lies inside the range. A FORCED diverging
  // mode over single-signed data (auto-diverging can't reach here) would place
  // the "0" tick off the end of the legend strip.
  if (mode === "diverging" && min < 0 && max > 0) {
    const zx = plot.x + ((0 - min) / (max - min)) * lw;
    /**
     * AND ONLY WHEN IT CLEARS THE TWO ENDS, which it did not.
     *
     * The zero tick is placed proportionally along the strip, so a range that
     * is nearly all negative puts it hard against the max label and one that
     * is nearly all positive puts it on the min — 14 pairs in the variant
     * sweep. Both ends are placed first and both are worth more: they say what
     * the colours MEAN, where the zero tick only says where the middle is, and
     * a diverging scale shows that in its own neutral band anyway.
     *
     * Measured against the ends' INK, not their boxes. Each end label is given
     * half the strip to sit in and uses as much of it as the number needs, so
     * a box test would refuse the tick on almost every chart.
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
 * Heatmap: series = rows, categories = columns, value → color on ONE global
 * scale (comparability across rows is the whole point). Sequential scale for
 * one-signed data; diverging through the canvas colour, symmetric around zero, when the
 * data spans zero. Cell labels shown when they fit; compact gradient legend.
 */
export function layoutHeatmap(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const nCols = data.categories.length;
  const nRows = data.series.length;
  const opts = cfg.heatmap ?? {};

  // Calendar layout: a single daily series with date categories becomes a
  // weekday × week grid (the GitHub-contributions view).
  const calDays = data.categories.map((c) => parseDateToken(c));
  const calendar = drawsCalendar(cfg);
  const drawn = calendar ? new Set(calendarCells(calDays as number[], data.series[0].values)) : null;
  const daily = drawn && { ...data.series[0], values: data.series[0].values.map((v, i) => (drawn.has(i) ? v : null)) };
  const scale = heatScale(cfg, style, daily ? [daily] : data.series);
  // Sign marks only say something when the data actually has both signs. On
  // one-signed data every cell would carry the same mark — pure noise — so the
  // option stays inert there, the same way `mode` auto-detects diverging.
  const wantSign = opts.symbols === "sign" && scale.min < 0 && scale.max > 0;
  if (drawn) {
    return calendarLayout(
      cfg,
      style,
      decor,
      calDays as number[],
      data.series[0].values,
      drawn,
      scale.colorOf,
      scale.min,
      scale.max,
      scale.constant,
      wantSign,
    );
  }

  // Hierarchical row clustering: reorder rows by average-linkage similarity and
  // draw a dendrogram in a left gutter. Needs ≥3 rows and ≥2 columns, and is
  // skipped above MAX_CLUSTER_ROWS.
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
  // Precompute the row-to-row distance matrix ONCE. The linkage evaluation below
  // re-reads the same leaf-pair distances on every merge scan (an O(rows³) sweep);
  // recomputing each Euclidean distance there made every read cost another O(cols).
  // `dist` is symmetric bit-for-bit — (v-b)² === (b-v)² and the reduce runs over the
  // same indices — so caching D[i][j] leaves the linkage sums byte-identical.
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
 * The most week columns a calendar is drawn with: as many as the engine allows
 * CATEGORIES (`MAX_CATEGORIES` in chart.ts, 4096 — seventy-eight years), because
 * a calendar that spans more weeks than it could have days is not a calendar of
 * its data any more.
 *
 * The grid is as wide as its two farthest dates are apart, and the month-label
 * loop walks every week of it. One mistyped year (`20260-01-15`, or a
 * `9999-12-31` sentinel) among thirty real January days built a scene of 216,000
 * nodes and a 25MB SVG — 94,000 for the sentinel — with the thirty days drawn
 * at 0.0004pt each; two dates at the limits of `Date` made 6.5 million and took
 * the process out of memory. `parseDateToken` reads a five-digit year beside
 * a month in words or a "UTC", so nothing upstream bounds the span.
 */
const MAX_CALENDAR_WEEKS = 4096;

/**
 * Do these categories lay out as ONE calendar: every one a date, and the dates no
 * more than `MAX_CALENDAR_WEEKS` apart? Past the cap `layoutHeatmap` reads the
 * chart as it reads one whose categories are not dates — the ordinary grid, one
 * column per category, which is bounded by the categories it was given and shows
 * the stray date as the column it is.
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

/** The days a calendar is given more than once, as written. */
export function calendarRepeated(cfg: ChartConfig): string[] {
  if (cfg.kind !== "heatmap" || !cfg.heatmap?.calendar || !drawsCalendar(cfg)) return [];
  const days = cfg.data.categories.map((c) => parseDateToken(c)!);
  const cells = calendarCells(days, cfg.data.series[0].values);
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
  // Month labels above the week where each month first appears. A column is
  // named for the month of its first day IN RANGE: its Monday can fall in the
  // month before the data starts (a Jan-Dec calendar's first column begins on
  // 29 December), which labelled it "Dec".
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
  // Dense calendars (years of daily data) have more months than room for their
  // names, which were printed through each other. Print every k-th, the smallest
  // k at which each printed name's measured ink clears the next one printed.
  const monthFs = fs * 0.85;
  // Over several years the first name printed in each carries its year: "Jan" four times over said nothing of which.
  const years = monthLabels.length > 0 && monthLabels[0].year !== monthLabels[monthLabels.length - 1].year;
  const textAt = (i: number, k: number) => {
    const { month, year } = monthLabels[i];
    return years && year !== monthLabels[i - k]?.year ? `${month} ${year}` : month;
  };
  const monthGap = fs * 0.3;
  const monthsClear = (k: number): boolean => {
    for (let i = k; i < monthLabels.length; i += k) {
      const a = monthLabels[i - k];
      if ((a.w - monthLabels[i].w) * cell + textWidth(textAt(i - k, k), monthFs) + monthGap > 0) return false;
    }
    return true;
  };
  let monthStep = 1;
  while (monthStep < monthLabels.length && !monthsClear(monthStep)) monthStep++;
  for (let i = 0; i < monthLabels.length; i += monthStep) {
    const { w, month } = monthLabels[i];
    // At the right edge the name goes without its year, or not at all: "J…" names no month.
    const text = [textAt(i, monthStep), month].find((s) => gridX + w * cell + textWidth(s, monthFs) <= right);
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
 * Calendar heatmap: a weekday (row) × week (column) grid. Days-since-epoch
 * map to a weekday (Mon=0 … Sun=6, since the epoch was a Thursday) and a week
 * index; month labels sit above the week where each month first appears.
 */
function calendarLayout(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  days: number[],
  values: (number | null)[],
  drawn: ReadonlySet<number>,
  colorOf: (v: number) => string,
  min: number,
  max: number,
  constant: boolean,
  wantSign: boolean,
): LayoutResult {
  const fs = style.fontSize;
  const weekdayOf = (d: number) => (((d + 3) % 7) + 7) % 7; // Mon=0 … Sun=6
  const minDay = minOf(days);
  const maxDay = maxOf(days);
  const weekStart = minDay - weekdayOf(minDay); // Monday of the first week
  const weekOf = (d: number) => Math.floor((d - weekStart) / 7);
  const nWeeks = weekOf(maxDay) + 1;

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
  // The 4pt floor is a readability minimum, not a licence to leave the canvas.
  // `nWeeks` is bounded only by `fitsCalendar` (`MAX_CALENDAR_WEEKS`), and chart.ts calls "a multi-year daily
  // calendar heatmap" (~1-4k days) a real chart shape — so past ~118 week columns the
  // floor took over from the fit and the grid marched off the right edge: a
  // four-year calendar drew 377pt beyond a 480pt canvas. A cell under 4pt is
  // hard to read; a cell outside the chart is not drawn at all.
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
  // Day cells.
  days.forEach((d, i) => {
    if (!drawn.has(i)) return;
    const v = values[i];
    const x = gridX + weekOf(d) * cell;
    const y = gridY + weekdayOf(d) * cell;
    const fill = v == null ? noDataFill(style.background) : colorOf(v);
    const box = { x, y, w: gapped(cell, 1.5), h: gapped(cell, 1.5) };
    nodes.push({ kind: "rect", ...box, fill, name: `cell-${i}` });
    // A calendar never draws value labels, so colour is its ONLY sign carrier —
    // which makes it the layout that needs the marks most, not one to skip.
    if (wantSign) {
      const mark = signMark(v, box, fill, `cell-sign-${i}`);
      if (mark) nodes.push(mark);
    }
  });
  // Compact gradient legend (Less → More).
  const ly = gridY + 7 * cell + fs * 0.5;
  const steps = 12;
  // Chrome that has no room left under or beside the grid is not drawn, as the matrix's own legend is not.
  const legendFits = ly + fs <= foot && gridX + steps * 4 + 2 <= cfg.width;
  if (legendFits && !constant) {
    // The legend band is a CONSTANT reserve (legendH) while `cell` grows as the
    // range shortens, so an unclamped `cell * 0.8` swatch fell out of the frame
    // for any calendar under ~13 week-columns. Clamp to the room actually left
    // below the grid and to the width the strip plus its "More" label may use.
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
    if (values.some((v) => v == null))
      pushAll(nodes, noDataKeyNodes(cfg, style, gridX, steps * (sw + 1) + 2 + fs * 2.2, ly));
  } else if (legendFits && values.some((v) => v == null)) pushAll(nodes, noDataKeyNodes(cfg, style, gridX - fs, 0, ly));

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
