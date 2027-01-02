/** The slope chart: the before/after comparison of a line chart with `decorations.slope`. Split out of `line.ts`. */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { ellipsizeName, extraLinesHeight, maxLineCount, textWidth, type SceneNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { seriesColor } from "../style";
import { inkOnCanvas } from "../color";
import { clipToWidth } from "../elements";
import {
  MIN_LABEL_FS,
  differenceLead,
  fitPlot,
  footnoteH,
  livableScale,
  markInFrame,
  titleHeight,
  titleNode,
  printedSeriesName,
} from "./frame";
import type { LayoutResult } from "./column";
import { firstSeriesHasData, ownValueLevels } from "./line-draw";
import { checkNodeBudget } from "../node-budget";

/** How wide a line's marker is, near enough for what stands beside it (they are drawn 5 to 8 wide). */
export const POINT_WIDTH = 6;

/**
 * The value range a chart with no value axis (sparkline, slope) maps onto its plot: the scale it was handed where it
 * was handed one (a pinned scale, or the shared scale `buildMultiples` gives a panel so panels compare honestly),
 * otherwise the range of its own data. A pinned range the data cannot live in (`min` at or above the data's top, or
 * an empty span) falls back to the data's own, as `valueScale` does. Unpinned, the answer is the data's range exactly.
 */
export function valueRange(cfg: ChartConfig, all: number[]): { lo: number; hi: number } {
  const ownLo = all.length ? minOf(all) : 0;
  const ownHi = all.length ? maxOf(all) : 1;
  const { min: lo = ownLo, max: hi = ownHi } = livableScale(cfg.scale, [ownLo, ownHi]);
  return { lo, hi };
}

/**
 * The room between the period names and the plot for a growth arrow and its caption, which stand over the highest point: without
 * it they are drawn across the names. At most a fifth of the chart, as `arrowShortfall` allows.
 */
export const arrowBandH = (cfg: ChartConfig, style: ChartStyle, decor: Decorations): number =>
  decor.cagr ? Math.min(cfg.height / 5, style.fontSize * (decor.difference ? 4.6 : 3.4)) : 0;

/** The two end-label gutters of a slope chart and the one size their labels are drawn at. */
interface SlopeLabels {
  /** The label of series `s` at period `c`, cut in its name to `room` where one is given. */
  endLabel: (s: Series, c: number, room?: number) => string;
  gutterL: number;
  gutterR: number;
  /** What the right-hand labels stand clear of: a difference arrow that ends at the last period. */
  lead: number;
  endFs: number;
  /** The period series `s` is labelled with on the right. */
  rightAt: (s: Series) => number;
  /** What stands on the right for series `s`. */
  rightLabel: (s: Series, room?: number) => string;
}

function slopeLabels(cfg: ChartConfig, style: ChartStyle, decor: Decorations, fmt: NumberFormat): SlopeLabels {
  const { data } = cfg;
  const fs = style.fontSize;
  const last = data.categories.length - 1;
  let endFs = fs;
  // A series that reaches neither end is named on the right, level with its last value, or it would have no name at all
  // (a bump chart's rule). By name only: a value under the last period would read as that period's.
  const rightAt = (s: Series) =>
    s.values[last] == null && s.values[0] == null
      ? s.values.reduce<number>((at, v, c) => (v == null ? at : c), last)
      : last;
  const endLabel = (s: Series, c: number, room = Infinity) =>
    s.values[c] == null
      ? ""
      : ellipsizeName(printedSeriesName(s), formatNumber(s.values[c]!, fmt), endFs, false, room, "value");
  const rightLabel = (s: Series, room = Infinity) =>
    rightAt(s) === last ? endLabel(s, last, room) : ellipsizeName(printedSeriesName(s), "", endFs, false, room, "name");
  const gutterL = Math.min(
    cfg.width * 0.34,
    Math.max(fs, maxOf(data.series.map((s) => textWidth(endLabel(s, 0), fs)))) + 10,
  );
  const gutterR = Math.min(
    cfg.width * 0.34,
    Math.max(fs, maxOf(data.series.map((s) => textWidth(rightLabel(s), fs)))) + 10,
  );
  /**
   * The size both gutters' labels are drawn at. Each gutter is sized from its own labels and then CAPPED at a third of
   * the chart's width, so on a narrow chart a name-plus-value would be wider than its room and run off the edge
   * (neither PowerPoint renderer clips a text box). Shrunk together and then clipped, since labels at differing sizes
   * read as a hierarchy that is not there; both sides take one size for the same reason. Where the cap does not bite
   * the loop does not run and nothing moves.
   */
  const endFits = (f: number) =>
    data.series.every((s) => textWidth(endLabel(s, 0), f) <= gutterL - 6 && textWidth(rightLabel(s), f) <= gutterR - 6);
  while (endFs > MIN_LABEL_FS && !endFits(endFs)) endFs = Math.max(MIN_LABEL_FS, endFs - 0.5);
  const lead = differenceLead(cfg, decor, style, gutterL + gutterR);
  return { endLabel, rightLabel, gutterL, gutterR, lead, endFs, rightAt };
}

/** Where a slope chart's plot, period positions and value map are. */
interface SlopeGeom {
  plot: { x: number; y: number; w: number; h: number };
  xs: number[];
  toY: (v: number) => number;
  /** Space the title and the period header take above the plot. */
  titleH: number;
  headerH: number;
}

/**
 * The title, the rails at the two ends and their period labels. The labels are drawn only where their band is ON the
 * canvas (`titleH + headerH` is priced in the font and can end below the foot of a short chart): the rails and the
 * slopes are the chart, the period names are chrome.
 */
function slopeChrome(cfg: ChartConfig, style: ChartStyle, g: SlopeGeom): SceneNode[] {
  const { data } = cfg;
  const { plot, xs, titleH, headerH } = g;
  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  const headerFits = titleH + headerH <= cfg.height;
  // Rails at the two ends; a NAME for every period, so a middle one is not a bare set of points.
  for (const c of [0, data.categories.length - 1]) {
    nodes.push({
      kind: "line",
      x1: xs[c],
      y1: plot.y,
      x2: xs[c],
      y2: plot.y + plot.h,
      stroke: style.gridline,
      strokeWidth: 1,
      name: `slope-rail-${c}`,
    });
  }
  if (headerFits)
    pushAll(
      nodes,
      periodHeaderNodes(cfg, style, xs, plot.w, titleH, headerH, {
        bold: false,
        color: style.mutedText,
        name: (c) => `category-${c}`,
      }),
    );
  return nodes;
}

/**
 * Period headers (bump and slope), fitted to the spacing between periods. The slot a header may use is the pitch
 * between periods; the font is shrunk to hold the widest name in it (never below three quarters of the chart font),
 * then every k-th header is kept where it still does not fit, and a surviving header is clipped to its slot and kept
 * on the canvas. Where every header fits at the chart font the result is the same text at the same size.
 */
export function periodHeaderNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  xs: number[],
  plotW: number,
  y: number,
  h: number,
  look: { bold: boolean; color: string; name: (c: number) => string },
): SceneNode[] {
  const cats = cfg.data.categories;
  const n = cats.length;
  const fs = style.fontSize;
  const slot = n > 1 ? plotW / (n - 1) : Math.max(plotW, fs * 3);
  const gap = Math.min(6, slot * 0.1);
  const widest = (size: number) => Math.max(0, maxOf(cats.map((c) => textWidth(c, size, look.bold))));
  const floor = Math.max(MIN_LABEL_FS, fs * 0.75);
  let size = fs;
  while (size > floor && widest(size) > slot - gap) size = Math.max(floor, size - 0.5);
  const step = widest(size) > slot - gap ? Math.max(1, Math.ceil((widest(size) + gap) / Math.max(1, slot))) : 1;
  const room = Math.max(1, slot * step - gap);
  const nodes: SceneNode[] = [];
  cats.forEach((cat, c) => {
    if (c % step !== 0) return;
    const text = clipToWidth(cat, size, room, look.bold);
    // The box stays CENTRED on its period: its half-width is the room to the nearer canvas edge, never shifted (a
    // shifted end box would carry its centred text off its rail). A name too wide for even that is aligned to the
    // edge it would cross instead.
    const side = Math.max(0, Math.min(xs[c], cfg.width - xs[c]));
    const need = textWidth(text, size, look.bold) / 2;
    let half = Math.min(room / 2, side);
    let x = xs[c] - half;
    let align: "left" | "center" | "right" = "center";
    if (half < need) {
      half = Math.min(room, cfg.width) / 2;
      align = xs[c] < cfg.width / 2 ? "left" : "right";
      x = align === "left" ? 0 : cfg.width - half * 2;
    }
    nodes.push({
      kind: "text",
      x,
      y,
      w: half * 2,
      h,
      text,
      fontSize: size,
      bold: look.bold,
      color: look.color,
      align,
      valign: "middle",
      name: look.name(c),
    });
  });
  return nodes;
}

/** One side's label positions: each label at its line end, pushed apart to a minimum gap and clamped back inside the plot. */
export function placeEndLabels(
  ys: (number | null)[],
  plot: SlopeGeom["plot"],
  fs: number,
  canvasH: number,
  minGap = fs * 1.5,
  // What the further lines of the tallest label add to its box.
  more = 0,
): (number | null)[] {
  const idx = ys
    .map((y, i) => ({ y, i }))
    .filter((e): e is { y: number; i: number } => e.y != null)
    .sort((a, b) => a.y - b.y);
  // `y` is the label's CENTRE and the box is fs*1.5 tall and its further lines, so half a box of headroom keeps it on the canvas.
  const half = fs * 0.75 + more / 2;
  const top = Math.max(plot.y, half);
  const bottom = Math.min(plot.y + plot.h, canvasH - half);
  for (let k = 1; k < idx.length; k++) idx[k].y = Math.max(idx[k].y, idx[k - 1].y + minGap);
  if (idx.length) {
    idx[idx.length - 1].y = Math.min(idx[idx.length - 1].y, bottom);
    for (let k = idx.length - 2; k >= 0; k--) idx[k].y = Math.min(idx[k].y, idx[k + 1].y - minGap);
    // Only the BOTTOM was clamped, so the upward propagation could walk past the plot top and off the canvas. Spread
    // evenly over the plot when the gap cannot be honoured: an overlapping label still reads, an off-canvas one does
    // not.
    if (idx[0].y < top) {
      const step = idx.length > 1 ? (bottom - top) / (idx.length - 1) : 0;
      idx.forEach((e, k) => (e.y = top + k * step));
    }
  }
  const out: (number | null)[] = ys.map(() => null);
  idx.forEach((e) => (out[e.i] = e.y));
  return out;
}

/** The lines, markers and end labels of every series. `columnTop` is filled in with the highest point drawn at each period. */
function slopeSeriesNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  g: SlopeGeom,
  labels: SlopeLabels,
  columnTop: number[],
): SceneNode[] {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const { plot, xs, toY } = g;
  const { endLabel, rightLabel, gutterL, gutterR, lead, endFs, rightAt } = labels;
  // Names held apart by all their lines.
  const more = extraLinesHeight(maxLineCount(data.series.map(printedSeriesName)), fs);
  const gap = fs * 1.5 + more;
  const ends = (at: (s: Series) => number) =>
    placeEndLabels(
      data.series.map((s) => (s.values[at(s)] == null ? null : toY(s.values[at(s)]!))),
      plot,
      fs,
      cfg.height,
      gap,
      more,
    );
  const leftYs = ends(() => 0);
  const rightYs = ends(rightAt);
  const nodes: SceneNode[] = [];
  data.series.forEach((s, si) => {
    const color = seriesColor(style, si, s.color);
    // The end names are written on the canvas: the line's colour where it reads there, else the chart's text colour.
    const nameInk = inkOnCanvas(color, style.background, style.text);
    let prev: { x: number; y: number } | null = null;
    for (let c = 0; c < n; c++) {
      checkNodeBudget(nodes.length, nodes);
      const v = s.values[c];
      if (v == null) {
        prev = null;
        continue;
      }
      const pt = { x: xs[c], y: toY(v) };
      columnTop[c] = Math.min(columnTop[c], pt.y);
      if (prev) {
        nodes.push({
          kind: "line",
          x1: prev.x,
          y1: prev.y,
          x2: pt.x,
          y2: pt.y,
          stroke: color,
          strokeWidth: 2,
          name: `line-${si}-${c}`,
        });
      }
      const cellColor = s.colors?.[c];
      const r = cellColor ? 3.4 : 2.4;
      const mr = markInFrame(cfg, pt.x, pt.y, r);
      if (mr > 0)
        nodes.push({
          kind: "rect",
          x: pt.x - mr,
          y: pt.y - mr,
          w: mr * 2,
          h: mr * 2,
          fill: cellColor ?? color,
          stroke: style.background,
          strokeWidth: 1,
          name: `marker-${si}-${c}`,
        });
      prev = pt;
    }
    if (leftYs[si] != null) {
      nodes.push({
        kind: "text",
        x: 0,
        y: leftYs[si]! - fs * 0.75,
        w: gutterL - 6,
        h: fs * 1.5,
        text: endLabel(s, 0, gutterL - 6),
        fontSize: endFs,
        color: nameInk,
        align: "right",
        valign: "middle",
        name: `slope-left-${si}`,
      });
    }
    if (rightYs[si] != null) {
      nodes.push({
        kind: "text",
        x: plot.x + plot.w + lead + 6,
        y: rightYs[si]! - fs * 0.75,
        w: gutterR - 6,
        h: fs * 1.5,
        text: rightLabel(s, gutterR - 6),
        fontSize: endFs,
        color: nameInk,
        align: "left",
        valign: "middle",
        name: `slope-right-${si}`,
      });
    }
  });
  return nodes;
}

/**
 * Slope chart: the before/after comparison. No value axis or gridlines: two vertical hairlines carry the periods,
 * every series is a straight line (or polyline for >2 categories) with a "Name value" label at both ends, coloured
 * like its line. Labels de-overlap vertically per side.
 */
export function layoutSlope(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const all = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const fmt = resolveFormat(all, cfg.numberFormat);
  const { lo, hi } = valueRange(cfg, all);
  const span = hi - lo || 1;
  const labels = slopeLabels(cfg, style, decor, fmt);

  const titleH = titleHeight(cfg, style);
  const headerH = fs * 1.5 + extraLinesHeight(maxLineCount(cfg.data.categories), fs); // period labels above the rails
  const arrowH = arrowBandH(cfg, style, decor);
  // A name of several lines stands half its further height above its point and under it, clear of header and footnote.
  const halfMore = extraLinesHeight(maxLineCount(data.series.map(printedSeriesName)), fs) / 2;
  // Through `fitPlot`, like every other layout: subtracting the chrome directly would give a frame too short for it a
  // NEGATIVE height, which is an inverted axis (`toY` mapping larger values downward), not a small plot.
  const plot = fitPlot(cfg, {
    x: labels.gutterL,
    y: titleH + headerH + halfMore + arrowH + 4,
    w: cfg.width - labels.gutterL - labels.gutterR - labels.lead,
    h: cfg.height - titleH - headerH - halfMore * 2 - arrowH - 4 - footnoteH(cfg, style, decor) - 6,
  });
  const pad = plot.h * 0.08;
  const geom: SlopeGeom = {
    plot,
    // Clipped to the range, for the reason the sparkline's is.
    toY: (v) => plot.y + pad + (1 - (Math.max(lo, Math.min(hi, v)) - lo) / span) * (plot.h - pad * 2),
    xs: data.categories.map((_, c) => plot.x + (n === 1 ? plot.w / 2 : (c / (n - 1)) * plot.w)),
    titleH,
    headerH,
  };
  const columnTop: number[] = data.categories.map(() => plot.y + plot.h);
  const nodes = [...slopeChrome(cfg, style, geom), ...slopeSeriesNodes(cfg, style, geom, labels, columnTop)];

  return {
    nodes,
    anchors: {
      namesFoot: titleH + headerH,
      categoryX: geom.xs,
      categoryWidth: data.categories.map(() => fs * 2),
      pointWidth: POINT_WIDTH,
      columnTop,
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      columnHasData: firstSeriesHasData(data),
      seriesLevels: ownValueLevels(data),
      baselineY: plot.y + plot.h,
      plot,
      valueToY: geom.toY,
    },
  };
}
