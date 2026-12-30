/**
 * The IBCS variance tier of the column family: a strip below the columns showing an
 * actual series' deviation from a reference (plan / previous year) as signed bars
 * from a zero line. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { textWidth, type SceneNode } from "../scene";
import { authoredDecimals, deltaDecimals, formatNumber, formatPercent } from "../format";
import { maxOf, settle } from "../agg";
import { checkNodeBudget } from "../node-budget";
import { MIN_LABEL_FS, type Frame } from "./frame";

/** The favourable colour: green, where `goodIsUp` says up is good. */
const VARIANCE_GOOD = "#0ca30c";

/**
 * Per category, the deviation of `variance.actual` from `variance.reference`: the
 * absolute difference, or the relative one in percent. Null where either cell is
 * blank, or where a percentage would divide by zero.
 */
function varianceDeltas(cfg: ChartConfig, variance: NonNullable<Decorations["variance"]>): (number | null)[] {
  const { actual, reference, mode = "absolute" } = variance;
  const av = cfg.data.series[actual]?.values ?? [];
  const rv = cfg.data.series[reference]?.values ?? [];
  return cfg.data.categories.map((_, c) => {
    const a = av[c];
    const r = rv[c];
    if (a == null || r == null) return null;
    const change = settle(a - r, r);
    return mode === "percent" ? (r !== 0 ? (change / Math.abs(r)) * 100 : null) : change;
  });
}

/**
 * The signed number of one deviation. The SIGN IS THIS LABEL'S OWN, so the chart's `forceSign` is switched off for the
 * number, or the two would meet as "++20"; a zero delta keeps its "+0". A percentage is written with the chart's locale and its
 * authored decimals (whole percent by default), as every other percent label in the engine is.
 */
function deltaText(
  d: number,
  mode: "absolute" | "percent",
  authored: number | undefined,
  fmt: NumberFormat,
  cfg: ChartConfig,
): string {
  const number =
    mode === "percent"
      ? formatPercent(d / 100, authored ?? deltaDecimals(d, 0), false, cfg.numberFormat?.locale)
      : formatNumber(d, { ...fmt, decimals: authored ?? deltaDecimals(d, fmt.decimals), forceSign: false });
  return (d >= 0 ? "+" : "") + number;
}

/** The air between two deviations side by side, in font sizes. */
const DELTA_AIR = 0.4;

/**
 * The one size every deviation is printed at: `fs`, or what keeps each on the chart and apart from the next on the same
 * side of the line, however many columns away that stands, or 0.
 */
function deltaFontSize(
  deltas: (number | null)[],
  texts: string[],
  fs: number,
  centers: readonly number[],
  width: number,
): number {
  let size = fs;
  const last: [number?, number?] = [];
  deltas.forEach((d, c) => {
    if (d == null) return;
    const wide = textWidth(texts[c], 1, true);
    size = Math.min(size, (2 * Math.min(centers[c], width - centers[c])) / wide);
    const side = d >= 0 ? 0 : 1;
    const p = last[side];
    if (p !== undefined)
      size = Math.min(size, (centers[c] - centers[p]) / ((textWidth(texts[p], 1, true) + wide) / 2 + DELTA_AIR));
    last[side] = c;
  });
  return size >= Math.min(fs, MIN_LABEL_FS) ? size : 0;
}

/**
 * The tier itself, drawn in the `bandH` the frame reserved under the plot
 * (`computeFrame`'s `varianceH`). Vertical only; the caller gates it.
 */
export function varianceNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  fmt: NumberFormat,
  variance: NonNullable<Decorations["variance"]>,
  frame: Frame,
  bandH: number,
  cols: { centers: number[]; slotLen: number; colThick: number },
  held = 0,
): SceneNode[] {
  const { mode = "absolute", goodIsUp = true } = variance;
  const { centers, slotLen, colThick } = cols;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const deltas = varianceDeltas(cfg, variance);
  const maxAbs = maxOf(
    deltas.filter((d): d is number => d != null).map((d) => Math.abs(d)),
    0,
  );
  const bandTop = frame.y + frame.h;
  const zeroY = bandTop + bandH * 0.5;
  const halfH = bandH * 0.24; // leaves room for the delta label at the bar tip
  const scale = maxAbs > 0 ? halfH / maxAbs : 0;
  nodes.push({
    kind: "line",
    x1: frame.x,
    y1: zeroY,
    x2: frame.x + frame.w,
    y2: zeroY,
    stroke: style.axis,
    strokeWidth: 1,
    name: "variance-zero",
  });
  const authored = authoredDecimals(cfg.numberFormat);
  const texts = deltas.map((d) => (d == null ? "" : deltaText(d, mode, authored, fmt, cfg)));
  const labelFs = deltaFontSize(deltas, texts, fs * 0.85, centers, cfg.width);
  deltas.forEach((d, c) => {
    checkNodeBudget(held + nodes.length, nodes);
    if (d == null) return;
    const favorable = goodIsUp ? d >= 0 : d <= 0;
    const color = d === 0 ? style.mutedText : favorable ? VARIANCE_GOOD : style.negative;
    const barLen = Math.abs(d) * scale;
    const barW = Math.min(colThick, slotLen * 0.5);
    const up = d >= 0;
    const barY = up ? zeroY - barLen : zeroY;
    nodes.push({
      kind: "rect",
      x: centers[c] - barW / 2,
      y: barY,
      w: barW,
      h: barLen,
      fill: color,
      name: `variance-bar-${c}`,
    });
    if (!labelFs) return;
    nodes.push({
      kind: "text",
      x: centers[c] - slotLen / 2,
      y: up ? barY - fs * 1.05 : barY + barLen + 1,
      w: slotLen,
      h: fs * 1.05,
      text: texts[c],
      fontSize: labelFs,
      bold: true,
      color,
      align: "center",
      valign: up ? "bottom" : "top",
      name: `variance-label-${c}`,
    });
  });
  return nodes;
}
