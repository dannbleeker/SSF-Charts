/**
 * The IBCS variance tier of the column family: a strip below the columns showing an
 * actual series' deviation from a reference (plan / previous year) as signed bars
 * from a zero line. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import type { SceneNode } from "../scene";
import { authoredDecimals, formatNumber, formatPercent, shareDecimals } from "../format";
import { maxOf } from "../agg";
import { checkNodeBudget } from "../node-budget";
import type { Frame } from "./frame";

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
    return mode === "percent" ? (r !== 0 ? ((a - r) / Math.abs(r)) * 100 : null) : a - r;
  });
}

/** `decimals`, or as many more (to three) as a delta needs not to read as zero beside its own bar; a delta still zero then (0.1 + 0.2 - 0.3) keeps `decimals`. */
function showing(d: number, decimals: number | "auto"): number {
  const own = decimals === "auto" ? 0 : decimals;
  // A delta is not a part of 100, so what `shareDecimals` does near the whole is not for it.
  const n = shareDecimals(Math.min(Math.abs(d), 50) / 100, own);
  return Number(d.toFixed(n)) === 0 ? own : n;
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
    // The SIGN IS THIS LABEL'S OWN, so the chart's `forceSign` is switched off
    // for the number: `fmt` carries it, `formatNumber` adds a "+" of its own to
    // a positive value, and the two met as "++20" (and "++20€m" with a suffix).
    // A signed delta is exactly where an author turns `forceSign` on. It also
    // keeps the "+0" a zero delta has always printed, which `forceSign` alone
    // would have turned into "0".
    //
    // Percent mode goes through `formatPercent` with the chart's locale and
    // its authored decimals (whole percent by default), as every other percent
    // label in the engine does. It was built by hand as `${Math.round(d)}%`, so a
    // German chart printed "+5%" beside its own CAGR's "+7,8 % p.a." and a
    // small unfavourable delta printed "0%" under a red bar whatever the
    // decimals said. Its sign stays this label's own, as above.
    const sign = d >= 0 ? "+" : "";
    const text =
      sign +
      (mode === "percent"
        ? formatPercent(d / 100, authored ?? showing(d, 0), false, cfg.numberFormat?.locale)
        : formatNumber(d, { ...fmt, decimals: authored ?? showing(d, fmt.decimals), forceSign: false }));
    nodes.push({
      kind: "text",
      x: centers[c] - slotLen / 2,
      y: up ? barY - fs * 1.05 : barY + barLen + 1,
      w: slotLen,
      h: fs * 1.05,
      text,
      fontSize: fs * 0.85,
      bold: true,
      color,
      align: "center",
      valign: up ? "bottom" : "top",
      name: `variance-label-${c}`,
    });
  });
  return nodes;
}
