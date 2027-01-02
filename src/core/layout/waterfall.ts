import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { contrastInk, cutLabel, extraLinesHeight, lineCount, textWidth, type SceneNode, inkLines } from "../scene";
import { tightBox } from "../collide";
import { authoredDecimals, resolveFormat, labelNumber, segmentLabel, tickStepFloor } from "../format";
import { maxOf, minOf, pushAll, settle, settledSum } from "../agg";
import { besideBar } from "../beside-bar";
import { seriesColor } from "../style";
import {
  MIN_LABEL_FS,
  titleInkBottom,
  aboveMarkFontSize,
  bandFontSize,
  baselineNode,
  placeBreakMarker,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  horizontalLegendFits,
  legendRowCount,
  legendSeriesIndexes,
  seriesLegendLabels,
  sidewaysLegendX,
  titleHeight,
  valueScale,
  type Frame,
  type ValueScale,
  printedSeriesName,
} from "./frame";
import { horizontalChrome, sidewaysBaselineNode } from "./column-chrome";
import { columnHasData } from "./totals";
import { legendRow } from "./column-legend";
import type { LayoutResult } from "./column";
import { checkNodeBudget } from "../node-budget";

/**
 * Waterfall: deltas build a running total; categories marked as totals ("e" cells in the datasheet) draw a full bar
 * from the baseline to the running total. Dashed connectors join consecutive bar tops.
 *
 * Stacked waterfall: with several series, each column stacks its per-series contributions from the incoming level and
 * the running total moves by the column sum. Set cfg.horizontal for the rotated (bar) variant.
 */
export interface Seg {
  series: number;
  from: number;
  to: number;
  value: number;
}
export interface Bar {
  segs: Seg[];
  isTotal: boolean;
  value: number;
  level: number;
}

/** Category → the chain column its detail group decomposes: a column before it. A group of anything else has no parent to decompose. */
export function detailParents(cfg: ChartConfig): Map<number, number> {
  const map = new Map<number, number>();
  for (const g of cfg.waterfall?.detailGroups ?? []) {
    for (const i of g.indices) {
      if (Number.isInteger(g.of) && g.of >= 0 && g.of < i) map.set(i, g.of);
      else map.delete(i);
    }
  }
  return map;
}

/**
 * One column's parts, from the level the column starts at, stacked as a stacked column stacks them: the positive
 * parts up from `start`, the negative parts down from it. The level the column leaves is the same either way.
 * `peak` is the highest the bridge has been, which is the size of what its level is a sum of.
 */
function stackColumn(
  cfg: ChartConfig,
  c: number,
  nSeries: number,
  start: number,
  peak: number,
): { segs: Seg[]; end: number } {
  const segs: Seg[] = [];
  let up = start;
  let down = start;
  const add = (level: number, v: number) => settle(level + v, Math.max(peak, Math.abs(level), Math.abs(v)));
  for (let si = 0; si < nSeries; si++) {
    const v = cfg.data.series[si]?.values[c];
    if (v == null || v === 0) continue;
    if (v > 0) {
      segs.push({ series: si, from: up, to: add(up, v), value: v });
      up = add(up, v);
    } else {
      segs.push({ series: si, from: down, to: add(down, v), value: v });
      down = add(down, v);
    }
  }
  return { segs, end: add(up + down, -start) };
}

/**
 * The total column that OPENS the bridge, or -1: the first total with nothing drawn before it (blank, zero and spacer columns draw
 * nothing). It sums nothing, so a value typed there is the opening level. The pane asks this too, so both keep the same column's value.
 */
export function openingTotal(cfg: ChartConfig): number {
  const totals = new Set(cfg.waterfall?.totalIndices ?? []);
  const spacers = new Set(cfg.waterfall?.spacerIndices ?? []);
  const detailOf = detailParents(cfg);
  for (let c = 0; c < cfg.data.categories.length; c++) {
    if (spacers.has(c)) continue;
    if (totals.has(c) && !detailOf.has(c)) return c;
    if (cfg.data.series.some((s) => s.values[c])) return -1;
  }
  return -1;
}

/**
 * Walk the bridge: one bar per category, each carrying its stacked segments and the running level it leaves behind.
 * The single source of truth for what a waterfall draws: anything that needs to know how high a waterfall reaches
 * calls this.
 */
export function waterfallChain(cfg: ChartConfig): Bar[] {
  const { data } = cfg;
  const n = data.categories.length;
  const nSeries = Math.max(1, data.series.length);
  const totalSet = new Set(cfg.waterfall?.totalIndices ?? []);
  const spacerSet = new Set(cfg.waterfall?.spacerIndices ?? []);
  const detailOf = detailParents(cfg);
  const opens = openingTotal(cfg);
  const bars: Bar[] = [];
  /** Where each "of which" group stands: kept per group, since a gap or an ordinary step may stand between its parts. */
  const reached = new Map<number, number>();
  let running = 0;
  let peak = 0;
  for (let c = 0; c < n; c++) {
    if (spacerSet.has(c)) {
      // Blank grouping gap: no bar, running total carries across unchanged.
      bars.push({ segs: [], isTotal: false, value: 0, level: running });
      continue;
    }
    const parent = detailOf.get(c);
    if (parent != null) {
      // "Of which": decompose the parent's delta as a sub-bridge rising from the parent's own base. Off the chain:
      // `running` is untouched, like a total, so every downstream total stays correct whatever these add up to.
      const p = bars[parent];
      const base = p.isTotal ? 0 : p.level - p.value;
      // Chain within the group: pick up where the previous detail left off.
      const from = reached.get(parent) ?? base;
      const { segs, end } = stackColumn(cfg, c, nSeries, from, peak);
      reached.set(parent, end);
      bars.push({ segs, isTotal: false, value: end - from, level: end });
      continue;
    }
    if (totalSet.has(c)) {
      const opening = c === opens ? stackColumn(cfg, c, nSeries, 0, 0).end : 0;
      if (opening !== 0) running = opening;
      peak = Math.max(peak, Math.abs(running));
      bars.push({
        segs: [{ series: 0, from: 0, to: running, value: running }],
        isTotal: true,
        value: running,
        level: running,
      });
      continue;
    }
    const { segs, end } = stackColumn(cfg, c, nSeries, running, peak);
    bars.push({ segs, isTotal: false, value: end - running, level: end });
    running = end;
    peak = Math.max(peak, Math.abs(end));
  }
  return bars;
}

/** The value range a waterfall's bars actually occupy. */
export function waterfallExtent(cfg: ChartConfig): { min: number; max: number } {
  const vals = waterfallChain(cfg).flatMap((b) => [b.level, ...b.segs.flatMap((s) => [s.from, s.to])]);
  return { min: minOf(vals, 0), max: maxOf(vals, 0) };
}

/**
 * The font and box of a sideways value label that does not fit inside its bar and is drawn beside it (`besideBar`). Never cut: a
 * truncated number reads as a different, plausible one. Where the row has no room at all the label keeps its size to the right of the
 * bar, and the chart's frame clip (`clipTextToFrame`) decides what is left of it.
 */
function sideLabelFit(
  d: WaterfallDraw,
  c: number,
  r: Rect,
  [label, bold]: [string, boolean],
  labelFs: number,
): { x: number; fs: number; w: number; left: boolean } {
  // Whole points: the caller clips to `w - 2`, and `(width + 2) - 2` is not always `width` in floating point, so a box
  // sized to the exact width could cut a character.
  const need = (f: number) => Math.ceil(textWidth(label, f, bold)) + 2;
  const floor = d.fs * 4;
  const lane = { lines: linesThrough(d, c).map((q) => d.frame.x + q), from: d.frame.x, to: d.cfg.width };
  const spot = besideBar([r.x, r.x + r.w], lane, labelFs, need);
  if (!spot) return { x: r.x + r.w + 2, fs: labelFs, w: floor, left: false };
  const w = need(spot.fontSize);
  // On the right the box is the usual one where the row has it: the text starts at its left end either way.
  const roomy = !spot.before && spot.at + floor <= d.cfg.width;
  return { x: spot.at, fs: spot.fontSize, w: roomy ? Math.max(floor, w) : w, left: spot.before };
}

/**
 * What the bars of a waterfall are drawn against: the plot, the category slots along
 * one axis and the value map along the other. Built once by `layoutWaterfall` and read by
 * everything that draws a bar, a label, a connector or a bridge.
 */
interface WaterfallDraw {
  cfg: ChartConfig;
  style: ChartStyle;
  /** Horizontal (bar) variant: categories down y, values along x. */
  H: boolean;
  /** Several series: each column stacks their contributions. */
  stacked: boolean;
  frame: Frame;
  /** The foot of the title, or of the series names under it. */
  top: number;
  /** Centre of each category slot, along the category axis. */
  centers: number[];
  slotLen: number;
  colThick: number;
  fs: number;
  /** Value to a distance along the value axis from the frame edge, clamped to the plot. */
  qOf: (v: number) => number;
  /** The size every value label is drawn at, or 0 where the row is too thin for one. */
  labelFs: number;
  /** The text a segment is labelled with — shared so the fit sees it too. */
  labelFor: (isTotal: boolean, c: number, value: number, series?: number) => { text: string; number?: string };
  /**
   * Whether a bar carries its value label: deltas by `decorations.segmentLabels`; the total bars by
   * `decorations.totals` (the opening bar counts as one) where it is set (`false` hides them, `true` shows them even with
   * segment labels off) and by `segmentLabels` where it is not.
   */
  showLabel: (isTotal: boolean, c: number) => boolean;
  bars: Bar[];
  /** The bars that break down another, each with the one it is of. */
  detailOf: Map<number, number>;
  nodes: SceneNode[];
}

/** The rectangle a bar occupies between two values, at a position along the category axis. */
function barRect(d: WaterfallDraw, catPos: number, v0: number, v1: number) {
  const { H, frame, colThick, qOf } = d;
  const q0 = Math.min(qOf(v0), qOf(v1));
  const q1 = Math.max(qOf(v0), qOf(v1));
  return H
    ? { x: frame.x + q0, y: catPos - colThick / 2, w: Math.max(0.5, q1 - q0), h: colThick }
    : { x: catPos - colThick / 2, y: frame.y + frame.h - q1, w: colThick, h: Math.max(0.5, q1 - q0) };
}

/**
 * One size for every value label that is shown, bounded by the box each is drawn in. Upright the labels sit in a box centred on the
 * bar, `colThick + 12` wide and capped at the slot so neighbours ABUT, and each label is clipped to it, so the bound is
 * that BOX, not the slot: a fit and a clamp that disagree are resolved by the clamp, which is what the reader sees.
 * (Widening the box instead would leave the part past the bar in the contrast ink, white on a white slide.)
 * Horizontal they are centred on their row in a box `fs * 1.5` tall, so the bound is the row pitch.
 *
 * Shrunk together so a row of labels reads at one size, then LEFT OUT for the number no floor can fit: a cut number is
 * worse than a missing one.
 */
function waterfallLabelFs(
  d: Pick<WaterfallDraw, "H" | "fs" | "slotLen" | "colThick" | "labelFor" | "showLabel">,
  bars: Bar[],
): number {
  const { H, fs, slotLen, colThick, labelFor } = d;
  if (H) return bandFontSize(fs, slotLen, 1.5);
  const labelRoom = Math.max(1, Math.min(colThick + 12, slotLen) - 2);
  // A total is drawn bold, so it is measured bold.
  const labels = bars.flatMap((b, c) =>
    d.showLabel(b.isTotal, c)
      ? b.segs.map((seg) => ({ l: labelFor(b.isTotal, c, seg.value, seg.series).text, bold: b.isTotal }))
      : [],
  );
  let f = fs;
  while (f > MIN_LABEL_FS && labels.some((x) => textWidth(x.l, f, x.bold) > labelRoom))
    f = Math.max(MIN_LABEL_FS, f - 0.5);
  return f;
}

type Rect = { x: number; y: number; w: number; h: number };

/** The lines that run through a column's own place, along the value axis: the zero line, and the rule over a group of details. */
function linesThrough(d: WaterfallDraw, c: number): number[] {
  const parent = d.detailOf.get(c);
  return [d.qOf(0), ...(parent != null ? [d.qOf(d.bars[parent].level)] : [])];
}

/**
 * A step that crosses zero has the baseline through the middle of its bar, where its number is centred, and the line
 * strikes it. The number moves into the larger side of the bar where it fits there; null where neither does, and inside
 * the bar it would be struck.
 */
function offZeroLine(d: WaterfallDraw, r: Rect, label: string, labelFs: number): Rect | null {
  const { H, frame, qOf } = d;
  const z = H ? frame.x + qOf(0) : frame.y + frame.h - qOf(0);
  const [p, len] = H ? [r.x, r.w] : [r.y, r.h];
  const tw = textWidth(label, labelFs);
  if (z <= p || z >= p + len || Math.abs(z - (p + len / 2)) >= (H ? tw / 2 + 1 : labelFs * 0.5)) return r;
  const [q0, q1] = z - p >= p + len - z ? [p, z] : [z, p + len];
  if (q1 - q0 < (H ? tw + 6 : labelFs * (0.25 + inkLines(label)))) return null;
  return H ? { ...r, x: q0, w: q1 - q0 } : { ...r, y: q0, h: q1 - q0 };
}

/** Whether a label of `label`'s lines, set at `f`, stays inside the bar `r`. */
function fitsInBar(d: WaterfallDraw, r: Rect, label: string, bold: boolean, f: number): boolean {
  const wide = textWidth(label, f, bold);
  // Upright it has to fit the bar's width too: what runs past the bar is in the bar's ink, white on a white slide.
  return d.H
    ? r.w >= wide + 2 && (inkLines(label) === 1 || r.h >= f * inkLines(label))
    : r.h >= f * (0.25 + inkLines(label)) && wide <= r.w;
}

/** The largest size from `from` down to the smallest legible one at which the label stays inside its bar, or 0. */
function inBarFs(d: WaterfallDraw, r: Rect, label: string, bold: boolean, from: number): number {
  for (let f = from; f >= MIN_LABEL_FS; f -= 0.5) if (fitsInBar(d, r, label, bold, f)) return f;
  return 0;
}

/** The size at which a stacked segment's number is no wider than its bar, where it then fits; 0 where it does not. */
function narrowedFs(d: WaterfallDraw, r: Rect, label: string, from: number): number {
  let f = from;
  if (!d.H) while (f > MIN_LABEL_FS && textWidth(label, f) > r.w) f -= 0.5;
  return fitsInBar(d, r, label, false, f) ? f : 0;
}

/** Where a label that does not fit inside its bar goes: beside it (sideways) or above it (upright), and at what size. */
function outsideLabel(d: WaterfallDraw, c: number, r: Rect, [label, bold]: [string, boolean]) {
  const { H, slotLen, labelFs } = d;
  // Sideways, a label that cannot sit inside its bar sits beside it in the room the row has left.
  const side = H ? sideLabelFit(d, c, r, [label, bold], labelFs) : null;
  // Upright, the box is centred on the bar and capped at the slot, so adjacent boxes ABUT instead of overlapping.
  const boxW = side ? side.w : H ? r.w + 12 : Math.min(r.w + 12, slotLen);
  // Beside its bar a label of two lines has that many lines of its row.
  // A row with no room for all the lines carries no label (one line keeps the size it had).
  const rowFs = bandFontSize(labelFs, slotLen, 0.5 + inkLines(label)) || (inkLines(label) === 1 ? labelFs : 0);
  // A label above a bar that reaches the top of the plot has only the chart's edge there: fitted to the band the bar
  // leaves, and dropped where that cannot carry a readable number.
  const fs = H ? Math.min(side?.fs ?? labelFs, rowFs) : aboveMarkFontSize(labelFs, r.y, d.top, 0.45 + inkLines(label));
  // Left out, not cut, where even the smallest legible size does not fit the box.
  const shown = fs > 0 && (H || textWidth(label, fs, bold) <= Math.max(1, boxW - 2));
  return { fs: shown ? fs : 0, side, boxW };
}

/**
 * The value label of one segment, or null where it is left out: inside its bar where it
 * fits, otherwise beside it (sideways) or above it (upright). Where inside is the larger
 * of the two, or the only one, the label is made smaller to fit the bar.
 */
function segmentLabelNode(d: WaterfallDraw, b: Bar, c: number, seg: Seg, r0: Rect, fill: string): SceneNode | null {
  const { style, H, stacked, centers } = d;
  const { text: label, number } = d.labelFor(b.isTotal, c, seg.value, seg.series);
  // An empty `labelContent` list prints nothing. `labelFs` is 0 when the row is too thin for a legible label, which
  // keeps a zero-size font (rejected by OOXML) out.
  if (!label || !(d.labelFs > 0)) return null;
  let labelFs = d.labelFs;
  const clear = (f: number) => offZeroLine(d, r0, label, f) !== null;
  let fits = fitsInBar(d, r0, label, b.isTotal, labelFs);
  // A segment of a stacked bar has nowhere but its own place for its number. It is made smaller for the bar's width
  // alone: one too low for its number is left without, rather than given a smaller one than its neighbours.
  const segment = stacked && !b.isTotal;
  const out = fits || segment ? null : outsideLabel(d, c, r0, [label, b.isTotal]);
  if (!fits) {
    const within = segment ? narrowedFs(d, r0, label, labelFs) : inBarFs(d, r0, label, b.isTotal, labelFs);
    // A bar that stands in the title's band has no room for it there either.
    const underTitle = H || r0.y + r0.h / 2 - within * 0.6 >= d.top;
    // Making a number smaller to stand in its bar never trades a place outside for one the zero line strikes.
    if (within > (out?.fs ?? 0) && underTitle && (!out?.fs || clear(within))) [labelFs, fits] = [within, true];
    else if (!out?.fs) return null;
  }
  const r = (fits && offZeroLine(d, r0, label, labelFs)) || r0;
  const side = fits ? null : out!.side;
  const boxW = fits ? (H ? r.w + 12 : Math.min(r.w + 12, d.slotLen)) : out!.boxW;
  const fs = fits ? labelFs : out!.fs;
  return {
    kind: "text",
    x: side ? side.x : H ? r.x - 6 : centers[c] - boxW / 2,
    // Above a bar the further lines of a label stand above the first, not through the bar.
    y: fits || H ? r.y + r.h / 2 - fs * 0.75 : r.y - fs * 1.45 - extraLinesHeight(lineCount(label), fs),
    w: boxW,
    // Above a bar the box grows upwards by the further lines with it, so the last line stays just over the bar.
    h: fs * 1.5 + (fits || H ? 0 : extraLinesHeight(lineCount(label), fs)),
    text: cutLabel(label, number, fs, b.isTotal, Math.max(1, boxW - 2)),
    number,
    fontSize: fs,
    color: fits ? contrastInk(fill, style.background) : style.text,
    bold: b.isTotal,
    align: side ? (side.left ? "right" : "left") : "center",
    valign: "middle",
    name: `label-${c}${stacked && !b.isTotal ? `-s${seg.series}` : ""}`,
  };
}

/**
 * Draws column `c`'s segments and their labels. Returns how far the column reaches
 * along the value axis, from the frame's edge.
 */
function drawBar(d: WaterfallDraw, b: Bar, c: number): number {
  const { style, cfg, stacked, centers, qOf, nodes } = d;
  let topQ = 0;
  for (const seg of b.segs) {
    const r = barRect(d, centers[c], seg.from, seg.to);
    topQ = Math.max(topQ, qOf(Math.max(seg.from, seg.to)));
    const fill = b.isTotal
      ? style.neutral
      : stacked
        ? seriesColor(style, seg.series, cfg.data.series[seg.series]?.color)
        : seg.value >= 0
          ? seriesColor(style, 0, cfg.data.series[0]?.color)
          : style.negative;
    nodes.push({
      kind: "rect",
      ...r,
      fill,
      stroke: stacked ? style.background : undefined,
      strokeWidth: stacked ? 0.75 : 0,
      name: `bar-${c}${stacked && !b.isTotal ? `-s${seg.series}` : ""}`,
    });
    const label = d.showLabel(b.isTotal, c) ? segmentLabelNode(d, b, c, seg, r, fill) : null;
    if (label) nodes.push(label);
  }
  return topQ;
}

/**
 * A dashed rule at value `level`, running along the category axis from `from` to `to`:
 * the connector between two bars, and the bridge across a spacer.
 */
function levelRuleNode(d: WaterfallDraw, level: number, from: number, to: number, name: string): SceneNode {
  const { H, frame, qOf, style } = d;
  const levelQ = qOf(level);
  const x = frame.x + levelQ;
  const y = frame.y + frame.h - levelQ;
  return {
    kind: "line",
    x1: H ? x : from,
    y1: H ? from : y,
    x2: H ? x : to,
    y2: H ? to : y,
    stroke: style.mutedText,
    strokeWidth: 0.75,
    dash: [1.5, 1.5],
    name,
  };
}

/** The next column the chain actually flows to, stepping over any details. */
function nextChainColumn(detailOf: Map<number, number>, n: number, from: number): number {
  let j = from + 1;
  while (j < n && detailOf.has(j)) j++;
  return j;
}

/**
 * The rules that carry the running level past column `c`: the bridge across a spacer
 * slot, and the connector from this column's outgoing level to the next bar.
 */
function levelRules(
  d: WaterfallDraw,
  b: Bar,
  c: number,
  chain: { detailOf: Map<number, number>; spacerSet: Set<number>; n: number },
): SceneNode[] {
  const { centers, colThick } = d;
  const out: SceneNode[] = [];
  // A slot with no bar (a spacer, a step of zero, a blank): bridge the connector across it, so the dashed line reads as
  // continuous. A detail column has no line to carry.
  if (b.segs.length === 0 && !chain.detailOf.has(c) && c > 0) {
    const bridge = `${chain.spacerSet.has(c) ? "spacer" : "empty"}-bridge-${c}`;
    out.push(levelRuleNode(d, b.level, centers[c] - colThick / 2, centers[c] + colThick / 2, bridge));
  }

  // Dashed connector from this column's outgoing level to the next bar. A detail column draws none (the chain flows
  // past the group), and its parent's connector reaches over the group to the next chain column, which tells the
  // reader the group is a decomposition and not more of the walk.
  const isDetail = chain.detailOf.has(c);
  const to = isDetail ? -1 : nextChainColumn(chain.detailOf, chain.n, c);
  if (!isDetail && to > c && to < chain.n)
    out.push(levelRuleNode(d, b.level, centers[c] + colThick / 2, centers[to] - colThick / 2, `connector-${c}`));
  return out;
}

/**
 * The zero line, or the rule over a detail group, runs through a number that stands over a bar just under it: that number goes to the
 * line's other side, where the chart has the room, else under its bar. (Sideways the number is placed clear of both, by `besideBar`.)
 */
function clearLinesOver(d: WaterfallDraw): void {
  const { nodes, top, frame } = d;
  const bars = new Map(nodes.flatMap((n) => (n.kind === "rect" ? [[n.name ?? "", n] as const] : [])));
  for (const label of nodes) {
    const at = label.kind === "text" ? /^label-(\d+)$/.exec(label.name ?? "") : null;
    if (label.kind !== "text" || !at) continue;
    const c = Number(at[1]);
    const bar = bars.get(`bar-${c}`);
    // A number inside its bar has the bar behind it, over the line.
    if (!bar || label.y + label.h / 2 > bar.y) continue;
    const ys = linesThrough(d, c).map((q) => frame.y + frame.h - q);
    for (const y of ys.sort((p, q) => q - p)) {
      const ink = tightBox(label);
      if (y > ink.y && y < ink.y + ink.h && y - 1.5 - ink.h >= top) label.y += y - 1.5 - ink.y - ink.h;
    }
    const ink = tightBox(label);
    const under = bar.y + bar.h + 1.5;
    const strikes = (at: number) => ys.some((y) => y > at && y < at + ink.h);
    if (strikes(ink.y) && !strikes(under) && under + ink.h <= frame.y + frame.h) label.y += under - ink.y;
  }
}

/**
 * The plot's frame, and the series names its legend row carries (none when it has none or no room).
 * A stacked bridge names its series in a row on top; the total bars are one neutral colour and need no entry.
 * One series, or a Target (taken out of `data` before this), has nothing to tell apart.
 */
function waterfallFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  scaleOf: (f: Frame) => ValueScale,
): { frame: Frame; legendNames: string[]; legendFoot?: number } {
  const H = !!cfg.horizontal;
  const fs = style.fontSize;
  const names = decor.seriesLabels ? seriesLegendLabels(cfg) : [];
  const roomSideways = H && names.length > 1 && horizontalLegendFits(cfg, style, decor);
  const frame = H
    ? computeFrameHorizontal(cfg, style, { ...decor, seriesLabels: roomSideways })
    : computeFrame(cfg, style, { ...decor, seriesLabels: false }, [], scaleOf).frame;
  if (H) return { frame, legendNames: roomSideways ? names : [] };
  // Upright, the rows are taken off the top of the plot, and only while they leave it most of its height.
  const rows = legendRowCount(names, fs, sidewaysLegendX(cfg, style, frame.x), cfg.width - 4) * fs * 1.6;
  const band = rows + 4;
  if (names.length < 2 || band > frame.h / 3) return { frame, legendNames: [] };
  const legendFoot = titleHeight(cfg, style) + 2 + rows;
  return { frame: { ...frame, y: frame.y + band, h: frame.h - band }, legendNames: names, legendFoot };
}

/** The legend row of `waterfallFrame`'s names, each keyed with the colour its series' segments are drawn in. */
function legendNodes(cfg: ChartConfig, style: ChartStyle, frame: Frame, names: string[]): SceneNode[] {
  const kept = legendSeriesIndexes(cfg);
  return names.length
    ? legendRow(cfg, style, sidewaysLegendX(cfg, style, frame.x), titleHeight(cfg, style) + 2, {
        maxX: cfg.width - 4,
        entries: names.map((label, k) => ({
          label,
          color: seriesColor(style, kept[k], cfg.data.series[kept[k]].color),
          name: `legend-${kept[k]}`,
        })),
      })
    : [];
}

/** The numbers of the bars: the changes, and the totals worked out from them. */
export const waterfallNumbers = (cfg: ChartConfig, bars = waterfallChain(cfg)): number[] =>
  bars.flatMap((b) => b.segs.map((s) => s.value));

/**
 * What each segment's label says, from `decorations.labelContent`: value (the default), percent (of the opening bar), series, category.
 * Each keeps its own sign where the bridge opens on a loss, so they add up: -100%, a gain of 20%, a total of -80%.
 */
function segmentLabels(
  cfg: ChartConfig,
  decor: Decorations,
  bars: Bar[],
  openingBar: number,
  fmt: ReturnType<typeof waterfallFormat>,
): WaterfallDraw["labelFor"] {
  const { data } = cfg;
  const opening = openingBar < 0 ? 0 : settledSum(bars[openingBar].segs.map((seg) => seg.value));
  const parts = decor.labelContent ?? ["value"];
  return (isTotal, c, value, series = 0) => {
    // A total of a stacked waterfall is no one series'.
    const mine = isTotal && data.series.length > 1 ? undefined : data.series[series];
    const cell = {
      value,
      fraction: opening ? value / Math.abs(opening) : null,
      series: mine ? printedSeriesName(mine) : "",
      category: data.categories[c] ?? "",
      fmt: {
        ...fmt,
        // Base columns (the opening column and explicit totals) get unsigned
        // labels throughout; every other column is a delta and keeps its sign.
        forceSign: !isTotal && c !== openingBar && (cfg.numberFormat?.forceSign ?? true),
      },
      percentDecimals: authoredDecimals(cfg.numberFormat),
    };
    return { text: segmentLabel(parts, cell), number: labelNumber(parts, cell) || undefined };
  };
}

/** How the bars' numbers are written, and the gaps to their targets. */
export const waterfallFormat = (cfg: ChartConfig, bars = waterfallChain(cfg)): NumberFormat =>
  resolveFormat(waterfallNumbers(cfg, bars), cfg.numberFormat);

export function layoutWaterfall(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const H = !!cfg.horizontal;
  const bars = waterfallChain(cfg);

  const allLevels = bars.flatMap((b) => b.segs.flatMap((s) => [s.from, s.to]));
  const hi = maxOf(allLevels, 0);
  const lo = minOf(allLevels, 0);
  const fmt = waterfallFormat(cfg, bars);

  // A function of the frame, because the value-axis column is sized from the ticks it prints.
  const scaleOf = (f: Frame) =>
    valueScale(
      f,
      lo,
      hi,
      cfg.scale,
      H ? undefined : cfg.axisBreak,
      undefined,
      undefined,
      tickStepFloor(cfg.numberFormat),
    );
  const { frame, legendNames, legendFoot } = waterfallFrame(cfg, style, decor, scaleOf);
  const scale = scaleOf(frame);

  // Category slots along x (vertical) or y (horizontal); value axis the other way.
  const catStart = H ? frame.y : frame.x;
  const catLen = H ? frame.h : frame.w;
  const slotLen = catLen / Math.max(1, n);
  const colThick = slotLen * (2 / 3);
  const centers = Array.from({ length: n }, (_, i) => catStart + slotLen * (i + 0.5));
  const valLen = H ? frame.w : frame.h;
  // Clamped on both branches, as in column.ts: the vertical one inherits `toY`'s clip; the horizontal one is its own
  // linear map, so a manual scale narrower than the data would extrapolate off the slide.
  const qOf = H
    ? (v: number) => Math.max(0, Math.min(valLen, ((v - scale.min) / (scale.max - scale.min || 1)) * valLen))
    : (v: number) => frame.y + frame.h - scale.toY(v);

  const nodes: SceneNode[] = H
    ? horizontalChrome(cfg, style, { ...decor, seriesLabels: false }, frame, centers, scale, qOf)
    : chromeNodes(cfg, style, decor, frame, centers, scale);
  pushAll(nodes, legendNodes(cfg, style, frame, legendNames));
  const zeroQ = qOf(0);
  const y0 = H ? frame.x + zeroQ : frame.y + frame.h - zeroQ;
  // The opening column rises from the zero baseline, so it reads as a LEVEL and takes an unsigned label, but only it:
  // gating on `from === 0` would misread a mid-chain delta whose incoming running total is zero.
  const openingBar = bars.findIndex((b) => b.segs.length > 0);
  const draw: WaterfallDraw = {
    cfg,
    style,
    H,
    stacked: data.series.length > 1,
    frame,
    top: legendFoot ?? titleInkBottom(cfg, style),
    centers,
    slotLen,
    colThick,
    fs: style.fontSize,
    qOf,
    labelFs: 0,
    // The opening column is a base column like a total, and is read as one.
    showLabel: (isTotal, c) =>
      isTotal || c === openingBar ? (cfg.decorations?.totals ?? decor.segmentLabels) : decor.segmentLabels,
    labelFor: segmentLabels(cfg, decor, bars, openingBar, fmt),
    bars,
    detailOf: detailParents(cfg),
    nodes,
  };
  draw.labelFs = waterfallLabelFs(draw, bars);

  const chain = { detailOf: draw.detailOf, spacerSet: new Set(cfg.waterfall?.spacerIndices ?? []), n };
  const columnTop: number[] = [];
  const drawStart = nodes.length;
  bars.forEach((b, c) => {
    checkNodeBudget(nodes.length, nodes);
    let topQ = drawBar(draw, b, c);
    // A slot with no bar stands at the level its bridge carries (see `levelRules`), and before the bridge starts at zero.
    // An empty "of which" column has no bridge of its own and still sits where its group stands.
    if (!b.segs.length) topQ = openingBar >= 0 && c > openingBar ? qOf(b.level) : zeroQ;
    columnTop.push(H ? frame.x + topQ : frame.y + frame.h - topQ);
    // Before the first bar there is no level to carry on.
    if (openingBar >= 0 && c >= openingBar) pushAll(nodes, levelRules(draw, b, c, chain));
  });

  if (!H) clearLinesOver(draw);
  if (!H) {
    const linesAt = (c: number) => linesThrough(draw, c).map((q) => frame.y + frame.h - q);
    placeBreakMarker(nodes, drawStart, frame, scale, style, cfg.width, linesAt);
  }
  nodes.push(H ? sidewaysBaselineNode(frame, y0, style) : baselineNode(frame, y0, style));

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => colThick),
      columnTop,
      columnValue: bars.map((b) => (b.isTotal ? b.value : b.level)),
      // A spacer is a gap and an empty step was never filled in: neither is measured. A detail column is a part of
      // another, not a number of its own for a mean.
      columnHasData: bars.map((b, c) => !chain.spacerSet.has(c) && (b.isTotal || columnHasData(data.series, c))),
      partOfAnother: bars.map((_, c) => chain.detailOf.has(c)),
      baselineY: y0,
      legendFoot,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: H ? undefined : scale.toY,
      // Published because a `Target` row is extracted whatever the orientation and needs a map to be drawn back.
      valueToX: H ? (v: number) => frame.x + qOf(v) : undefined,
    },
  };
}

/** Parse a datasheet column value for waterfalls: "e"/"=" marks a computed total. */
export function isTotalToken(raw: string): boolean {
  const t = raw.trim().toLowerCase();
  // "Σ".toLowerCase() is "σ" — compare against the lowercased form.
  return t === "e" || t === "=" || t === "σ";
}
