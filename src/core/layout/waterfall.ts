import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { tightBox } from "../collide";
import { clipToWidth } from "../elements";
import { authoredDecimals, resolveFormat, segmentLabel, tickStepFloor } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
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
import { legendRow } from "./column-legend";
import type { LayoutResult } from "./column";
import { checkNodeBudget } from "../node-budget";

/**
 * think-cell style waterfall: deltas build a running total; categories marked
 * as totals ("e" cells in the datasheet) draw a full bar from the baseline to
 * the running total. Dashed connectors join consecutive bar tops.
 *
 * Stacked waterfall: with several series, each column stacks its per-series
 * contributions from the incoming level and the running total moves by the
 * column sum. Set cfg.horizontal for the rotated (bar) variant.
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

/** Category → the chain column its detail group decomposes. */
export function detailParents(cfg: ChartConfig): Map<number, number> {
  const map = new Map<number, number>();
  for (const g of cfg.waterfall?.detailGroups ?? []) {
    for (const i of g.indices) map.set(i, g.of);
  }
  return map;
}

/**
 * One column's parts, from the level the column starts at.
 *
 * STACKED AS A STACKED COLUMN STACKS THEM: the positive parts up from `start`,
 * the negative parts down from it. Each part used to be chained from the end of
 * the one before whatever its sign, so in a column of +8 and -6 the -6 ran back
 * down over the +8, was painted on top of it, and the +8 read as about +2, its
 * label under the other. The level the column leaves is the same either way.
 */
function stackColumn(cfg: ChartConfig, c: number, nSeries: number, start: number): { segs: Seg[]; end: number } {
  const segs: Seg[] = [];
  let up = start;
  let down = start;
  for (let si = 0; si < nSeries; si++) {
    const v = cfg.data.series[si]?.values[c];
    if (v == null || v === 0) continue;
    if (v > 0) {
      segs.push({ series: si, from: up, to: up + v, value: v });
      up += v;
    } else {
      segs.push({ series: si, from: down, to: down + v, value: v });
      down += v;
    }
  }
  return { segs, end: up + down - start };
}

/**
 * Walk the bridge: one bar per category, each carrying its stacked segments and
 * the running level it leaves behind.
 *
 * The single source of truth for what a waterfall draws. It used to be inlined
 * here and re-implemented, differently, by the value extent — which walked only
 * series[0] and ignored spacers, so a stacked bridge's extent stopped at the
 * first series' total. Anything that needs to know how high a waterfall reaches
 * calls this.
 */
export function waterfallChain(cfg: ChartConfig): Bar[] {
  const { data } = cfg;
  const n = data.categories.length;
  const nSeries = Math.max(1, data.series.length);
  const totalSet = new Set(cfg.waterfall?.totalIndices ?? []);
  const spacerSet = new Set(cfg.waterfall?.spacerIndices ?? []);
  const detailOf = detailParents(cfg);
  const bars: Bar[] = [];
  let running = 0;
  for (let c = 0; c < n; c++) {
    if (spacerSet.has(c)) {
      // Blank grouping gap: no bar, running total carries across unchanged.
      bars.push({ segs: [], isTotal: false, value: 0, level: running });
      continue;
    }
    const parent = detailOf.get(c);
    if (parent != null && bars[parent]) {
      // "Of which": decompose the parent's delta as a sub-bridge rising from
      // the parent's own base, so the group reads as that column taken apart
      // rather than as more steps in the walk. Off the chain — `running` is
      // untouched, exactly like a total, so every downstream total and the
      // final one stay correct whatever these add up to.
      const p = bars[parent];
      const base = p.isTotal ? 0 : p.level - p.value;
      // Chain within the group: pick up where the previous detail left off.
      const prev = detailOf.get(c - 1) === parent ? bars[c - 1] : null;
      const from = prev ? prev.level : base;
      const { segs, end } = stackColumn(cfg, c, nSeries, from);
      bars.push({ segs, isTotal: false, value: end - from, level: end });
      continue;
    }
    if (totalSet.has(c)) {
      // Nothing is summed before the opening column, so a value typed there IS the opening level.
      const opening = bars.every((b) => !b.segs.length) ? stackColumn(cfg, c, nSeries, 0).end : 0;
      if (opening !== 0) running = opening;
      bars.push({
        segs: [{ series: 0, from: 0, to: running, value: running }],
        isTotal: true,
        value: running,
        level: running,
      });
      continue;
    }
    const { segs, end } = stackColumn(cfg, c, nSeries, running);
    bars.push({ segs, isTotal: false, value: end - running, level: end });
    running = end;
  }
  return bars;
}

/** The value range a waterfall's bars actually occupy. */
export function waterfallExtent(cfg: ChartConfig): { min: number; max: number } {
  const vals = waterfallChain(cfg).flatMap((b) => [b.level, ...b.segs.flatMap((s) => [s.from, s.to])]);
  return { min: minOf(vals, 0), max: maxOf(vals, 0) };
}

/**
 * The font and box of a sideways value label that does not fit inside its bar and
 * is drawn to the RIGHT of it, given the room the row has from there to the
 * chart's edge.
 *
 * The box was a fixed `fs * 4` — 40pt at 10pt text, whatever the chart's width —
 * and the clip applied to it cut the number to that: "+125,000" drew as
 * "+125,0…" with 115pt of empty row beside it, and a wider chart did not help
 * because the box stayed 40pt. A truncated number reads as a different, plausible
 * one ("+1,250…" reads as 1,250). The upright branch shrinks the labels to the box
 * they are drawn in and leaves out only the number no floor can fit — it fitted
 * them to the slot and cut them to a narrower box until the fit took the box's
 * width (see `labelRoom` in `layoutWaterfall`).
 *
 * So the box is as wide as the label needs and no wider than the row has, and
 * where even that is short the label SHRINKS to the room before it is clipped —
 * down to the 5pt floor the upright fit uses. `fs * 4` stays the floor of the
 * box: a label that already fits it keeps its box byte for byte.
 *
 * A bar that ends at the frame's edge leaves the row LESS than that, and there is
 * no wider box to give it. It keeps the box and the font it had, and the chart's
 * own frame clip (`clipTextToFrame`) decides what is left: a figure that fits the
 * edge is drawn as it was, and one that does not is left out, because a number
 * is never cut (see `ellipsize`) — shrinking toward a box the chart cannot hold
 * would only make the same loss smaller.
 */
function sideLabelFit(label: string, labelFs: number, fs: number, roomRight: number): { fs: number; w: number } {
  if (roomRight <= fs * 4) return { fs: labelFs, w: fs * 4 };
  // Whole points: the caller clips to `w - 2`, and `(width + 2) - 2` is not always
  // `width` in floating point, so a box sized to the label's exact width could
  // clip it by one ulp and cut a character.
  const need = (f: number) => Math.ceil(textWidth(label, f)) + 2;
  let f = labelFs;
  while (f > MIN_LABEL_FS && need(f) > roomRight) f = Math.max(MIN_LABEL_FS, f - 0.5);
  return { fs: f, w: Math.max(fs * 4, Math.min(need(f), roomRight)) };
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
  labelFor: (isTotal: boolean, c: number, value: number, series?: number) => string;
  /**
   * Whether a bar carries its value label: deltas by `decorations.segmentLabels`; the total bars by
   * `decorations.totals` (the opening bar counts as one) where it is set (`false` hides them, `true` shows them even with
   * segment labels off) and by `segmentLabels` where it is not.
   */
  showLabel: (isTotal: boolean, c: number) => boolean;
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
 * One size for every value label, bounded by the box each is drawn in.
 *
 * Upright the labels sit side by side in a box centred on the bar, `colThick +
 * 12` wide and capped at the slot so neighbours ABUT rather than bleed into each
 * other — and the label is clipped to that box. So the bound is the BOX, and it
 * was the slot: with the font fitted to the slot and the label cut to the box, a
 * label wider than the bar plus 10 and narrower than the slot minus 2 was
 * accepted by the fit and then cut anyway. "+1,400,000" is 54pt at 10pt, the
 * slot at eight columns is 59 and the box 51.5, and the chart printed
 * "+1,400,0…" — a number that reads as another — while the same eight columns at
 * 960pt printed every label whole. A fit and a clamp that disagree are resolved
 * by the clamp, which is what the reader sees, so the fit takes the clamp's
 * number. (Widening the box to the slot instead would print the label whole and
 * leave the part past the bar in the contrast ink, which is white: invisible on
 * the slide, and a number that reads as another again.)
 *
 * Horizontal they are centred on their row in a box `fs * 1.5` tall, so the
 * bound is the row PITCH, the same one the totals beside them now take.
 *
 * Shrunk together so a row of labels reads at one size rather than as a
 * ransom note, then LEFT OUT for the number no floor can fit — a cut number is
 * worse than a missing one. Last resort as everywhere else: a chart whose labels
 * already fit their box keeps `fs`.
 */
function waterfallLabelFs(
  d: Pick<WaterfallDraw, "H" | "fs" | "slotLen" | "colThick" | "labelFor">,
  bars: Bar[],
): number {
  const { H, fs, slotLen, colThick, labelFor } = d;
  if (H) return bandFontSize(fs, slotLen, 1.5);
  const labelRoom = Math.max(1, Math.min(colThick + 12, slotLen) - 2);
  // A total is drawn bold, so it is measured bold.
  const labels = bars.flatMap((b, c) =>
    b.segs.map((seg) => ({ l: labelFor(b.isTotal, c, seg.value, seg.series), bold: b.isTotal })),
  );
  let f = fs;
  while (f > MIN_LABEL_FS && labels.some((x) => textWidth(x.l, f, x.bold) > labelRoom))
    f = Math.max(MIN_LABEL_FS, f - 0.5);
  return f;
}

type Rect = { x: number; y: number; w: number; h: number };

/**
 * A step that crosses zero has the baseline through the middle of its bar, where its number is centred, and the line
 * strikes it. The number moves into the larger side of the bar where it fits there, and stays put where neither does.
 */
function offZeroLine(d: WaterfallDraw, r: Rect, label: string, labelFs: number): Rect {
  const { H, frame, qOf } = d;
  const z = H ? frame.x + qOf(0) : frame.y + frame.h - qOf(0);
  const [p, len] = H ? [r.x, r.w] : [r.y, r.h];
  const tw = textWidth(label, labelFs);
  if (z <= p || z >= p + len || Math.abs(z - (p + len / 2)) >= (H ? tw / 2 + 1 : labelFs * 0.5)) return r;
  const [q0, q1] = z - p >= p + len - z ? [p, z] : [z, p + len];
  if (q1 - q0 < (H ? tw + 6 : labelFs * 1.25)) return r;
  return H ? { ...r, x: q0, w: q1 - q0 } : { ...r, y: q0, h: q1 - q0 };
}

/**
 * The value label of one segment, or null where it is left out: inside its bar where it
 * fits, otherwise beside it (sideways) or above it (upright).
 */
function segmentLabelNode(d: WaterfallDraw, b: Bar, c: number, seg: Seg, r0: Rect, fill: string): SceneNode | null {
  const { cfg, style, H, stacked, centers, slotLen, fs } = d;
  const label = d.labelFor(b.isTotal, c, seg.value, seg.series);
  if (!label) return null; // an empty `labelContent` list prints nothing
  const wide = (f: number) => textWidth(label, f, b.isTotal);
  // A segment of a stacked bar has nowhere but its own place for its number, so that one is made smaller to fit the bar.
  let labelFs = d.labelFs;
  if (!H && stacked && !b.isTotal) while (labelFs > MIN_LABEL_FS && wide(labelFs) > r0.w) labelFs -= 0.5;
  // Upright it has to fit the bar's width too: what runs past the bar is in the bar's ink, white on a white slide.
  const fits = H ? r0.w >= textWidth(label, labelFs) + 2 : r0.h >= labelFs * 1.25 && wide(labelFs) <= r0.w;
  const r = fits ? offZeroLine(d, r0, label, labelFs) : r0;
  // `labelFs` is 0 when the row is too thin for a legible label — the same
  // "no room" answer the other fits give, and what keeps a zero-size font
  // (which OOXML rejects) out of the scene.
  if (!((fits || !stacked || b.isTotal) && labelFs > 0)) return null;
  // Sideways, a label that cannot sit inside its bar sits to the right of it
  // in the room the row has left (see `sideLabelFit`).
  const side = H && !fits ? sideLabelFit(label, labelFs, fs, cfg.width - (r.x + r.w + 2)) : null;
  // Upright, the box is centred on the bar and capped at the slot, so
  // adjacent boxes ABUT instead of overlapping. `r.x - 6` is exactly
  // `centers[c] - (r.w + 12) / 2`, so an uncapped slot is byte-identical.
  const boxW = side ? side.w : H ? r.w + 12 : Math.min(r.w + 12, slotLen);
  // A label that does not fit INSIDE its bar is drawn above it, and the
  // only thing above a bar that reaches the top of the plot is the edge of
  // the chart — 30pt over the top of a 300x60 chart at 32pt. Fitted to the
  // band the bar leaves, and dropped where that band cannot carry a
  // readable number: the same answer `labelFs` itself gives for a row too
  // thin to label.
  const sideFs = side?.fs ?? labelFs;
  const outsideFs = fits || H ? sideFs : aboveMarkFontSize(labelFs, r.y, titleInkBottom(cfg, style), 1.45);
  // Left out, not cut, where even the smallest legible size does not fit the
  // box (`labelRoom` sized the font to it) — the answer a total gives upright
  // (`column.ts`) for a number that cannot be read there, and what the
  // comment above `sideLabelFit` promised of this branch.
  if (!(outsideFs > 0 && (H || textWidth(label, outsideFs, b.isTotal) <= Math.max(1, boxW - 2)))) return null;
  return {
    kind: "text",
    x: H ? (fits ? r.x - 6 : r.x + r.w + 2) : centers[c] - boxW / 2,
    y: fits || H ? r.y + r.h / 2 - outsideFs * 0.75 : r.y - outsideFs * 1.45,
    w: boxW,
    h: outsideFs * 1.5,
    text: clipToWidth(label, outsideFs, Math.max(1, boxW - 2), b.isTotal),
    fontSize: outsideFs,
    color: fits ? contrastInk(fill) : style.text,
    bold: b.isTotal,
    align: fits ? "center" : H ? "left" : "center",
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
  // Spacer slot: bridge the connector across the empty gap at the running
  // level so the dashed line reads as continuous through the section break.
  if (b.segs.length === 0 && chain.spacerSet.has(c) && c > 0)
    out.push(levelRuleNode(d, b.level, centers[c] - colThick / 2, centers[c] + colThick / 2, `spacer-bridge-${c}`));

  // Dashed connector from this column's outgoing level to the next bar. A
  // detail column has no outgoing level to carry — the chain flows past the
  // whole group — so it draws none, and its parent's connector reaches over
  // the group to the next chain column instead. That step-over is what tells
  // the reader the group is a decomposition and not more of the walk.
  const isDetail = chain.detailOf.has(c);
  const to = isDetail ? -1 : nextChainColumn(chain.detailOf, chain.n, c);
  if (!isDetail && to > c && to < chain.n)
    out.push(levelRuleNode(d, b.level, centers[c] + colThick / 2, centers[to] - colThick / 2, `connector-${c}`));
  return out;
}

/**
 * The rule over a detail group runs through a number that stands over a bar just under it: that number goes to the rule's other
 * side, where the chart has the room.
 */
function clearGroupRules(d: WaterfallDraw, detailOf: Map<number, number>): void {
  if (!detailOf.size) return;
  const { H, nodes, cfg, style } = d;
  const rules = new Map(nodes.flatMap((n) => (n.kind === "line" ? [[n.name ?? "", n] as const] : [])));
  const bars = new Map(nodes.flatMap((n) => (n.kind === "rect" ? [[n.name ?? "", n] as const] : [])));
  for (const label of nodes) {
    const at = label.kind === "text" ? /^label-(\d+)$/.exec(label.name ?? "") : null;
    if (label.kind !== "text" || !at) continue;
    const c = Number(at[1]);
    const parent = detailOf.get(c);
    const rule = rules.get(`connector-${parent}`);
    const bar = bars.get(`bar-${c}`);
    if (!rule || !bar) continue;
    // A number inside its bar has the bar behind it, over the rule.
    if (H ? label.x < bar.x + bar.w : label.y + label.h / 2 > bar.y) continue;
    const ink = tightBox(label);
    if (H) {
      const x = rule.x1 + 2;
      if (rule.x1 > ink.x && rule.x1 < ink.x + ink.w && x + ink.w <= cfg.width) label.x += x - ink.x;
    } else if (rule.y1 > ink.y && rule.y1 < ink.y + ink.h && rule.y1 - 1.5 - ink.h >= titleInkBottom(cfg, style))
      label.y += rule.y1 - 1.5 - ink.y - ink.h;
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
): { frame: Frame; legendNames: string[] } {
  const H = !!cfg.horizontal;
  const fs = style.fontSize;
  const names = decor.seriesLabels ? seriesLegendLabels(cfg) : [];
  const roomSideways = H && names.length > 1 && horizontalLegendFits(cfg, style, decor);
  const frame = H
    ? computeFrameHorizontal(cfg, style, { ...decor, seriesLabels: roomSideways })
    : computeFrame(cfg, style, { ...decor, seriesLabels: false }, [], scaleOf).frame;
  if (H) return { frame, legendNames: roomSideways ? names : [] };
  // Upright, the rows are taken off the top of the plot, and only while they leave it most of its height.
  const band = legendRowCount(names, fs, sidewaysLegendX(cfg, style, frame.x), cfg.width - 4) * fs * 1.6 + 4;
  if (names.length < 2 || band > frame.h / 3) return { frame, legendNames: [] };
  return { frame: { ...frame, y: frame.y + band, h: frame.h - band }, legendNames: names };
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
          name: `legend-${k}`,
        })),
      })
    : [];
}

export function layoutWaterfall(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const H = !!cfg.horizontal;
  const bars = waterfallChain(cfg);

  const allLevels = bars.flatMap((b) => b.segs.flatMap((s) => [s.from, s.to]));
  const hi = maxOf(allLevels, 0);
  const lo = minOf(allLevels, 0);
  const fmt = resolveFormat(
    bars.flatMap((b) => b.segs.map((s) => s.value)),
    cfg.numberFormat,
  );

  // A function of the frame, because the value-axis column is sized from the ticks
  // it prints (see `computeFrame`).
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
  const fs = style.fontSize;
  const { frame, legendNames } = waterfallFrame(cfg, style, decor, scaleOf);
  const scale = scaleOf(frame);

  // Category slots along x (vertical) or y (horizontal); value axis the other way.
  const catStart = H ? frame.y : frame.x;
  const catLen = H ? frame.h : frame.w;
  const slotLen = catLen / Math.max(1, n);
  const colThick = slotLen * (2 / 3);
  const centers = Array.from({ length: n }, (_, i) => catStart + slotLen * (i + 0.5));
  const valLen = H ? frame.w : frame.h;
  // Clamped on both branches — see the note on the same map in column.ts. The
  // vertical one inherits `toY`'s clip; the horizontal one is its own linear
  // map and had none, so a manual scale narrower than the data extrapolated
  // straight off the slide.
  const qOf = H
    ? (v: number) => Math.max(0, Math.min(valLen, ((v - scale.min) / (scale.max - scale.min || 1)) * valLen))
    : (v: number) => frame.y + frame.h - scale.toY(v);

  const nodes: SceneNode[] = H
    ? horizontalChrome(cfg, style, { ...decor, seriesLabels: false }, frame, centers, scale, qOf)
    : chromeNodes(cfg, style, decor, frame, centers, scale);
  pushAll(nodes, legendNodes(cfg, style, frame, legendNames));
  const zeroQ = qOf(0);
  const y0 = H ? frame.x + zeroQ : frame.y + frame.h - zeroQ;
  // The bridge's opening column rises from the zero baseline, so it reads as a
  // LEVEL and takes an unsigned label — but only it. Gating on `from === 0`
  // instead misread any mid-chain delta whose incoming running total happened
  // to be zero (…, -100, +50) as a base column and dropped its "+".
  const openingBar = bars.findIndex((b) => b.segs.length > 0);
  const openingValue = openingBar < 0 ? 0 : bars[openingBar].segs.reduce((sum, seg) => sum + seg.value, 0);
  const draw: WaterfallDraw = {
    cfg,
    style,
    H,
    stacked: data.series.length > 1,
    frame,
    centers,
    slotLen,
    colThick,
    fs,
    qOf,
    labelFs: 0,
    // The opening column is a base column like a total, and is read as one.
    showLabel: (isTotal, c) =>
      isTotal || c === openingBar ? (cfg.decorations?.totals ?? decor.segmentLabels) : decor.segmentLabels,
    // `decorations.labelContent`: value (the default), percent (of the opening bar), series, category.
    // Each keeps its own sign where the bridge opens on a loss, so they add up: -100%, a gain of 20%, a total of -80%.
    labelFor: (isTotal, c, value, series = 0) =>
      segmentLabel(decor.labelContent ?? ["value"], {
        value,
        fraction: openingValue ? value / Math.abs(openingValue) : null,
        // A total of a stacked waterfall is no one series'.
        series:
          isTotal && data.series.length > 1 ? "" : data.series[series] ? printedSeriesName(data.series[series]) : "",
        category: data.categories[c] ?? "",
        fmt: {
          ...fmt,
          // Base columns (the opening column and explicit totals) get unsigned
          // labels throughout; every other column is a delta and keeps its sign.
          forceSign: !isTotal && c !== openingBar && (cfg.numberFormat?.forceSign ?? true),
        },
        percentDecimals: authoredDecimals(cfg.numberFormat),
      }),
    nodes,
  };
  draw.labelFs = waterfallLabelFs(draw, bars);

  const chain = { detailOf: detailParents(cfg), spacerSet: new Set(cfg.waterfall?.spacerIndices ?? []), n };
  const columnTop: number[] = [];
  const drawStart = nodes.length;
  bars.forEach((b, c) => {
    checkNodeBudget(nodes.length, nodes);
    const topQ = drawBar(draw, b, c);
    columnTop.push(b.segs.length ? (H ? frame.x + topQ : frame.y + frame.h - topQ) : y0);
    pushAll(nodes, levelRules(draw, b, c, chain));
  });

  clearGroupRules(draw, chain.detailOf);
  if (!H) placeBreakMarker(nodes, drawStart, frame, scale, style, cfg.width);
  nodes.push(H ? sidewaysBaselineNode(frame, y0, style) : baselineNode(frame, y0, style));

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => colThick),
      columnTop,
      columnValue: bars.map((b) => (b.isTotal ? b.value : b.level)),
      baselineY: y0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: H ? undefined : scale.toY,
      // The horizontal twin, published for the same reason `column.ts` publishes
      // it: a `Target` row is extracted from the data whatever the orientation,
      // and without a map to draw it back the values simply disappear.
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
