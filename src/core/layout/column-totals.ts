/**
 * The totals the column family prints: per-column and per-stack totals, the
 * grand total, and the sideways totals standing past the ends of bars. Split out
 * of `column.ts`.
 */
import type { ChartConfig, ChartStyle, NumberFormat } from "../types";
import { textWidth, type SceneNode } from "../scene";
import { formatNumber } from "../format";
import {
  MIN_LABEL_FS,
  aboveMarkFontSize,
  bandFontSize,
  endLabelNode,
  titleInkBottom,
  type EndLabel,
  type Frame,
  type ValueScale,
} from "./frame";
import { columnHasData, columnPositiveTotal, columnSignedTotal } from "./totals";
import { maxOf, minOf, settledSum } from "../agg";

/**
 * The value a CLUSTERED category publishes to every decoration that reads one: the extreme in the direction the column
 * goes, the highest bar when anything rises, the lowest when nothing does. Zero is right for the drawn column's TOP
 * (`columnTop` still clamps a bar hanging below the baseline to it) but wrong for its VALUE, which mean lines and
 * difference arrows print: a zero seed would publish 0 for a category whose bars are all negative.
 */
export function clusteredTopValue(values: number[]): number {
  const finite = values.filter((v) => Number.isFinite(v));
  if (!finite.length) return 0;
  const hi = maxOf(finite);
  return hi > 0 ? hi : minOf(finite);
}

/**
 * Grand total: one label at the top-right showing the sum of every category total. A FIXED anchor in the de-collision
 * pass, so a tall right-hand column's own (movable) total nudges around it. `grandY` is computed and GATED by the
 * caller (drawn only where the band above the plot is on the canvas, dropped rather than clamped into the title); this
 * function only draws.
 */
export function grandTotalNode(
  signedTotals: readonly number[],
  frame: Frame,
  grandY: number,
  fs: number,
  fmt: NumberFormat,
  style: ChartStyle,
): SceneNode {
  const grand = settledSum(signedTotals);
  const gtext = formatNumber(grand, fmt);
  const gw = Math.min(frame.w, textWidth(gtext, fs, true) + 8);
  return {
    kind: "text",
    x: frame.x + frame.w - gw,
    y: grandY,
    w: gw,
    h: fs * 1.4,
    text: gtext,
    fontSize: fs,
    bold: true,
    color: style.text,
    align: "right",
    valign: "bottom",
    name: "grand-total",
  };
}

/**
 * A total drawn just past the END of a sideways stacked or clustered bar. Listed before the bars are, because the
 * frame sizes the strip beside the plot to the widest of these (`roomForEnds`) and the draw reads the same list, so the
 * strip reserved and the labels in it cannot disagree.
 */
export interface SideTotal {
  name: string;
  text: string;
  /** The value its bar reaches, which is where the label begins. */
  top: number;
  /** Centre of its bar's row, down the category axis. */
  row: number;
  /** The size it is drawn at, fitted to the row it names; 0 when the row cannot carry one. */
  fs: number;
  /** Room left past the end of the bar for the labels of its dots, which stand there first. */
  past?: number;
}

/**
 * Every total a SIDEWAYS stacked or clustered chart prints: one per category, or, for a clustered-stacked chart, one
 * per stack at the end of its own sub-row, as upright (a total sits on the thing it totals: the sum of every stack
 * printed beside the tallest bar would match no bar). Gated per stack, because one stack can be blank while its
 * neighbour is not (see `columnHasData`).
 */
export function sidewaysTotals(
  cfg: ChartConfig,
  fmt: NumberFormat,
  stacked: boolean,
  stackIds: number[],
  fs: number,
  centers: number[],
  slotLen: number,
  colThick: number,
): SideTotal[][] {
  const { series, categories } = cfg.data;
  // Each stack's series, once: this runs per category, and a chart can hold 4096
  // categories of 256 stacks.
  const stackSeries = stackIds.map((id) => series.filter((s) => (s.stack ?? 0) === id));
  return categories.map((_, c) => {
    const out: SideTotal[] = [];
    if (stacked && stackIds.length > 1) {
      const stackThick = colThick / stackIds.length;
      stackSeries.forEach((mine, sp) => {
        if (!columnHasData(mine, c)) return;
        out.push({
          name: `total-${c}-s${sp}`,
          text: formatNumber(columnSignedTotal(mine, c), fmt),
          top: columnPositiveTotal(mine, c),
          // The sub-row's centre, where the bar of that stack is drawn.
          row: centers[c] - colThick / 2 + (sp + 0.5) * stackThick,
          // 0.95, as the upright per-stack totals: a stack is narrower than a column.
          fs: bandFontSize(fs * 0.95, stackThick, 1.5),
        });
      });
    } else if (columnHasData(series, c)) {
      out.push({
        name: `total-${c}`,
        text: formatNumber(columnSignedTotal(series, c), fmt),
        top: stacked ? columnPositiveTotal(series, c) : clusteredTopValue(series.map((s) => s.values[c] ?? 0)),
        row: centers[c],
        // A total is centred on its row in a box `fs * 1.5` tall, so the font is bound by the ROW it belongs to, or
        // totals overlap each other down the end of the bars. At any font that fits its row this is `fs`.
        fs: bandFontSize(fs, slotLen, 1.5),
      });
    }
    return out;
  });
}

/**
 * One sideways total, standing just past the end of the bar it totals — that bar's
 * own end, not the tallest stack's. The room was made already (`roomForEnds`); a
 * strip it could not make wide enough shrinks the number to what there is or leaves
 * it out, and never cuts it (`endLabelNode`).
 */
export function sideTotalNode(
  st: SideTotal,
  frame: Frame,
  qOf: (v: number) => number,
  canvasW: number,
  style: ChartStyle,
): SceneNode | null {
  return endLabelNode(
    st.text,
    frame.x + qOf(Math.max(0, st.top)) + (st.past ?? 0),
    st.row,
    st.fs,
    canvasW,
    style,
    st.name,
  );
}

/** `sidewaysTotals` as the frame wants them: how wide each is, and how far along the plot its bar ends. */
export function totalEnds(totals: readonly SideTotal[], scale: ValueScale): EndLabel[] {
  return totals
    .filter((t) => t.fs > 0)
    .map((t) => ({
      ink: textWidth(t.text, t.fs, true) + (t.past ?? 0),
      // The same clamp `qOf` applies, as a share of the plot.
      reach: Math.max(0, Math.min(1, (Math.max(0, t.top) - scale.min) / (scale.max - scale.min || 1))),
    }));
}

/**
 * Clustered-stacked, upright: one total per stack sub-column of category `c`, each
 * standing over the top of its own stack (`ups` is every stack's running positive
 * level, in value units).
 */
export function stackTotalNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  fmt: NumberFormat,
  c: number,
  centre: number,
  geom: { frame: Frame; colThick: number; stackThick: number; qOf: (v: number) => number },
  stackIds: readonly number[],
  ups: readonly number[],
): SceneNode[] {
  const { data } = cfg;
  const { frame, colThick, stackThick, qOf } = geom;
  const fs = style.fontSize;
  const out: SceneNode[] = [];
  stackIds.forEach((id, sp) => {
    /**
     * Gated PER SUB-STACK, the column this label sits over (`columnHasData`): one stack can be blank while its
     * neighbour is not, and only the blank one goes unlabelled. A sum of nothing is 0, right for a stack's reach and
     * wrong for a label.
     */
    if (
      !columnHasData(
        data.series.filter((s) => (s.stack ?? 0) === id),
        c,
      )
    )
      return;
    const subX = centre - colThick / 2 + sp * stackThick;
    const subTopQ = qOf(Math.max(0, ups[sp]));
    const total = settledSum(data.series.map((s) => ((s.stack ?? 0) === id ? (s.values[c] ?? 0) : 0)));
    // Same band as the per-category total: a sub-column reaches the top of the plot as readily.
    const text = formatNumber(total, fmt);
    let subFs = aboveMarkFontSize(fs * 0.95, frame.y + frame.h - subTopQ, titleInkBottom(cfg, style), 1.53);
    // Fitted to its sub-column, then dropped past the floor: the next stack's total stands right beside it.
    while (subFs > MIN_LABEL_FS && textWidth(text, subFs, true) > stackThick)
      subFs = Math.max(MIN_LABEL_FS, subFs - 0.5);
    // As a RATIO of the unshrunk size, so a label that needed no shrinking is byte-identical (`0.95 * 1.53` is 1.4535,
    // not the 1.45 box).
    const subScale = subFs / (fs * 0.95);
    if (subFs > 0 && textWidth(text, subFs, true) <= stackThick)
      out.push({
        kind: "text",
        x: subX - 4,
        y: frame.y + frame.h - subTopQ - fs * 1.45 * subScale,
        w: stackThick + 8,
        h: fs * 1.4 * subScale,
        text,
        fontSize: subFs,
        bold: true,
        color: style.text,
        align: "center",
        valign: "bottom",
        name: `total-${c}-s${sp}`,
      });
  });
  return out;
}

/**
 * Upright, the total of category `c`, centred on its column SLOT (`slot.len` wide, at `slot.x`) over a column whose top
 * is `topQ` up from the foot of the plot. Null where it cannot be read. Fit to the slot, then dropped past the floor; a
 * total that already fits keeps `fs` exactly.
 */
export function uprightTotalNode(
  cfg: ChartConfig,
  style: ChartStyle,
  text: string,
  c: number,
  frame: Frame,
  topQ: number,
  slot: { x: number; len: number },
): SceneNode | null {
  const fs = style.fontSize;
  // Two bounds, in order: the SLOT sideways, and the band between the title and the column's own top upright (a clamp
  // to y=0 would draw the total across the title).
  let tf = aboveMarkFontSize(fs, frame.y + frame.h - topQ, titleInkBottom(cfg, style), 1.45);
  while (tf > MIN_LABEL_FS && textWidth(text, tf, true) > slot.len) tf = Math.max(MIN_LABEL_FS, tf - 0.5);
  // The box and the font move TOGETHER: a smaller label needs less clearance over the bar it names.
  if (!(tf >= MIN_LABEL_FS && textWidth(text, tf, true) <= slot.len)) return null;
  return {
    kind: "text",
    x: slot.x,
    // `aboveMarkFontSize` guarantees this lands under the title and inside the chart; where that band cannot carry a
    // readable number the total is not drawn.
    y: frame.y + frame.h - topQ - tf * 1.45,
    w: slot.len,
    h: tf * 1.4,
    text,
    fontSize: tf,
    bold: true,
    color: style.text,
    align: "center",
    valign: "bottom",
    name: `total-${c}`,
  };
}
