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
import { maxOf, minOf } from "../agg";

/**
 * The value a CLUSTERED category publishes to every decoration that reads one.
 *
 * This was `Math.max(0, ...values)`, and the zero seed is the bug: a category
 * whose bars are all negative published 0. `columnValue` is what mean lines,
 * difference arrows and the rest print, so a cash-flow chart of
 * [-40, -20, -10, 60] drew its mean line ABOVE the baseline and labelled it
 * "Ø 15" — the mean of [0, 0, 0, 60] — while the same data as `stacked`, `line`
 * or `area` correctly said "Ø -2.5". A difference arrow between two all-negative
 * categories came out zero-length and labelled "0", sitting beside the very
 * totals that contradict it.
 *
 * Zero is right for the drawn column's TOP — a bar hanging below the baseline
 * tops out at the baseline, and `columnTop` still clamps that way. It is wrong
 * for the column's VALUE, which is what a reader is being told the category is
 * worth. So: the extreme in the direction the column actually goes — the
 * highest bar when anything rises, the lowest when nothing does.
 */
export function clusteredTopValue(values: number[]): number {
  const finite = values.filter((v) => Number.isFinite(v));
  if (!finite.length) return 0;
  const hi = maxOf(finite);
  return hi > 0 ? hi : minOf(finite);
}

/**
 * Grand total (think-cell 14): one label at the top-right showing the sum of
 * every category total.
 *
 * A FIXED anchor in the de-collision pass, so a tall right-hand column's own
 * (movable) total nudges around it.
 *
 * `grandY` is computed and GATED by the caller, not here, and that is the whole
 * point of the decision recorded at the call site: the label is drawn only where
 * the band above the plot is on the canvas, and dropped rather than clamped into
 * the title. Splitting a gate across two files is how half of it gets forgotten,
 * so all of it stays there and this function only draws.
 */
export function grandTotalNode(
  signedTotals: readonly number[],
  frame: Frame,
  grandY: number,
  fs: number,
  fmt: NumberFormat,
  style: ChartStyle,
): SceneNode {
  const grand = signedTotals.reduce((a, b) => a + b, 0);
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
 * A total drawn just past the END of a sideways stacked or clustered bar.
 *
 * Listed before the bars are, because the frame needs them: the strip beside the
 * plot is sized to the widest of these (`roomForEnds`), and the draw reads the
 * same list for what each says and how large it is, so the strip that is reserved
 * and the labels that stand in it cannot disagree.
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
 * Every total a SIDEWAYS stacked or clustered chart prints: one per category, or —
 * for a clustered-stacked chart — one per stack, at the end of its own sub-row.
 *
 * ONE PER STACK, as upright. The per-stack totals were gated `!H`, so a sideways
 * clustered-stacked chart fell through to the single per-category total, which is
 * the sum of EVERY stack, printed beside the tallest one: "55" at the end of a
 * bar worth 40, with the 15 of the stack above it lost. The number matched no bar.
 * The upright chart's rule is that a total sits on the thing it totals, and a
 * sideways one is the same chart turned.
 *
 * Gated per stack, as upright: one stack can be blank while its neighbour is not,
 * and only the blank one goes unlabelled (see `columnHasData`).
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
        // A total is centred on its row in a box `fs * 1.5` tall, so once the
        // font outgrows the row pitch the totals overlap each OTHER down the
        // end of the bars — the same defect the butterfly's value labels had,
        // and it wants the same bound: the ROW the total belongs to. Last
        // resort, so at any font that already fits its row this is `fs`.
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
     * THE SAME GATE THE BRANCH BELOW HAS, AND THIS ONE WENT WITHOUT IT.
     *
     * The `else if` below reads `columnHasData(data.series, c)`, and its
     * comment says it "gates BOTH branches below ... so a third one cannot
     * be added past it". This branch is not below it — it is ABOVE it, and
     * was written afterwards, so it slipped past the guard that comment
     * promised.
     *
     * Measured 2026-09-28, four series in two stacks with Q2 blank in all
     * of them: `total-1-s0 = "0"` and `total-1-s1 = "0"`, while the
     * single-stack control over the same blank column correctly printed no
     * `total-1` at all. It is the defect `totals.ts` already records — a sum
     * of nothing is 0, which is right for the stack's reach and wrong for a
     * label, because it tells the reader the business measured zero where
     * the truth is that nobody filled the cells in.
     *
     * Gated PER SUB-STACK, because that is the column this label sits over:
     * one stack can be blank while its neighbour is not, and only the blank
     * one should go unlabelled.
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
    const total = data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? (s.values[c] ?? 0) : 0), 0);
    // Same band as the per-category total below, for the same reason: this
    // one sits over a sub-column, which reaches the top of the plot just as
    // readily.
    const subFs = aboveMarkFontSize(fs * 0.95, frame.y + frame.h - subTopQ, titleInkBottom(cfg, style), 1.53);
    // As a RATIO of the unshrunk size, so the box and the font move together
    // and a label that needed no shrinking is byte-identical. Written as
    // `subFs * 1.53` first, and 0.95 * 1.53 is 1.4535 against the 1.45 that
    // was there — four labels on a showcase slide moved three hundredths of
    // a point, which is the radar's tick lesson repeated one file over.
    const subScale = subFs / (fs * 0.95);
    if (subFs > 0)
      out.push({
        kind: "text",
        x: subX - 4,
        y: frame.y + frame.h - subTopQ - fs * 1.45 * subScale,
        w: stackThick + 8,
        h: fs * 1.4 * subScale,
        text: formatNumber(total, fmt),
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
 * Upright, the total of category `c`, centred on its column SLOT (`slot.len` wide,
 * at `slot.x`) over a column whose top is `topQ` up from the foot of the plot.
 * Null where it cannot be read.
 *
 * It was drawn at the chart font however narrow that slot is — so on a small frame a
 * three-digit total ran into its neighbour's. `"113"` is 17.4pt at the default font
 * in a 13pt slot at 80x60, and the totals are the one family here that never scaled
 * while the title, the category names and the series labels all did.
 *
 * Fit to the slot, then drop past the floor: the same two-step the clustered in-bar
 * labels take, and the horizontal branch already takes against its row pitch. Last
 * resort — a total that already fits keeps `fs` exactly, so no ordinary chart moves.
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
  // Two bounds, in order: the SLOT sideways, and the band between the
  // title and the column's own top upright. The second used to be a clamp
  // to y=0, which is where the TITLE is — so a total that could not fit
  // over its column was drawn across the chart's own title instead of off
  // the top of it. Both defects, and the clamp traded one for the other.
  let tf = aboveMarkFontSize(fs, frame.y + frame.h - topQ, titleInkBottom(cfg, style), 1.45);
  while (tf > MIN_LABEL_FS && textWidth(text, tf, true) > slot.len) tf = Math.max(MIN_LABEL_FS, tf - 0.5);
  // The box and the font move TOGETHER: `tf === fs` reproduces the old
  // geometry byte for byte, and a smaller label needs less clearance over
  // the bar it names.
  if (!(tf >= MIN_LABEL_FS && textWidth(text, tf, true) <= slot.len)) return null;
  return {
    kind: "text",
    x: slot.x,
    // `aboveMarkFontSize` has already guaranteed this lands under the
    // title and inside the chart, so there is no clamp here any more.
    // The total sits `tf * 1.45` over its column's top, and where that
    // band cannot carry a readable number the total is not drawn — an
    // overlapping label does not "still read" when what it overlaps is
    // the title.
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
