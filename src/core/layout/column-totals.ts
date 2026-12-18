/**
 * The totals the column family prints: per-column and per-stack totals, the
 * grand total, and the sideways totals standing past the ends of bars. Split out
 * of `column.ts`.
 */
import type { ChartConfig, ChartStyle, NumberFormat } from "../types";
import { textWidth, type SceneNode } from "../scene";
import { formatNumber } from "../format";
import { bandFontSize, endLabelNode, type EndLabel, type Frame, type ValueScale } from "./frame";
import { columnHasData, columnPositiveTotal, columnSignedTotal } from "./totals";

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
  const hi = Math.max(...finite);
  return hi > 0 ? hi : Math.min(...finite);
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
  return endLabelNode(st.text, frame.x + qOf(Math.max(0, st.top)), st.row, st.fs, canvasW, style, st.name);
}

/** `sidewaysTotals` as the frame wants them: how wide each is, and how far along the plot its bar ends. */
export function totalEnds(totals: readonly SideTotal[], scale: ValueScale): EndLabel[] {
  return totals
    .filter((t) => t.fs > 0)
    .map((t) => ({
      ink: textWidth(t.text, t.fs, true),
      // The same clamp `qOf` applies, as a share of the plot.
      reach: Math.max(0, Math.min(1, (Math.max(0, t.top) - scale.min) / (scale.max - scale.min || 1))),
    }));
}
