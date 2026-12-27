/**
 * Dot, lollipop and range marks of a clustered column chart, and the label that
 * sits beside one. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { textWidth, type SceneNode, type TextNode } from "../scene";
import { bandFontSize, labelBesidePoint, pointLabelText, type Frame, printedSeriesName } from "./frame";

/** The radius of a dot, lollipop or range mark. */
const DOT_R = 4;

/**
 * How far past the END of category `c`'s marks the labels of a sideways RANGE reach. Both its dots share one row, and so
 * does the total, which stands past the end: it begins after the widest label. A dot or a lollipop is on a row of its
 * own, clear of the total's, and upright the total is over the mark. 0 for those, or where no labels are printed.
 *
 * Where every dot hangs left of the baseline the total stands at the baseline, not past a dot, and only what a label
 * spills over it counts: `along` says how far a value lies from the baseline (negative to the left), in points.
 */
export function dotLabelReach(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: NumberFormat,
  fs: number,
  c: number,
  along?: (v: number) => number,
): number {
  if (!decor.segmentLabels || decor.barStyle !== "range") return 0;
  let w = 0;
  let spill = -Infinity;
  let negative = true;
  for (const s of cfg.data.series) {
    const v = s.values[c];
    if (v == null) continue;
    const lw = textWidth(pointLabelText(decor, v, printedSeriesName(s), cfg.data.categories[c], fmt), fs);
    w = Math.max(w, lw);
    if (v >= 0) negative = false;
    else if (along) spill = Math.max(spill, along(v) + DOT_R + 2 + lw);
  }
  if (negative && along && w > 0) return Math.max(0, spill);
  return w > 0 ? w + DOT_R + 2 : 0;
}

/**
 * Whether the total of category `c` only repeats the one label beside its dot: a sideways dot, lollipop or range with a single
 * measured cell in the row prints its value beside the mark, and the same number again right after it ("40 40", one per
 * small-multiples panel) says nothing more.
 */
export function totalRepeatsDotLabel(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: NumberFormat,
  c: number,
  total: string,
): boolean {
  if (!decor.segmentLabels || !decor.barStyle || decor.barStyle === "bar") return false;
  const cells = cfg.data.series.filter((s) => s.values[c] != null);
  if (cells.length !== 1) return false;
  const [s] = cells;
  return pointLabelText(decor, s.values[c]!, printedSeriesName(s), cfg.data.categories[c], fmt) === total;
}

/**
 * The air between the centre of a 1.5pt stem or connector and the ink of a label
 * lifted off it: the line's half-width, and as much again.
 */
const LINE_CLEAR = 1.5;

/**
 * Where the line a SIDEWAYS dot hangs from ends along the value axis (x), or null
 * when it hangs from none: a lollipop's stem runs to `baseline`, and a dumbbell's
 * connector between the two series' dots is drawn BY series 1 and reaches series 0,
 * so the label of either end can ask where it runs.
 *
 * The rules for when a connector exists are the ones the dot block draws it by: it
 * needs a first value (a zero is one) and a second series with a dot to draw it
 * from, which a zero is not on a range — only a dot or a lollipop marks a
 * measured zero.
 */
function dotLineEnd(
  barStyle: string,
  si: number,
  c: number,
  series: ChartConfig["data"]["series"],
  frame: Frame,
  qOf: (v: number) => number,
  baseline: number,
): number | null {
  if (barStyle === "lollipop") return baseline;
  if (barStyle !== "range" || series.length < 2) return null;
  const first = series[0].values[c];
  const second = series[1].values[c];
  if (first == null) return null;
  if (si === 1) return frame.x + qOf(first);
  return si === 0 && second != null && second !== 0 ? frame.x + qOf(second) : null;
}

/**
 * The label of a dot, lollipop or range mark: BESIDE the dot along the value axis,
 * centred on it across — and, sideways, lifted clear of the line the dot hangs
 * from when it would otherwise be drawn through it.
 *
 * `val` is the dot's place on the value axis and `cross` its place across it; the
 * line it hangs from is `dotLineEnd`'s, asked only sideways. Upright, a stem is
 * vertical and the label hangs beside it, so this is a sideways defect only.
 *
 * A lollipop's stem and a range's connector run along the value axis at the dot's
 * own row, and the label is centred on that same row — so a label on the
 * line's side of its dot has the line drawn through the middle of its digits. The
 * edge flip in `labelBesidePoint` is what put one there: a dot at the scale
 * maximum has no canvas on its right, and "left of the dot" is where the stem is
 * (the 30 of `[12, 30]` at 480x300, a stem crossing it at mid-height). The same
 * holds, unflipped, for a lollipop below zero (its stem runs back to the baseline
 * on the label's side) and for the near dot of a dumbbell, whose connector runs
 * toward the far one.
 *
 * The label stays on its side and is LIFTED, its ink resting `LINE_CLEAR` above
 * the line's centre: an overlapping number still reads where a dropped one does
 * not, and moving it to the dot's other side is not on offer where that is the
 * side with no canvas (or, below zero, with the category names). Lifted, it leaves
 * its own bar band, so it is fitted to the room between this row's line and the
 * neighbour's (`pitch`, the nearer of the next bar and the next category) and
 * where that cannot carry a readable number it keeps its place on the line, as it
 * did, rather than vanishing.
 *
 * A range's near dot, with the other dot close, has its label meet the label beside that dot. It goes to its own free side
 * (the connector runs the other way) where the plot has the room, and is dropped, null, where it has not.
 */
function dotLabel(
  ctx: DotLabelContext,
  label: string,
  fs: number,
  barStyle: string,
  si: number,
  c: number,
  val: number,
  cross: number,
  dotR: number,
  pitch: number,
): Omit<TextNode, "kind" | "name"> | null {
  const ptX = ctx.sideways ? val : cross;
  const ptY = ctx.sideways ? cross : val;
  const lineEnd = ctx.sideways ? dotLineEnd(barStyle, si, c, ctx.series, ctx.frame, ctx.qOf, ctx.baseline) : null;
  const beside = labelBesidePoint(ptX, label, fs, dotR + 2, ctx.canvasW);
  let size = fs;
  let y = ptY - fs * 0.7;
  if (lineEnd != null) {
    const ink = textWidth(label, fs);
    const x0 = beside.align === "left" ? beside.x : beside.x + beside.w - ink;
    const lifted = bandFontSize(fs, pitch - dotR - 3, 1.6);
    if (lifted > 0 && x0 < Math.max(ptX, lineEnd) && x0 + ink > Math.min(ptX, lineEnd)) {
      size = lifted;
      // The ink of a `valign: middle` label reaches 0.57 of its size below the
      // centre of its box (the rule the frame gate measures by).
      y = ptY - LINE_CLEAR - lifted * (0.7 + 0.57);
    }
    // The label beside the other dot of a range starts a dot radius and a gap past it; ours, reaching that far, meets it.
    if (
      barStyle === "range" &&
      beside.align === "left" &&
      lineEnd > ptX &&
      x0 + (ink * size) / fs > lineEnd + dotR + 2 - LINE_CLEAR
    ) {
      const w = Math.max(textWidth(label, fs) + 4, beside.w);
      const x = ptX - (dotR + 2) - w;
      return x + w - ink >= ctx.frame.x
        ? {
            x,
            w,
            align: "right",
            y: ptY - fs * 0.7,
            h: fs * 1.4,
            text: label,
            fontSize: fs,
            color: ctx.color,
            valign: "middle",
          }
        : null;
    }
  }
  return { ...beside, y, h: size * 1.4, text: label, fontSize: size, color: ctx.color, valign: "middle" };
}

/** What `dotLabel` needs of the chart, which does not change from one dot to the next. */
export interface DotLabelContext {
  sideways: boolean;
  canvasW: number;
  series: Series[];
  frame: Frame;
  /** The value axis' map from a value to its distance along the axis from the frame edge. */
  qOf: (v: number) => number;
  /** Where the baseline is along x, which a stem runs back to. */
  baseline: number;
  color: string;
}

/** The ink of a mark or label, to hold a cluster's labels apart. */
interface Ink {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

/** One mark or label of the cell (series `si`, category `c`) found at `nodes[at]`. */
interface CellInk extends Ink {
  si: number;
  c: number;
  kind: "seg" | "stem" | "label";
  at: number;
}

const inkOf = (t: TextNode): Ink => {
  const w = textWidth(t.text, t.fontSize);
  const x0 = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const cy = t.y + t.h / 2;
  return { x0, x1: x0 + w, y0: cy - t.fontSize * 0.6, y1: cy + t.fontSize * 0.6 };
};

const meets = (a: Ink, b: Ink) => a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1;

/** The dots, stems and labels from `from` on, by category. */
function cellInks(nodes: SceneNode[], from: number): Map<number, CellInk[]> {
  const byCategory = new Map<number, CellInk[]>();
  for (let at = from; at < nodes.length; at++) {
    const n = nodes[at];
    const m = n.name ? /^(seg|stem|label)-(\d+)-(\d+)$/.exec(n.name) : null;
    if (!m) continue;
    const kind = m[1] as CellInk["kind"];
    let ink: Ink | null = null;
    if (kind === "label" && n.kind === "text") ink = inkOf(n);
    else if (kind === "seg" && n.kind === "ellipse")
      ink = { x0: n.cx - n.rx - 1, x1: n.cx + n.rx + 1, y0: n.cy - n.ry - 1, y1: n.cy + n.ry + 1 };
    else if (kind === "stem" && n.kind === "line")
      ink = {
        x0: Math.min(n.x1, n.x2) - 0.75,
        x1: Math.max(n.x1, n.x2) + 0.75,
        y0: Math.min(n.y1, n.y2) - 0.75,
        y1: Math.max(n.y1, n.y2) + 0.75,
      };
    if (!ink) continue;
    const c = Number(m[3]);
    const list = byCategory.get(c) ?? [];
    list.push({ ...ink, si: Number(m[2]), c, kind, at });
    byCategory.set(c, list);
  }
  return byCategory;
}

/** How many places `elsewhere` offers. */
const ELSEWHERE = 5;

/**
 * Where else a dot's label can stand, in the order they are tried: on its free side (the other side of the dot), over
 * the dot, under it, then a dot's width further over and under.
 * Beside keeps the label's own height, which a lifted sideways label has set.
 */
function elsewhere(t: TextNode, dot: Ink): TextNode[] {
  const w = textWidth(t.text, t.fontSize) + 4;
  const cx = (dot.x0 + dot.x1) / 2;
  const cy = (dot.y0 + dot.y1) / 2;
  const rise = DOT_R + 2 + t.fontSize * 0.6;
  const over = { ...t, w, align: "center" as const, x: cx - w / 2 };
  return [
    t.align === "left"
      ? { ...t, w, align: "right", x: cx - (DOT_R + 2) - w }
      : { ...t, w, align: "left", x: cx + DOT_R + 2 },
    { ...over, y: cy - rise - t.h / 2 },
    { ...over, y: cy + rise - t.h / 2 },
    // Clear of the dots on either side of a middle one, which stand as high as its own.
    { ...over, y: cy - rise - 2 * DOT_R - t.h / 2 },
    { ...over, y: cy + rise + 2 * DOT_R - t.h / 2 },
  ];
}

/**
 * A dot's label stands beside it, and in a cluster of close values that is where the next series' dot, stem or label
 * stands: "1.250" printed over the "1.300" dot beside it. Such a label goes to its free side, or over its dot, or under
 * it, whichever is clear (and inside the plot), at its size or a fifth smaller; where none is, it is dropped, which is what a range's label does
 * (`dotLabel`). A dot or a lollipop only: a range has that rule of its own.
 *
 * Run once the categories are drawn, over the nodes from `from` on, so a label sees the marks of both its neighbours.
 */
export function separateDotLabels(nodes: SceneNode[], from: number, frame: Frame, barStyle: string | undefined): void {
  if (barStyle !== "dot" && barStyle !== "lollipop") return;
  const byCategory = cellInks(nodes, from);
  const inPlot = (i: Ink) =>
    i.x0 >= frame.x - 1 && i.x1 <= frame.x + frame.w + 1 && i.y0 >= frame.y && i.y1 <= frame.y + frame.h;
  const dropped = new Set<number>();
  for (const cells of byCategory.values()) {
    for (const mine of cells) {
      const label = nodes[mine.at];
      const dot = cells.find((o) => o.kind === "seg" && o.si === mine.si);
      if (mine.kind !== "label" || label.kind !== "text" || !dot) continue;
      // Its own stem is clear of a label beside the dot, and in the way of one over or under it.
      const blocked = (t: TextNode, beside: boolean) => {
        const box = inkOf(t);
        return [-1, 0, 1]
          .flatMap((a) => byCategory.get(mine.c + a) ?? [])
          .some(
            (o) =>
              o !== mine &&
              !dropped.has(o.at) &&
              !(o.si === mine.si && o.c === mine.c && (o.kind === "seg" || (beside && o.kind === "stem"))) &&
              meets(box, o),
          );
      };
      if (!blocked(label, true)) continue;
      // At its own size, then a fifth smaller.
      const to = [1, 0.8]
        .flatMap((k) => elsewhere({ ...label, fontSize: label.fontSize * k }, dot))
        .find((t, i) => inPlot(inkOf(t)) && !blocked(t, i % ELSEWHERE === 0));
      if (!to) {
        dropped.add(mine.at);
        continue;
      }
      nodes[mine.at] = to;
      Object.assign(mine, inkOf(to));
    }
  }
  if (!dropped.size) return;
  let k = from;
  for (let i = from; i < nodes.length; i++) if (!dropped.has(i)) nodes[k++] = nodes[i];
  nodes.length = k;
}

/** A rectangle, as the column layout lays bars out. */
export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** What one dot, lollipop or range mark needs to know about the cell it stands for. */
export interface DotMark {
  barStyle: "lollipop" | "dot" | "range";
  /** Series and category index of the cell. */
  si: number;
  c: number;
  /** The bar the cell would have been; the dot stands on its value end. */
  bar: Box;
  /** The (clustered-share) value drawn, which says which end of `bar` the dot sits on. */
  v: number;
  /** Centre of the category's slot, where a range's two dots share one place across. */
  centre: number;
  fill: string;
  /** The text beside the dot, or null where the chart prints no segment labels. */
  label: string | null;
  fs: number;
  /** Distance from this mark's centre line to its nearest neighbour across the category axis. */
  pitch: number;
}

/**
 * Lollipop / dot / dumbbell-range rendering for clustered charts: the value point
 * is a dot; lollipops add a stem from the baseline; range connects the two series'
 * dots with a line (drawn once, by series 1). `anchor` is where the series' name is
 * anchored when this is the last category.
 *
 * Two coordinates rather than an x and a y: `cross` is the position on the
 * CATEGORY axis (a bar's x on a column chart, its y on a bar) and `val` is the
 * position on the VALUE axis. The rest of the block places marks in those terms and
 * maps them once, which is what lets the same dot, stem and connector serve both
 * orientations.
 */
export function dotMarkNodes(
  m: DotMark,
  ctx: DotLabelContext,
  style: ChartStyle,
): { nodes: SceneNode[]; anchor: number } {
  const { barStyle, si, c, bar: r, v, fill } = m;
  const H = ctx.sideways;
  const nodes: SceneNode[] = [];
  const cross = barStyle === "range" ? m.centre : H ? r.y + r.h / 2 : r.x + r.w / 2;
  const val = H ? (v >= 0 ? r.x + r.w : r.x) : v >= 0 ? r.y : r.y + r.h;
  const dotR = DOT_R;
  /** A line along the value axis, at `cross` on the category axis. */
  const alongValue = (v1: number, v2: number) =>
    H ? { x1: v1, y1: cross, x2: v2, y2: cross } : { x1: cross, y1: v1, x2: cross, y2: v2 };
  if (barStyle === "lollipop") {
    nodes.push({
      kind: "line",
      // `baseline` is the baseline in whichever direction the value axis runs.
      ...alongValue(ctx.baseline, val),
      stroke: fill,
      strokeWidth: 1.5,
      name: `stem-${si}-${c}`,
    });
  }
  const first = ctx.series[0].values[c];
  if (barStyle === "range" && si === 1 && first != null) {
    const other = H ? ctx.frame.x + ctx.qOf(first) : ctx.frame.y + ctx.frame.h - ctx.qOf(first);
    nodes.push({
      kind: "line",
      ...alongValue(other, val),
      stroke: style.mutedText,
      strokeWidth: 1.5,
      name: `range-${c}`,
    });
  }
  nodes.push({
    kind: "ellipse",
    cx: H ? val : cross,
    cy: H ? cross : val,
    rx: dotR,
    ry: dotR,
    fill,
    stroke: style.background,
    strokeWidth: 1,
    name: `seg-${si}-${c}`,
  });
  if (m.label != null) {
    /**
     * BOUND BY THE ROW, sideways — the bound every other horizontal label
     * in this file got and this one did not.
     *
     * The label is centred on its dot in a box `fs * 1.4` tall. Turned
     * sideways that box sits on the category's row, so once the font
     * outgrows the row the labels of adjacent categories are drawn through
     * each other and the last one is drawn off the foot of the chart —
     * 5.4pt below a 300x60 lollipop at 18pt, and the same on three other
     * frames. Upright the label sits BESIDE its dot with the next category
     * a column away, so nothing there wants this and `fs` stands.
     *
     * Dropped rather than clamped past the floor: `bandFontSize` answers 0
     * below `MIN_LABEL_FS`, and a two-point number over a dot is ink, not
     * a value anyone can read.
     */
    const dotFs = H ? bandFontSize(m.fs, r.h, 1.4) : m.fs;
    const label = dotFs > 0 ? dotLabel(ctx, m.label, dotFs, barStyle, si, c, val, cross, dotR, m.pitch) : null;
    if (label)
      nodes.push({
        kind: "text",
        // Beside the dot along the value axis, centred on it across — and on
        // the other side of it when the canvas ends first, which a dot at the
        // scale maximum always meets; sideways, lifted off its own stem or
        // connector (see `dotLabel`).
        ...label,
        name: `label-${si}-${c}`,
      });
  }
  return { nodes, anchor: H ? cross : val };
}
