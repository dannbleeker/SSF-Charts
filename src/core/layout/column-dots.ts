/**
 * Dot, lollipop and range marks of a clustered column chart, and the label that
 * sits beside one. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { BoxHash } from "../grid";
import { extraLinesHeight, inkLines, lineCount, textWidth, type SceneNode, type TextNode } from "../scene";
import { bandFontSize, DOT_R, labelBesidePoint, pointLabelText, type Frame, printedSeriesName } from "./frame";

export { DOT_R };

/**
 * How far past the END of category `c`'s marks the dots of a sideways chart and their labels reach: the total stands in the middle of the
 * rows, where a range has both its dots and an odd cluster its middle one, so it begins after the widest label. Upright
 * the total is over the mark. 0 for bars; with no labels, the dot's own radius. Where every dot hangs left of the
 * baseline the total stands at the baseline, so only what a dot or a label spills over it counts: `along` gives a value's distance from the
 * baseline in points (negative to the left).
 */
export function dotLabelReach(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: NumberFormat,
  fs: number,
  c: number,
  along?: (v: number) => number,
): number {
  if (!decor.barStyle || decor.barStyle === "bar") return 0;
  const labelled = !!decor.segmentLabels;
  let w = 0;
  let spill = -Infinity;
  let negative = true;
  let marks = false;
  for (const s of cfg.data.series) {
    const v = s.values[c];
    if (v == null) continue;
    const lw = labelled
      ? textWidth(pointLabelText(decor, v, printedSeriesName(s), cfg.data.categories[c], fmt), fs)
      : 0;
    marks = true;
    w = Math.max(w, lw);
    if (v >= 0) negative = false;
    else if (along) spill = Math.max(spill, along(v) + DOT_R + (labelled ? 2 + lw : 1));
  }
  if (!marks) return 0;
  if (negative && along) return Math.max(0, spill);
  return w > 0 ? w + DOT_R + 2 : DOT_R + 1;
}

/**
 * Whether the total of category `c` only repeats the one label beside its dot: a sideways dot, lollipop or range with
 * a single measured cell in the row prints its value beside the mark, and the same number again ("40 40") says
 * nothing more.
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

/** The air between the centre of a 1.5pt stem or connector and the ink of a label lifted off it. */
const LINE_CLEAR = 1.5;

/**
 * Where the line a SIDEWAYS dot hangs from ends along the value axis (x), or null when it hangs from none: a
 * lollipop's stem runs to `baseline`, and a dumbbell's connector is drawn BY series 1 and reaches series 0, so the
 * label of either end can ask where it runs. A connector needs a first value and a second series with a dot to
 * draw it from; a zero is one of each.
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
  // A third dot stands on the connector, or outside it: the end past the dot, where its label is.
  if (si > 1) return second == null ? null : frame.x + Math.max(qOf(first), qOf(second));
  return si === 0 && second != null ? frame.x + qOf(second) : null;
}

/**
 * The label of a dot, lollipop or range mark: BESIDE the dot along the value axis, centred on it across, and,
 * sideways, lifted clear of the line the dot hangs from (`dotLineEnd`, asked only sideways; upright the stem is
 * vertical and the label hangs beside it). `val` is the dot's place on the value axis, `cross` its place across it.
 *
 * Sideways, a stem or connector runs along the label's own row, so a label on the line's side of its dot has the line
 * through its digits. The edge flip in `labelBesidePoint` puts one there (a dot at the scale maximum has no canvas on
 * its right), as do a lollipop below zero and the near dot of a dumbbell. The label stays on its side and is LIFTED,
 * its ink `LINE_CLEAR` above the line's centre: an overlapping number still reads where a dropped one does not.
 * Lifted, it leaves its own bar band, so it is fitted to the room between this row's line and the neighbour's
 * (`pitch`), and where that cannot carry a readable number it keeps its place on the line rather than vanishing.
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
): Omit<TextNode, "kind" | "name"> {
  const ptX = ctx.sideways ? val : cross;
  const ptY = ctx.sideways ? cross : val;
  const lineEnd = ctx.sideways ? dotLineEnd(barStyle, si, c, ctx.series, ctx.frame, ctx.qOf, ctx.baseline) : null;
  const beside = labelBesidePoint(ptX, label, fs, dotR + 2, ctx.canvasW);
  let size = fs;
  // A name with a line break is a number on more lines: all of them are in the box, and in the ink held clear below.
  const more = (at: number) => extraLinesHeight(lineCount(label), at);
  let y = ptY - fs * 0.7 - more(fs) / 2;
  if (lineEnd != null) {
    const ink = textWidth(label, fs);
    const x0 = beside.align === "left" ? beside.x : beside.x + beside.w - ink;
    const lifted = bandFontSize(fs, pitch - dotR - 3, 0.6 + inkLines(label));
    if (lifted > 0 && x0 < Math.max(ptX, lineEnd) && x0 + ink > Math.min(ptX, lineEnd)) {
      size = lifted;
      // The ink of a `valign: middle` label reaches 0.57 of its size below the
      // centre of its box (the rule the frame gate measures by).
      y = ptY - LINE_CLEAR - lifted * (0.7 + 0.57) - more(lifted);
    }
  }
  return { ...beside, y, h: size * 1.4 + more(size), text: label, fontSize: size, color: ctx.color, valign: "middle" };
}

/** What `dotLabel` needs of the chart, which does not change from one dot to the next. */
export interface DotLabelContext {
  sideways: boolean;
  canvasW: number;
  series: Series[];
  frame: Frame;
  /** The value axis' map from a value to its distance along the axis from the frame edge. */
  qOf: (v: number) => number;
  /** Where the baseline is along the value axis (x sideways, y upright), which a stem runs back to. */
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
  /** `zero` is the baseline, which no category or series owns. */
  kind: "seg" | "stem" | "label" | "total" | "zero";
  at: number;
}

const inkOf = (t: TextNode): Ink => {
  const w = textWidth(t.text, t.fontSize);
  const x0 = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const cy = t.y + t.h / 2;
  const half = inkHalf(t);
  return { x0, x1: x0 + w, y0: cy - half, y1: cy + half };
};

/** Half the height of a label's ink, all its lines counted. */
const inkHalf = (t: TextNode) => t.fontSize * 0.6 + extraLinesHeight(lineCount(t.text), t.fontSize) / 2;

/**
 * The marks filed by where their ink is (`BoxHash`), so a label is held against what stands where it would stand and
 * nothing else: a number in a narrow slot reaches past its neighbour, and a chart of many series has thousands of marks
 * within a label's width along the category axis. A mark that moves is filed again; the place it left still lists it,
 * which the test of the ink itself answers. A label that is dropped is taken out: a dense chart drops nearly all of
 * them, and every later question would still be asked of each.
 *
 * Ink is filed no further out than `frame`: a name at the length cap in a huge font is wider than any chart, and only
 * what stands on the plot can meet. Clamped alike when filed and when asked, two boxes that meet still share a cell.
 */
function markGrid(marks: CellInk[], frame: Frame) {
  const clamp = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, v));
  const boxOf = (i: Ink) => {
    const x = clamp(i.x0, frame.x, frame.x + frame.w);
    const y = clamp(i.y0, frame.y, frame.y + frame.h);
    return { x, y, w: clamp(i.x1, x, frame.x + frame.w) - x, h: clamp(i.y1, y, frame.y + frame.h) - y };
  };
  // Cells sized by the plot, not by the labels: the widest label would make cells that hold half the chart.
  const hash = new BoxHash<CellInk>(Math.max(16, frame.w / 48, frame.h / 48));
  const file = (o: CellInk) => hash.insert(boxOf(o), o);
  for (const o of marks) file(o);
  let asks = 0;
  return {
    file,
    remove: (o: CellInk) => hash.remove(boxOf(o), o),
    /** Whether the asking is used up (`MAX_ASKS`): every place then reads as taken. */
    spent: () => asks > MAX_ASKS,
    some: (i: Ink, test: (o: CellInk) => boolean) => hash.some(boxOf(i), (o) => ++asks > MAX_ASKS || test(o)),
  };
}

const meets = (a: Ink, b: Ink) => a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1;

/** The dots, stems and labels from `from` on, by category. */
function cellInks(nodes: SceneNode[], from: number): Map<number, CellInk[]> {
  const byCategory = new Map<number, CellInk[]>();
  for (let at = from; at < nodes.length; at++) {
    const n = nodes[at];
    // The line between a range's two dots belongs to neither.
    // A column's total belongs to no series, and a label is held off it as off any mark.
    const name = n.name?.replace(/^range-/, "stem-9999-").replace(/^total-(\d+)/, "total-9999-$1");
    const m = name ? /^(seg|stem|label|total)-(\d+)-(\d+)(?:-s\d+)?$/.exec(name) : null;
    if (!m) continue;
    const kind = m[1] as CellInk["kind"];
    let ink: Ink | null = null;
    if (kind === "label" && n.kind === "text") ink = inkOf(n);
    else if (kind === "total" && n.kind === "text") {
      // With a space's room on either side: a label that only just clears it reads as one word with it ("90Net").
      const box = inkOf(n);
      ink = { ...box, x0: box.x0 - n.fontSize * 0.3, x1: box.x1 + n.fontSize * 0.3 };
    } else if (kind === "seg" && n.kind === "ellipse")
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

/**
 * The most marks all the labels of a chart are held against. Marks that stand on one another (thousands of equal values
 * in a narrow frame) share every cell, so each label is asked of nearly all of them: minutes of it, for no label drawn.
 * Far past what a chart with room for its labels asks; past it, no further label is placed.
 */
const MAX_ASKS = 3_000_000;

/**
 * Where else a dot's label can stand, in the order tried: its free side (the other side of the dot), over the dot,
 * under it, then a dot's width further over and under. Upright (`zero` given), last, on either side of the dot just
 * clear of the baseline at `zero`: a dot at or near it has the line through every place level with it, its own side first.
 */
function elsewhere(t: TextNode, dot: Ink, zero: number | null, floor: number): TextNode[] {
  const w = textWidth(t.text, t.fontSize) + 4;
  const cx = (dot.x0 + dot.x1) / 2;
  const cy = (dot.y0 + dot.y1) / 2;
  const rise = DOT_R + 2 + inkHalf(t);
  const over = { ...t, w, align: "center" as const, x: cx - w / 2 };
  const left = { ...t, w, align: "right" as const, x: cx - (DOT_R + 2) - w };
  const right = { ...t, w, align: "left" as const, x: cx + DOT_R + 2 };
  const [own, other] = t.align === "left" ? [right, left] : [left, right];
  const places = [
    { ...other, y: cy - t.h / 2 },
    { ...over, y: cy - rise - t.h / 2 },
    { ...over, y: cy + rise - t.h / 2 },
    // Clear of the dots on either side of a middle one, which stand as high as its own.
    { ...over, y: cy - rise - 2 * DOT_R - t.h / 2 },
    { ...over, y: cy + rise + 2 * DOT_R - t.h / 2 },
  ];
  // A dot at the foot of the plot, whose label of several lines would stand in the names below: raised beside it.
  if (cy + inkHalf(t) > floor)
    for (const side of [own, other]) places.push({ ...side, y: floor - inkHalf(t) - t.h / 2 });
  // Only a dot close to the line: further off, a number there would read as another's.
  if (zero != null && Math.abs(cy - zero) < t.fontSize * 2) {
    // The ink reaches `inkHalf` either side of the box's middle, and the line half a point either side of zero.
    const clear = inkHalf(t) + 0.6 + t.h / 2;
    for (const y of [zero - clear, zero + 0.6 + inkHalf(t) - t.h / 2]) places.push({ ...own, y }, { ...other, y });
  }
  return places;
}

/**
 * A dot's label stands beside it, and in a cluster of close values that is where the next series' dot, stem or label
 * stands. Such a label goes to its free side, over its dot, or under it, whichever is clear (and inside the plot), at
 * its size or a fifth smaller; where none is, it is dropped, unless only a line runs through it. A label that only reaches
 * past the plot, where the names of the series stand, moves where it can. The baseline, at `zero` along the value axis,
 * is a line like any other. Run once the categories are drawn, over the nodes from `from` on, so a
 * label sees the marks of both its neighbours.
 */
export function separateDotLabels(
  nodes: SceneNode[],
  from: number,
  frame: Frame,
  barStyle: string | undefined,
  sideways: boolean,
  categories: number,
  zero: number,
): void {
  if (!barStyle || barStyle === "bar") return;
  const byCategory = cellInks(nodes, from);
  const inPlot = (i: Ink) =>
    i.x0 >= frame.x - 1 && i.x1 <= frame.x + frame.w + 1 && i.y0 >= frame.y && i.y1 <= frame.y + frame.h;
  const dropped = new Set<number>();
  const axis: Ink = sideways
    ? { x0: zero - 0.5, x1: zero + 0.5, y0: frame.y, y1: frame.y + frame.h }
    : { x0: frame.x, x1: frame.x + frame.w, y0: zero - 0.5, y1: zero + 0.5 };
  const grid = markGrid([...[...byCategory.values()].flat(), { ...axis, si: -1, c: -1, kind: "zero", at: -1 }], frame);
  const dotOf = new Map<CellInk, CellInk>();
  for (const cells of byCategory.values()) {
    const dots = new Map(cells.flatMap((o) => (o.kind === "seg" ? [[o.si, o] as const] : [])));
    for (const mine of cells) {
      const dot = dots.get(mine.si);
      if (mine.kind === "label" && dot) dotOf.set(mine, dot);
    }
  }
  // Sideways a number over halfway to the next row reads as that row's own.
  const reach = sideways ? frame.h / categories / 2 : Infinity;
  const ownRow = (t: TextNode, dot: Ink) => Math.abs(t.y + t.h / 2 - (dot.y0 + dot.y1) / 2) < reach;
  /** Stand `mine` where its label is clear, or answer false where it has no place. */
  const place = (mine: CellInk, dot: CellInk): boolean => {
    if (grid.spent()) return false;
    const label = nodes[mine.at] as TextNode;
    // Upright its own stem is clear of a label beside the dot, and in the way of one over or under it. Sideways it is the
    // other way round, and the ink says so.
    const blocked = (t: TextNode, beside: boolean, lines = true) => {
      const box = inkOf(t);
      return grid.some(
        box,
        (o) =>
          meets(box, o) &&
          o !== mine &&
          (lines || (o.kind !== "stem" && o.kind !== "zero")) &&
          !(o.si === mine.si && o.c === mine.c && (o.kind === "seg" || (beside && !sideways && o.kind === "stem"))),
      );
    };
    const met = blocked(label, true);
    // One line may reach below the plot (the category names start lower); a label of several would stand in them,
    // and over the chart's top edge its first line would be cut.
    const low = lineCount(label.text) > 1 && mine.y1 > frame.y + frame.h;
    const high = mine.y0 < 0;
    if (!met && !low && !high && (sideways || mine.x1 <= frame.x + frame.w + 1)) return true;
    // At its own size, then a fifth smaller.
    // One over the top edge is tried lowered to it first, and may stand there over the plot's own top.
    const lowered = high ? [{ ...label, y: label.y - mine.y0 }] : [];
    const to = [
      ...lowered,
      ...[1, 0.8].flatMap((k) =>
        elsewhere({ ...label, fontSize: label.fontSize * k }, dot, sideways ? null : zero, frame.y + frame.h),
      ),
    ].find((t) => (lowered.includes(t) || inPlot(inkOf(t))) && !blocked(t, t.align !== "center") && ownRow(t, dot));
    if (!to) return !low && !high && (!met || !blocked(label, true, false));
    nodes[mine.at] = to;
    Object.assign(mine, inkOf(to));
    grid.file(mine);
    return true;
  };
  for (const [mine, dot] of dotOf) {
    if (place(mine, dot)) continue;
    dropped.add(mine.at);
    // A grid that is asked no more need not be kept, and taking thousands out of one full cell is slow itself.
    if (!grid.spent()) grid.remove(mine);
  }
  // A label may have found no place only because of one that was still to move, or to be dropped: ask again of the rest.
  for (const [mine, dot] of dotOf) {
    if (grid.spent() || !dropped.has(mine.at)) continue;
    grid.file(mine);
    if (place(mine, dot)) dropped.delete(mine.at);
    else grid.remove(mine);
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
  /** The number it ends with after a name (`TextNode.number`). */
  number?: string;
  fs: number;
  /** Distance from this mark's centre line to its nearest neighbour across the category axis. */
  pitch: number;
}

/**
 * Lollipop / dot / dumbbell-range rendering for clustered charts: the value point is a dot; lollipops add a stem from
 * the baseline; range connects the two series' dots with a line (drawn once, by series 1). `anchor` is where the
 * series' name is anchored when this is the last category.
 *
 * Two coordinates rather than an x and a y: `cross` is the position on the CATEGORY axis and `val` the position on
 * the VALUE axis, mapped once, so the same dot, stem and connector serve both orientations.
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
     * BOUND BY THE ROW, sideways: the label is centred on its dot in a box `fs * 1.4` tall, which sideways sits on
     * the category's row, so once the font outgrows the row adjacent labels are drawn through each other and the
     * last off the foot of the chart. Upright the next category is a column away and `fs` stands. Dropped rather
     * than clamped past the floor: `bandFontSize` answers 0 below `MIN_LABEL_FS`.
     */
    const lines = m.label == null ? 1 : inkLines(m.label);
    const dotFs = H ? bandFontSize(m.fs, barStyle === "range" ? m.pitch : r.h, 0.4 + lines) : m.fs;
    const label = dotFs > 0 ? dotLabel(ctx, m.label, dotFs, barStyle, si, c, val, cross, dotR, m.pitch) : null;
    if (label)
      nodes.push({
        kind: "text",
        // Beside the dot along the value axis, centred on it across; sideways, lifted off its own stem or connector
        // (see `dotLabel`).
        ...label,
        number: m.number,
        name: `label-${si}-${c}`,
      });
  }
  return { nodes, anchor: H ? cross : val };
}
