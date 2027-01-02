import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import {
  LINE_PITCH,
  extraLinesHeight,
  labelLines,
  lineCount,
  maxLineCount,
  MIN_LABEL_FS,
  textWidth,
  type SceneNode,
  TextNode,
} from "../scene";
import { clipToWidth } from "../elements";
import {
  niceTicks,
  axisTickLabel,
  labelNumber,
  segmentLabel,
  formatNumber,
  parseDateToken,
  resolveFormat,
} from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { categoryAt } from "../authored-number";
import { splitComboSeries } from "../combo-split";

export interface Frame {
  /** Plot rectangle in chart coordinates. */
  x: number;
  y: number;
  w: number;
  h: number;
}

/** The smallest plot a layout may be handed, in points. It keeps the plot positive, not readable. */
export const MIN_PLOT_SIDE = 8;

export { MIN_LABEL_FS };

/**
 * An inside label is drawn at least this big (or at the chart's own label size, if that is smaller), else it goes
 * outside; a name beside a ring is shrunk to it and, where it still does not fit, cut with an ellipsis.
 */
export const READABLE_FS = 8;

/**
 * How far a label's ink may run past its box before `clipTextToFrame` (scene.ts) acts on it, in points.
 * A strip sized to its labels must agree with that clip about what "fits", or a number is cut into a
 * different-looking one ("100,0…" for 100,000).
 */
export const CLIP_SLACK = 0.5;

/** The share of the chart's width a strip sized to its labels may take. */
export const STRIP_CAP = 0.4;

/**
 * The width of a strip that has to hold a label `ink` wide, given the `room` the strip at its usual width `base`
 * leaves that label.
 *
 * `base` when the label already fits; otherwise the ink plus `pad` (the strip's margin next to the plot) and two
 * points of air, since the width is an estimate and no renderer clips ink drawn off the strip. At most `cap`: a
 * label that does not fit even then is shrunk by its caller, not cut.
 */
export function stripWidth(base: number, room: number, ink: number, pad: number, cap: number): number {
  if (ink <= room + CLIP_SLACK) return base;
  return Math.max(base, Math.min(ink + pad + 2, cap));
}

/**
 * The centre a tick label is drawn at when it is centred on its tick but may not leave the canvas: its own tick,
 * or the nearest centre at which its ink is on the chart. `half` is half the label's width.
 *
 * Moved by the overflow and no further (a label that moved more than it had to no longer reads as belonging to
 * its tick), and not at all while the clip would leave the ink alone.
 */
export function onCanvas(at: number, half: number, canvasW: number): number {
  if (at - half < -CLIP_SLACK) return half;
  if (at + half > canvasW + CLIP_SLACK) return Math.max(half, canvasW - half);
  return at;
}

/**
 * Do labels centred at `centres` (ascending), `inks` wide, stand at least `gap` apart edge to edge?
 *
 * Ask it of the centres the labels are DRAWN at (after `onCanvas`), not of the ticks: the clamp moves an end
 * label toward its neighbour and closes the gap a fit had just opened.
 */
export function labelsClear(centres: readonly number[], inks: readonly number[], gap: number): boolean {
  for (let i = 1; i < centres.length; i++) {
    if (centres[i] - inks[i] / 2 - (centres[i - 1] + inks[i - 1] / 2) < gap - 1e-9) return false;
  }
  return true;
}

/**
 * How much of its size a strip of tick labels may keep, given the gap between its own ticks. `0` means there is
 * no room and the strip is not drawn.
 *
 * `want` is what one label needs along the direction the ticks are spaced: a line height down a vertical axis,
 * the widest label's width across a horizontal one. `drawnFs` is the size the labels are actually drawn at.
 */
export function tickGapScale(
  drawnFs: number,
  vals: number[],
  to: (v: number) => number,
  span: number,
  want: (t: number) => number,
): number {
  const gap = vals.length > 1 ? minOf(vals.slice(1).map((t, i) => Math.abs(to(t) - to(vals[i])))) : span;
  const need = Math.max(1, maxOf(vals.map(want)));
  const scale = Math.min(1, gap / need);
  return drawnFs * scale < MIN_LABEL_FS ? 0 : scale;
}

/**
 * The size a label centred in a band of `band` points may be drawn at, in a box `band / boxRatio` tall, or ZERO:
 * there is no room and the caller must not draw it.
 *
 * Zero rather than the floor is deliberate: a label too small to read is not there. It also keeps a font size of 0
 * (all-zero data) out of the deck, where OOXML's `sz` has a minimum of 100 and PowerPoint offers to repair it.
 */
export function bandFontSize(fs: number, band: number, boxRatio: number): number {
  const f = Math.min(fs, band / boxRatio);
  return Number.isFinite(f) && f >= MIN_LABEL_FS ? f : 0;
}

/**
 * The size a label drawn ABOVE a mark may take: the band between the bottom of the title and the top of the mark,
 * or ZERO when that band cannot carry a readable one.
 *
 * Measured from the title's ink, not clamped to y=0, because a value written over the title costs both.
 * `titleInk` is `titleInkBottom`, not the band reserved for the title (which is lower and would shrink labels
 * that are nowhere near it); it is 0 on an untitled chart.
 */
export function aboveMarkFontSize(fs: number, markTop: number, titleInk: number, boxRatio: number): number {
  return bandFontSize(fs, markTop - titleInk, boxRatio);
}

/**
 * The half-extent a mark centred at (cx, cy) may be drawn at, or 0.
 *
 * A mark is drawn around its position, so a point at the edge of the plot puts half its marker outside the frame.
 * These markers sit on a line through the same points, so moving one inside would detach it from its series: it
 * keeps its position and gives up size, and below a point it is dropped.
 */
export function markInFrame(cfg: ChartConfig, cx: number, cy: number, r: number): number {
  const room = Math.min(cx, cy, cfg.width - cx, cfg.height - cy);
  const fit = Math.min(r, room);
  return fit >= 1 ? fit : 0;
}

/**
 * The text of a point label: the "Label content" parts applied to one value. A point has no share, so `percent`
 * alone keeps the value instead of deleting the label.
 */
export function pointLabelText(
  decor: Decorations,
  v: number,
  seriesName: string,
  category: string,
  fmt: Partial<NumberFormat>,
): string {
  const parts = decor.labelContent ?? ["value"];
  // `labelContent` may be a bare string in a config that was not normalised;
  // only an array can be "percent alone".
  const shareOnly = Array.isArray(parts) && parts.length > 0 && parts.every((p) => p === "percent");
  return segmentLabel(shareOnly ? ["value"] : parts, { value: v, fraction: null, series: seriesName, category, fmt });
}

/**
 * How many lines the tallest of a chart's point labels draws on: a name or a category with a line break takes that
 * many wherever `pointLabelText` writes it. Room over a line's points, and the size of a number in a row, count it.
 */
export function pointLabelLines(
  decor: Pick<Decorations, "labelContent">,
  series: readonly string[],
  categories: readonly string[],
): number {
  const parts: readonly string[] = decor.labelContent ?? ["value"];
  const more = (kind: string, texts: readonly string[]) => (parts.includes(kind) ? maxLineCount(texts) - 1 : 0);
  return 1 + more("series", series) + more("category", categories);
}

/** The number `pointLabelText` ends with, where names stand before it: see `labelNumber`. */
export const pointLabelNumber = (decor: Decorations, v: number, fmt: Partial<NumberFormat>): string | undefined =>
  labelNumber(decor.labelContent ?? ["value"], { value: v, fraction: null, series: "", category: "", fmt }) ||
  undefined;

/**
 * The box of a point label drawn BESIDE its point along x: to the right of it, or to the LEFT when the right has
 * not the room for the whole label. `gap` is the clearance from the point and `minW` the width the box has on
 * the right (the ink and a little, unless the caller says otherwise).
 *
 * Flipped rather than reserved for: a gutter would be paid by every sideways chart, and only a point near the
 * right edge needs it. When neither side has the room the roomier one is taken and the clip does what it does.
 */
export function labelBesidePoint(
  ptX: number,
  text: string,
  fs: number,
  gap: number,
  canvasW: number,
  minW?: number,
): { x: number; w: number; align: "left" | "right" } {
  const ink = textWidth(text, fs);
  const right = canvasW - (ptX + gap);
  // As wide as its text, or the passes that keep numbers apart take it for shorter than it is.
  const w = Math.max(minW ?? 0, ink + 4);
  if (ink <= right || ptX - gap <= right) return { x: ptX + gap, w, align: "left" };
  return { x: ptX - gap - w, w, align: "right" };
}

/**
 * The box of a number hung over or under its point: as wide as its ink, because every collision pass reads no more
 * than the box, and pulled inward where the canvas asks.
 */
export function pointLabelBox(ptX: number, ink: number, canvasW: number): { x: number; w: number } {
  const w = Math.max(60, ink);
  const half = Math.min(ink, canvasW) / 2;
  return { x: Math.min(Math.max(ptX, half), canvasW - half) - w / 2, w };
}

/**
 * Clamp a plot rectangle into the chart frame.
 *
 * On a frame too small for its chrome the plot's height subtracts to a negative, which inverts the value axis.
 * The floor stops that. The plot grows UP from the bottom edge it was given, never down: that edge is the category
 * axis and the value baseline, and anchoring the other way spills labels drawn under a mark out of the frame. The
 * plot then overlaps its own title, which is ugly but better than an inverted chart.
 *
 * A plot that already fits is returned unchanged.
 */
export function fitPlot<T extends Frame>(cfg: ChartConfig, plot: T): T {
  const w = Math.max(MIN_PLOT_SIDE, Math.min(plot.w, cfg.width));
  const h = Math.max(MIN_PLOT_SIDE, Math.min(plot.h, cfg.height));
  const x = Math.max(0, Math.min(plot.x + plot.w - w, cfg.width - w));
  const y = Math.max(0, Math.min(plot.y + plot.h - h, cfg.height - h));
  if (x === plot.x && y === plot.y && w === plot.w && h === plot.h) return plot;
  return { ...plot, x, y, w, h };
}

export interface CategorySlots {
  /** Center x of each slot. */
  centers: number[];
  /** Width of each slot (before the gap is removed). */
  slotWidth: number;
  /** Width of the column/cluster within a slot. */
  colWidth: number;
}

/** think-cell default: column width : gap ≈ 2 : 1 within each slot. */
export function categorySlots(frame: Frame, n: number, gapRatio = 1 / 3): CategorySlots {
  const slotWidth = frame.w / Math.max(1, n);
  const colWidth = slotWidth * (1 - gapRatio);
  const centers = Array.from({ length: n }, (_, i) => frame.x + slotWidth * (i + 0.5));
  return { centers, slotWidth, colWidth };
}

/**
 * The room each category name has along its axis: the narrower of the two gaps either side of its centre, and no
 * more than reaches the nearer end of the plot (`lo`..`hi`). `whole` is the answer for a lone category.
 *
 * Read per slot because a date-spaced line has uneven centres. Evenly spaced centres return the one gap exactly
 * (gaps of a fixed pitch differ in their last digits).
 */
export function categoryRooms(centers: number[], whole: number, lo: number, hi: number): number[] {
  if (centers.length < 2) return centers.map(() => whole);
  const gaps = centers.slice(1).map((c, i) => Math.abs(c - centers[i]));
  if (gaps.every((g) => Math.abs(g - gaps[0]) < 1e-6)) return centers.map(() => gaps[0]);
  return centers.map((c, i) =>
    Math.min(i > 0 ? gaps[i - 1] : Infinity, i < gaps.length ? gaps[i] : Infinity, 2 * (c - lo), 2 * (hi - c)),
  );
}

export interface ValueScale {
  min: number;
  max: number;
  ticks: number[];
  toY: (v: number) => number;
  /** Present when an axis break compresses part of the range: the band's y extent. */
  breakBand?: { yLow: number; yHigh: number };
  /** The axis measures shares (a 100% chart): its ticks are fractions that must be labelled as percentages. */
  percent?: boolean;
}

/**
 * The floor a LOG axis should be given: the smallest POSITIVE value, or `dataMin` when there is none.
 *
 * `dataMin` is normally seeded with zero (a linear axis baselines at zero), so `valueScale`'s `dataMin > 0` branch
 * would never fire and every log axis would fall back to `dataMax / 1000`.
 */
export const logFloor = (values: readonly number[], dataMin: number): number => {
  const lo = values.reduce((m, v) => (v > 0 && v < m ? v : m), Infinity);
  return Number.isFinite(lo) ? lo : dataMin;
};

/** Is the value axis drawn logarithmic? The setting stays with a chart whose kind changes, and most kinds take no notice of it; nor does one with nothing over zero. */
export function drawsLogAxis(cfg: ChartConfig): boolean {
  if (!cfg.logScale || cfg.horizontal) return false;
  if (cfg.kind !== "clustered" && cfg.kind !== "line" && !(cfg.kind === "combo" && cfg.combo?.columns === "clustered"))
    return false;
  // The three pictures of a line chart that have no value axis.
  const { slope, bump, sparkline } = cfg.decorations ?? {};
  if (cfg.kind === "line" && (sparkline || ((slope || bump) && cfg.data.categories.length >= 2))) return false;
  // A combo goes by its columns: the lines are drawn on whatever axis those give.
  const series = cfg.kind === "combo" ? splitComboSeries(cfg.data.series).cols : cfg.data.series;
  return series.some((s) => s.values.some((v) => v != null && v > 0));
}

/** Has `v` a place on the value axis? A log axis has none for zero or less: a mark on its foot would read as the lowest decade. */
export const hasPlaceOnAxis = (cfg: ChartConfig, v: number): boolean => v > 0 || !drawsLogAxis(cfg);

/**
 * A point's value on a logarithmic axis: null, a gap, for zero and less. The scale puts those on the foot, which is right for a
 * bar and untrue for a point, which would read as a real value of the lowest decade.
 */
export const onLogAxis = (v: number | null | undefined): number | null => (v == null || v <= 0 ? null : v);

/** The decade a logarithmic axis starts at to show `v`: the power of ten under it, one lower where `v` is a power of ten itself. */
export function decadeUnder(v: number): number {
  const e = Math.log10(v);
  const whole = Math.round(e);
  return Math.pow(10, Math.abs(e - whole) < 1e-9 ? whole - 1 : Math.floor(e));
}

/**
 * Linear scale mapping [min, max] onto the plot height, snapped to nice ticks.
 * `override` pins either end manually (think-cell's axis-handle dragging).
 */
export function valueScale(
  frame: Frame,
  dataMin: number,
  dataMax: number,
  override?: { min?: number; max?: number },
  axisBreak?: { from: number; to: number },
  logScale?: boolean,
  // Column charts baseline at zero; distribution charts (boxplot/violin/candlestick) pass false to keep the domain
  // data-driven. cfg.scale still overrides.
  zeroFloor = true,
  // The finest tick step the authored decimals can show (`tickStepFloor`), so a fixed `decimals: 0` never gets
  // two gridlines with one label.
  minStep?: number,
): ValueScale {
  /**
   * Clamps y to the plot: a manual scale narrower than the data must draw a value past the axis end at the plot
   * edge, not off the canvas. Shared by the log and linear branches.
   */
  const clip = (y: number) => Math.max(frame.y, Math.min(frame.y + frame.h, y));
  const autoLo = zeroFloor ? Math.min(0, dataMin) : dataMin;
  const autoHi = zeroFloor ? Math.max(0, dataMax) : dataMax;
  // Logarithmic axis: decade ticks; requires positive data (falls back otherwise).
  if (logScale && dataMax > 0) {
    const minPos = Math.max(dataMin > 0 ? dataMin : dataMax / 1000, 1e-12);
    override = livableScale(override, [decadeUnder(minPos), dataMax]);
    const manualMin = !!(override?.min && override.min > 0);
    let lo10 = Math.floor(Math.log10(manualMin ? (override?.min as number) : minPos));
    // A floor AT the smallest value would make that bar 0pt high. When the minimum is an exact power of ten the
    // floor goes one decade below it; a floor the author pinned stays.
    const minLog = Math.log10(minPos);
    if (!manualMin && dataMin > 0 && Math.abs(minLog - Math.round(minLog)) < 1e-9) lo10 = Math.round(minLog) - 1;
    // The top decade never falls below the bottom one: a manual scale.min above the data would give an empty
    // tick list and a NaN `toY`.
    const hi10 = Math.max(lo10, Math.ceil(Math.log10(override?.max && override.max > 0 ? override.max : dataMax)));
    // Data on one exact power of ten gives lo10 === hi10: one tick, every value on the floor. Take the decade
    // BELOW, since the floor is where a bar starts.
    if (hi10 === lo10) lo10 -= 1;
    const decades: number[] = [];
    for (let e = lo10; e <= hi10; e++) decades.push(Math.pow(10, e));
    const min = decades[0];
    const max = decades[decades.length - 1];
    // Decades the authored decimals cannot tell apart are not labelled (`decimals: 0` would print 0.01 and 0.1
    // both as "0"). The scale still reaches down to `min`, and the top decade always stays.
    const shown = minStep ? decades.filter((t) => t >= minStep * (1 - 1e-9)) : decades;
    const ticks = shown.length ? shown : [max];
    const span = Math.log10(max) - Math.log10(min) || 1;
    const toY = (v: number) =>
      clip(frame.y + frame.h - ((Math.log10(Math.max(v, min)) - Math.log10(min)) / span) * frame.h);
    return { min, max, ticks, toY };
  }
  override = livableScale(override, [autoLo, autoHi]);
  const lo = override.min ?? autoLo;
  const hi = override.max ?? autoHi;
  let ticks = niceTicks(lo, hi, 5, minStep).filter(
    (t) => (override?.min == null || t >= override.min - 1e-9) && (override?.max == null || t <= override.max + 1e-9),
  );
  const min = override.min ?? ticks[0];
  const max = override.max ?? ticks[ticks.length - 1];
  // Clipped to the plot: a manual scale narrower than the data must draw a value past its end at the plot edge,
  // as every charting tool does. Unclipped, `toY` extrapolates beyond the OOXML coordinate limit and PowerPoint
  // offers to repair the deck. Values inside the scale are untouched.
  let toY = (v: number) => clip(frame.y + frame.h - ((v - min) / (max - min || 1)) * frame.h);
  let breakBand: ValueScale["breakBand"];

  // think-cell axis break: the [from, to] range is compressed into a small
  // fixed band so out-of-scale columns fit the plot.
  if (axisBreak && axisBreak.from > min && axisBreak.to < max && axisBreak.to > axisBreak.from) {
    const { from, to } = axisBreak;
    const gapFrac = 0.06;
    const below = from - min;
    const above = max - to;
    const span = below + above || 1;
    const belowFrac = (below / span) * (1 - gapFrac);
    const aboveFrac = (above / span) * (1 - gapFrac);
    const frac = (v: number) =>
      v <= from
        ? (below ? (v - min) / below : 0) * belowFrac
        : v >= to
          ? belowFrac + gapFrac + (above ? (v - to) / above : 0) * aboveFrac
          : belowFrac + ((v - from) / (to - from)) * gapFrac;
    // Through `clip` too: this branch replaces the clamped `toY`, and `frac` extrapolates outside [min, max].
    toY = (v: number) => clip(frame.y + frame.h - frac(v) * frame.h);
    ticks = ticks.filter((t) => t <= from + 1e-9 || t >= to - 1e-9);
    breakBand = { yLow: toY(from), yHigh: toY(to) };
  }
  return { min, max, ticks, toY, breakBand };
}

/**
 * The pinned scale, or nothing where the data cannot live in it: a minimum at or over the top of `auto` (the range of the data
 * itself, in order), a maximum at or under its floor, or no span. The one answer for every axis, and `buildChart` asks it before
 * anything reads the pin. Two pinned ends are taken as they are, as a chart brought to the scale of others has both.
 */
export function livableScale(scale: ChartConfig["scale"], auto: number[]): NonNullable<ChartConfig["scale"]> {
  const { min = auto[0], max = auto[auto.length - 1] } = scale ?? {};
  return scale && max > min ? scale : {};
}

/** How far the break's two lines rise and fall from its band's edges. */
export const BREAK_SKEW = 2.5;

/** Slanted-band break marker drawn across the plot (over the columns). */
function breakMarkerNodes(frame: Frame, scale: ValueScale, style: ChartStyle, canvasW?: number): SceneNode[] {
  if (!scale.breakBand) return [];
  const { yLow, yHigh } = scale.breakBand;
  // The zigzag overhangs the plot on purpose (the convention that says the axis is cut), but by no more than the
  // frame can pay for. Without `canvasW` the right-hand overhang is a fixed 4.
  const left = Math.min(4, frame.x);
  const right = canvasW == null ? 4 : Math.min(4, Math.max(0, canvasW - (frame.x + frame.w)));
  return [
    {
      kind: "rect",
      x: frame.x - Math.min(2, left),
      y: yHigh,
      w: frame.w + Math.min(2, left) + Math.min(2, right),
      h: yLow - yHigh,
      // A knock-out on purpose: the band is an occluder that hides the parts of columns, segments, connectors
      // and labels crossing the cut, and none of those nodes knows about the cut. A real gap would mean splitting
      // every rect spanning [yHigh, yLow] or a clip node the scene does not have. On a slide that is not the
      // chart's canvas colour this shows as a patch; on a transparent chart `style.background` is the keyword for
      // no fill, so only the two lines mark the cut.
      fill: style.background,
      name: "axis-break",
    },
    {
      kind: "line",
      x1: frame.x - left,
      y1: yLow + BREAK_SKEW,
      x2: frame.x + frame.w + right,
      y2: yLow - BREAK_SKEW,
      stroke: style.mutedText,
      strokeWidth: 1,
      name: "axis-break-lo",
    },
    {
      kind: "line",
      x1: frame.x - left,
      y1: yHigh + BREAK_SKEW,
      x2: frame.x + frame.w + right,
      y2: yHigh - BREAK_SKEW,
      stroke: style.mutedText,
      strokeWidth: 1,
      name: "axis-break-hi",
    },
  ];
}

/** The cut in a broken value axis as its lines leave it, or undefined where the axis is whole: no text stands in it. */
export function cutOf(nodes: readonly SceneNode[]): { from: number; to: number } | undefined {
  const band = nodes.find((n) => n.name === "axis-break");
  return band?.kind === "rect" ? { from: band.y - BREAK_SKEW, to: band.y + band.h + BREAK_SKEW } : undefined;
}

/** Moves a column's total that the lines of the cut from `yHigh` to `yLow` strike to the middle of it, or over it. */
function clearOfCut(t: TextNode, yHigh: number, yLow: number): void {
  const ink = t.fontSize * 0.4;
  const line = Math.min(t.h, t.fontSize * 1.25) / 2;
  const cy = t.valign === "top" ? t.y + line : t.valign === "bottom" ? t.y + t.h - line : t.y + t.h / 2;
  const strikes = (y: number) => Math.abs(cy - y) < ink + BREAK_SKEW;
  if (!strikes(yHigh) && !strikes(yLow)) return;
  const inside = (yLow - yHigh) / 2 >= ink + BREAK_SKEW;
  const to = inside ? (yHigh + yLow) / 2 : yHigh - BREAK_SKEW - ink - 1;
  if (to - ink >= 0) t.y += to - cy;
}

/**
 * Add the axis-break marker to `nodes` so that it covers the BARS and nothing else: after every mark drawn from
 * index `from` on, before every text.
 *
 * The band is an occluder filled with the background, so text is drawn after it or a label inside the cut would
 * be painted over. A segment label that would still stand in the cut, or half in it, is moved into the larger
 * visible part of its own bar, and dropped if that part is too short. A column's total has no bar to move into:
 * struck by the cut's lines, it goes to the middle of the cut, or over it where the cut is too low to hold it.
 */
export function placeBreakMarker(
  nodes: SceneNode[],
  from: number,
  frame: Frame,
  scale: ValueScale,
  style: ChartStyle,
  canvasW?: number,
  /** The lines that run through a column (a waterfall's zero line and group rule), as y: a number keeps off them too. */
  linesAt?: (c: number) => readonly number[],
): void {
  const marker = breakMarkerNodes(frame, scale, style, canvasW);
  if (!marker.length || !scale.breakBand) return;
  const { yLow, yHigh } = scale.breakBand;
  const cut = cutOf(marker)!;
  const section = nodes.splice(from);
  // A dot whose value falls in the cut is drawn over it: under it the dot is gone and its number names nothing.
  const inCut = (n: SceneNode) => n.kind === "ellipse" && n.cy + n.ry > cut.from && n.cy - n.ry < cut.to;
  const marks = section.filter((n) => n.kind !== "text" && !inCut(n));
  const texts = section.filter((n) => n.kind === "text");
  const dropped = new Set<SceneNode>();
  for (const t of texts) {
    if (t.kind === "text" && /^total-\d/.test(t.name ?? "")) clearOfCut(t, yHigh, yLow);
    if (t.kind !== "text" || !t.name?.startsWith("label-")) continue;
    const cy = t.y + t.h / 2;
    const half = (t.text.split("\n").length * t.fontSize) / 2;
    // The digits, without the air of their line.
    const ink = half - t.fontSize * 0.1;
    if (!(cy + ink > cut.from && cy - ink < cut.to)) continue;
    const rest = t.name.slice("label-".length);
    const bar = marks.find(
      (m) =>
        m.kind === "rect" &&
        (m.name === `seg-${rest}` || m.name === `bar-${rest}`) &&
        t.x + t.w / 2 >= m.x &&
        t.x + t.w / 2 <= m.x + m.w &&
        cy >= m.y &&
        cy <= m.y + m.h,
    );
    if (!bar || bar.kind !== "rect") continue;
    const above = { lo: bar.y, hi: Math.min(cut.from, bar.y + bar.h) };
    const below = { lo: Math.max(cut.to, bar.y), hi: bar.y + bar.h };
    const lines = linesAt?.(Number(rest.split("-")[0])) ?? [];
    const parts = [above, below].flatMap((p) => {
      const ys = [p.lo, ...lines.filter((y) => y > p.lo && y < p.hi).sort((a, b) => a - b), p.hi];
      return ys.slice(1).map((hi, i) => ({ lo: ys[i], hi }));
    });
    const part = parts.reduce((best, p) => (p.hi - p.lo > best.hi - best.lo ? p : best));
    // Too short a part, or none: the whole segment is inside the cut.
    if (part.hi - part.lo < half * 1.8) dropped.add(t);
    t.y = (part.lo + part.hi) / 2 - t.h / 2;
  }
  pushAll(nodes, marks);
  pushAll(nodes, marker);
  pushAll(nodes, section.filter(inCut));
  pushAll(
    nodes,
    texts.filter((t) => !dropped.has(t)),
  );
}

export interface FrameReservations {
  titleH: number;
  totalsH: number;
  categoryAxisH: number;
  valueAxisW: number;
  seriesLabelsW: number;
  /** Height of the IBCS variance tier below the plot (0 when off). */
  varianceH: number;
}

/**
 * Does this kind print a per-column totals label for `decor.totals`?
 *
 * The column family (stacked, clustered, combo) and the mekko do. A 100% column does not (every total is 100) and
 * a waterfall labels its total bars itself. One predicate, so every reservation for that row agrees.
 */
export function printsTotals(cfg: ChartConfig, decor: Decorations): boolean {
  if (cfg.kind === "mekko") return true;
  return !!decor.totals && (cfg.kind === "stacked" || cfg.kind === "clustered" || cfg.kind === "combo");
}

/** Does this kind print the grand total? Only the upright column family does. */
function printsGrandTotal(cfg: ChartConfig, decor: Decorations): boolean {
  const column = cfg.kind === "stacked" || cfg.kind === "clustered" || cfg.kind === "combo";
  return !!decor.grandTotal && !cfg.horizontal && column;
}

/** How many font sizes a line's CAGR arrow is lifted past the point labels standing over its ends. */
export const LINE_LABEL_LIFT = 1.35;

/**
 * Whether an upright chart's difference arrow stands past its last category. Mirrors `differenceArrowNodes`
 * (decor.ts): the arrow is drawn between two different measured categories, or from a value line to one measured
 * category (then from may equal to); only at the last is it past the plot.
 */
export function differenceStandsPast(cfg: ChartConfig, decor: Decorations): boolean {
  const d = decor.difference;
  if (!d || cfg.horizontal) return false;
  const n = cfg.data.categories.length;
  const [from, to] = [d.from, d.to].map((v) => categoryAt(v, n) ?? NaN);
  const vls = decor.valueLines ?? (decor.valueLine ? [decor.valueLine] : []);
  const fromLine = d.fromValueLine != null && !!vls[d.fromValueLine];
  // A series the chart no longer has is read as "any", as the arrow reads it.
  const named = d.series != null ? cfg.data.series[d.series] : undefined;
  const measured = (c: number) =>
    named ? Number.isFinite(named.values[c]) : cfg.data.series.some((x) => Number.isFinite(x.values[c]));
  if (Number.isNaN(from + to) || (from === to && !fromLine) || Math.max(from, to) < n - 1) return false;
  return (fromLine || measured(from)) && measured(to);
}

/**
 * How far right of the plot the series names start when the difference arrow stands past the last category: the
 * arrow, its caption beside it, and on a line or area chart the names after both. Beside columns the names come
 * after the arrow alone, less the gap after the last column that already holds part of it. Zero for a chart
 * without that arrow or those names. `gutters`: the width a slope or bump chart, or a sparkline, keeps for the names and
 * numbers at both its ends.
 */
export function differenceLead(cfg: ChartConfig, decor: Decorations, style: ChartStyle, gutters?: number): number {
  const d = decor.difference;
  const names = cfg.data.series.filter((x) => x.name.trim()).map(printedSeriesName);
  if (!d || !(gutters || (decor.seriesLabels && names.length)) || cfg.horizontal) return 0;
  const columns = cfg.kind === "stacked" || cfg.kind === "clustered"; // and a combo, whose columns are laid out as one of them
  if (!columns && cfg.kind !== "line" && cfg.kind !== "area") return 0;
  if (!differenceStandsPast(cfg, decor)) return 0;
  const n = cfg.data.categories.length;
  const to = categoryAt(d.to, n)!;
  const fs = style.fontSize;
  // The caption as wide as its biggest number could be: a percentage, or the largest total with its sign.
  const biggest = maxOf(cfg.data.series.map((x) => Math.abs(x.values[to] ?? 0)));
  const caption =
    (d.percent ?? true)
      ? "+000%"
      : "+" + formatNumber(biggest * cfg.data.series.length, resolveFormat([biggest], cfg.numberFormat));
  // As far past the mark as `differenceArrowX` puts it.
  const start = 13;
  // On a small chart the lead would eat the plot: only the arrow's own part of it (the names then stand right of the arrow and
  // the caption finds its place over or under the arrow's end), and none when even that is over a quarter of the plot.
  const labelsW = Math.min(
    cfg.width * 0.3,
    maxOf([0, ...names.map((x) => textWidth(x, fs))]) + nameChipW(cfg, style) + 14,
  );
  const plotW = cfg.width - (gutters ?? (decor.valueAxis ? VALUE_AXIS_W : 2) + Math.max(labelsW, 28) + 2);
  const gapWidth = Math.max(0, Math.min(500, cfg.gapWidth ?? 50));
  // What the chart leaves right of its last mark already: half a gap beside a column, half a slot beside a point.
  const beside = gutters ? 0 : (plotW / n / 2) * (columns ? gapWidth / (100 + gapWidth) : 1);
  const lead = Math.max(0, start + textWidth(caption, fs, true) + 2 - beside);
  const arrowOnly = Math.max(0, start + 2 - beside);
  if (columns) return arrowOnly <= plotW / 4 ? arrowOnly : 0;
  return lead <= plotW / 4 ? lead : arrowOnly <= plotW / 4 ? arrowOnly : 0;
}

/** The radius of a dot, lollipop or range mark. */
export const DOT_R = 4;

/**
 * How far a mark reaches past its value, for the total above or beside it: a dot is drawn AROUND its value, where a bar ends
 * at it. Only a clustered chart draws dots; a stack has no single point to mark, and draws bars whatever `barStyle` says.
 */
export const markReach = (cfg: ChartConfig): number =>
  cfg.kind === "clustered" && (cfg.decorations?.barStyle ?? "bar") !== "bar" ? DOT_R + 1 : 0;

/**
 * Whether the marks of the last category stand side by side, so that the height of one says nothing of the name level with it:
 * clustered columns, dots and lollipops. The dots of a dumbbell (`range`) share one line, and a name stands level with its own.
 */
export const clusteredApart = (cfg: ChartConfig): boolean =>
  cfg.kind === "clustered" && cfg.decorations?.barStyle !== "range";

/**
 * What the names at the right give up to a chip of the series' colour: columns that stand side by side end at no level of their
 * own, so nothing else says whose name is whose. A stack's names stand at its parts, and a line's at its end.
 */
export function nameChipW(cfg: ChartConfig, style: ChartStyle): number {
  const stacks = new Set(cfg.data.series.map((s) => (cfg.kind === "stacked" ? (s.stack ?? 0) : s)));
  // A dumbbell's name stands at its own dot, except where a series has none in the last category.
  const dotless =
    cfg.kind === "clustered" &&
    cfg.decorations?.barStyle === "range" &&
    cfg.data.series.some((s) => s.values[cfg.data.categories.length - 1] == null);
  const sideBySide = !cfg.horizontal && (clusteredApart(cfg) || cfg.kind === "stacked" || dotless) && stacks.size > 1;
  return sideBySide ? style.fontSize : 0;
}

/** The plot as the series names see it: they start past the difference arrow. */
export const nameGutter = (frame: Frame, cfg: ChartConfig, style: ChartStyle, decor: Decorations): Frame => ({
  ...frame,
  w: frame.w + differenceLead(cfg, decor, style),
});

/**
 * Whether an upright combo's lines have an axis of their own and print their numbers: a point may then stand at the very top of the
 * plot (the 100% of a Pareto always does), and its number needs the room above the mark. A title is room already.
 */
function linesReachTheTop(cfg: ChartConfig, decor: Decorations): boolean {
  if (cfg.horizontal || cfg.title) return false;
  return cfg.combo?.lineAxes === "independent" || (hasSecondaryStrip(cfg) && !!decor.segmentLabels);
}

/**
 * Height of the band above the plot that carries the totals row, or the gap that stands in for it. The CAGR and
 * difference arrows are drawn on every upright kind, so only the totals and the grand total are asked of the kind.
 */
function totalsBandHeight(cfg: ChartConfig, decor: Decorations, style: ChartStyle): number {
  const band =
    printsTotals(cfg, decor) ||
    printsGrandTotal(cfg, decor) ||
    decor.cagr ||
    decor.difference ||
    linesReachTheTop(cfg, decor)
      ? style.fontSize * 1.5 + 4
      : style.fontSize * 0.8;
  // A 100% column reaches the plot ceiling, so unlike every other stack it has no free axis above it for the CAGR arrow
  // (lifted 1.6 em, then its caption 1.25 em) and a difference arrow's extra lift: the band pays for them.
  // So does a Mekko, where no title's row is above it.
  const arrows = (cfg.kind === "stacked100" || (cfg.kind === "mekko" && !cfg.title)) && !cfg.horizontal && decor.cagr;
  // A line's CAGR arrow also stands clear of the point labels over its two ends.
  const labelled = cfg.kind === "line" && !cfg.horizontal && decor.cagr && decor.segmentLabels;
  // A Mekko's difference caption (no arrow is drawn) stands over its column's total: an untitled chart has no row above the
  // totals for it, and a growth arrow over it is lifted that much higher, into the title, unless the band pays for it.
  const captionRow =
    cfg.kind === "mekko" && !cfg.horizontal && decor.difference
      ? style.fontSize * (!cfg.title ? 1.3 : decor.cagr ? 1.2 : 0)
      : 0;
  return (
    band +
    (!cfg.horizontal && printsTotals(cfg, decor) ? markReach(cfg) : 0) +
    captionRow +
    (arrows ? style.fontSize * 1.4 + (decor.difference ? style.fontSize * 1.2 : 0) : 0) +
    (labelled ? style.fontSize * LINE_LABEL_LIFT : 0) +
    (decor.headroom ?? 0)
  );
}

/**
 * Height of the category-name strip below the plot, or the gap that replaces it.
 *
 * `lines` is how many lines the TALLEST name draws on (`categoryLines`): the strip is one band and each name
 * hangs from its top, so a name with a line break needs the pitch of every extra line. Priced at the chart font;
 * the shrink in `chromeNodes` can only make a name smaller.
 */
function categoryAxisHeight(decor: Decorations, style: ChartStyle, lines = 1): number {
  return decor.categoryAxis ? style.fontSize * 1.5 + 3 + extraLinesHeight(lines, style.fontSize) : 4;
}

/**
 * The most lines any category name draws on (1 when none holds a line break). The reservation and the draw both
 * ask this, so the strip and the names agree on how tall the tallest is.
 */
function categoryLines(cfg: ChartConfig): number {
  return maxLineCount(cfg.data.categories ?? []);
}

/**
 * Whether a combo's base chart is asked to leave room for a strip of tick numbers on the
 * right: the lines have a scale of their own (`secondaryAxis`, or a 100% / mekko base,
 * which forces one) and are not each zoomed to theirs (`lineAxes: "independent"`). The
 * base layout sees the columns alone, so it is read from the config the combo kept.
 */
function hasSecondaryStrip(cfg: ChartConfig): boolean {
  if (cfg.horizontal || cfg.combo?.lineAxes === "independent") return false;
  const base = cfg.combo?.columns;
  return !!cfg.secondaryAxis || base === "stacked100" || base === "mekko";
}

/** `categoryAxisHeight` for THIS chart's names — the number a frame reserves. */
function categoryStripHeight(cfg: ChartConfig, decor: Decorations, style: ChartStyle): number {
  if (!decor.categoryAxis && (decor.valueAxis || hasSecondaryStrip(cfg))) {
    // No category names, but the lowest value-axis tick (or a combo's secondary strip) is centred on the plot's
    // foot, so half its ink hangs below it and the bare 4pt gap is too little. The tick is drawn at most at
    // `fs * 0.9`, with extra lines if the suffix breaks.
    const lines = lineCount(`0${cfg.numberFormat?.suffix ?? ""}`);
    const extra = extraLinesHeight(lines, style.fontSize * 0.9) / 2;
    const half = style.fontSize * 0.45 + extra + 1;
    // The secondary strip's label is centred on the foot at `fs * 0.9`, in a box 1.25 of that tall: half is
    // `fs * 0.5625`.
    const strip = hasSecondaryStrip(cfg) ? style.fontSize * 0.5625 + extra : 0;
    return Math.max(categoryAxisHeight(decor, style, 1), half, strip);
  }
  return categoryAxisHeight(decor, style, decor.categoryAxis ? categoryLines(cfg) : 1);
}

/** How far a datamark's dash reaches out of the plot. */
export const DATAMARK_LENGTH = 4;

/**
 * What a value axis marks, upright and sideways. "datamarks": Tufte-style tick dashes + labels, no axis line (gridlines are their own setting); tickMode
 * "data" places them at the two ends of the scale instead of nice round values (the range frame).
 */
export function valueAxisTicks(
  decor: Decorations,
  scale?: Pick<ValueScale, "min" | "max" | "ticks">,
): { marks: boolean; ticks: number[] } {
  const marks = decor.valueAxis === "datamarks";
  if (!scale) return { marks, ticks: [] };
  return { marks, ticks: marks && decor.tickMode === "data" ? [...new Set([scale.min, scale.max])] : scale.ticks };
}

/**
 * Height of the value-axis strip under a SIDEWAYS plot, or the gap that replaces it.
 *
 * A suffix with a line break puts every tick label on more than one line, so the strip grows by each extra line.
 * Priced at the largest size the ticks are drawn at (`fs * 0.9`) and from the format alone, because the frame is
 * fixed before the scale exists; `"0"` stands in for the number.
 */
export function horizontalValueAxisHeight(cfg: ChartConfig, style: ChartStyle, decor: Decorations): number {
  const lines = lineCount(`0${cfg.numberFormat?.suffix ?? ""}`);
  if (!decor.valueAxis) return 4;
  const dash = valueAxisTicks(decor).marks ? DATAMARK_LENGTH : 0;
  return dash + style.fontSize * 1.6 + extraLinesHeight(lines, style.fontSize * 0.9);
}

/**
 * Height reserved below the plot for the IBCS variance tier: zero unless the vertical column family draws it, and
 * zero when the frame cannot pay for it.
 *
 * The band is a flat `fontSize * 4.5`. On a small frame it would take more height than exists, and since the
 * category axis sits below the plot's bottom edge plus this band, the names would be drawn off the foot of the
 * chart. The room is what the frame has left after the bands that cannot be dropped, computed from the helpers
 * `computeFrame` reserves with. The reservation and the category axis under the band both ask this function.
 */
function varianceBandHeight(cfg: ChartConfig, decor: Decorations, style: ChartStyle): number {
  const drawsTier =
    !cfg.horizontal && (cfg.kind === "stacked" || cfg.kind === "clustered" || cfg.kind === "stacked100");
  if (!decor.variance || !drawsTier) return 0;
  const want = style.fontSize * 4.5;
  const room =
    cfg.height -
    titleHeight(cfg, style) -
    totalsBandHeight(cfg, decor, style) -
    categoryStripHeight(cfg, decor, style) -
    footnoteH(cfg, style, decor);
  return room - want >= MIN_PLOT_SIDE ? want : 0;
}

/**
 * The first series' values, twice: clamped for GEOMETRY (`plot`) and raw for TEXT (`raw`).
 *
 * `raw` keeps `null` for "no value" and a negative as itself. Format labels from it, never from `plot`: a blank
 * cell that reaches a label as 0 is printed as measured, and a figure derived from an unknown is itself unknown
 * and must not be printed.
 */
export function firstSeriesValues(data: ChartConfig["data"], n: number): { plot: number[]; raw: (number | null)[] } {
  const raw = Array.from({ length: n }, (_, c) => {
    const v = data.series[0]?.values[c];
    return typeof v === "number" && Number.isFinite(v) ? v : null;
  });
  return { raw, plot: raw.map((v) => Math.max(0, v ?? 0)) };
}

/** Height reserved above the plot for the chart title (0 when untitled). */
export function titleHeight(cfg: ChartConfig, style: ChartStyle): number {
  // A title that holds line breaks is drawn one line under another, so the band grows by the lines past the
  // first, at the size the title is DRAWN at.
  return cfg.title ? style.fontSize * 1.6 + 6 + extraLinesHeight(lineCount(cfg.title), titleFontSize(cfg, style)) : 0;
}

/** How far over the plot's top edge the axis title's box starts, in font sizes: a line of its own, clear of the top number. */
const UNIT_LEAD = 2.1;

/**
 * UNIT_LEAD for this chart. The total of an upright column that reaches the plot's top stands over the plot, as does the number of such a
 * point of a line, and the axis title goes one more line up, clear of it.
 */
const unitLead = (cfg: ChartConfig, decor: Decorations) =>
  UNIT_LEAD + (!cfg.horizontal && (printsTotals(cfg, decor) || (cfg.kind === "line" && decor.segmentLabels)) ? 0.8 : 0);

/**
 * The places the axis title may take, the best first. A growth arrow passes over it, but the plot of a pinned scale gives up no height
 * for that (it would be another height on each chart of a set), so there the title stands over the arrow's row where that has room.
 */
const unitLeads = (cfg: ChartConfig, decor: Decorations): number[] => {
  const lead = unitLead(cfg, decor);
  return decor.plotKept && decor.cagr && !cfg.horizontal ? [lead + (decor.difference ? 3.8 : 2.6), lead] : [lead];
};

/** How much taller the axis title's box is than one of a single line: it stands on its bottom line, and the earlier lines rise over that. */
const unitRise = (cfg: ChartConfig, style: ChartStyle) =>
  extraLinesHeight(lineCount(cfg.valueAxisTitle), style.fontSize * 0.95);

/**
 * What the plot gives up, past the `above` points it already has over it, so the value axis's title stands over the top number and
 * not on it. Nothing where that would leave less than half the chart for the plot.
 */
function unitRoom(cfg: ChartConfig, style: ChartStyle, decor: Decorations, above: number, plotH: number): number {
  // As `chromeNodes` draws it: with the axis's numbers beside it or without them.
  if (!cfg.valueAxisTitle) return 0;
  const wants = unitLeads(cfg, decor).map((l) => Math.max(0, style.fontSize * l + unitRise(cfg, style) - above));
  return wants.find((want) => plotH - want >= cfg.height / 2) ?? 0;
}

/** The widest of `text`'s lines at `fontSize` - the width a multi-line label needs. */
export function widestLine(text: string, fontSize: number, bold: boolean): number {
  if (lineCount(text) <= 1) return textWidth(text, fontSize, bold);
  return maxOf(labelLines(text).map((l) => textWidth(l, fontSize, bold)));
}

/**
 * The width of the whole chart, on the settings of a layout that is given less of it (`comboBaseLayout` keeps a gutter for the second axis).
 * A symbol, so no chart's JSON can set it.
 */
export const CHART_WIDTH = Symbol("the width of the whole chart");
const titleRoom = (cfg: ChartConfig & { [CHART_WIDTH]?: number }): number => cfg[CHART_WIDTH] ?? cfg.width;

/** The size the title is actually drawn at, once it has been fitted to the width. */
export function titleFontSize(cfg: ChartConfig, style: ChartStyle): number {
  const text = String(cfg.title ?? "");
  // The height bounds it too: a title is drawn from y=0 and its ink reaches `fontSize * 1.21` down, so a short
  // chart (small multiples build one per series) would draw its own name off the bottom. Bounded here rather than
  // in `titleNode` so `titleInkBottom` and `printsOnTitle` agree with what is drawn.
  const lines = lineCount(text);
  let tf = Math.min(style.fontSize * 1.2, cfg.height / (1.21 + (lines - 1) * LINE_PITCH));
  // Measured once: a width is proportional to the size, and the search has thousands of steps for a huge font.
  const unit = widestLine(text, 1, true);
  while (tf > 6 && unit * tf > titleRoom(cfg)) tf -= 0.5;
  return tf;
}

/**
 * Would a label whose ink starts at `inkTop` be printed ON the title?
 *
 * `fitPlot` grows a squeezed plot UP from its bottom edge and the bands below it are placed from that edge, so on
 * a frame that cannot pay for its chrome they climb into the title's band together. Chrome that cannot be paid
 * for is not drawn, and the title is what it yields to. Measured against the title's INK rather than its reserved
 * band, so an ordinary chart is untouched.
 */
export function printsOnTitle(cfg: ChartConfig, style: ChartStyle, inkTop: number): boolean {
  // No title, no ink: `titleInkBottom` is 0 there, and a label starting a hair above the top edge is not ON
  // anything.
  if (!cfg.title) return false;
  return inkTop < titleInkBottom(cfg, style);
}

/**
 * How far down the title's INK reaches, not the band reserved for it: `titleHeight` is `fs * 1.6 + 6` while the
 * title is drawn at `fs * 1.2` from y=0, so the reservation runs well below the ink. Ask this for "would this
 * label be drawn ON the title", and the reservation for a plot or a band.
 */
export function titleInkBottom(cfg: ChartConfig, style: ChartStyle): number {
  if (!cfg.title) return 0;
  const tf = titleFontSize(cfg, style);
  return tf * 1.21 + extraLinesHeight(lineCount(cfg.title), tf);
}

/** The chart-title text node, or null when the chart has no title. Shared so its size, weight and placement cannot drift between chart kinds. */
export function titleNode(cfg: ChartConfig, style: ChartStyle): SceneNode | null {
  if (!cfg.title) return null;
  const fs = style.fontSize;
  // Shrink to fit (`titleFontSize`), then clip, as a last resort: a title that fits keeps `fs * 1.2` exactly.
  // `titleHeight` deliberately keeps reserving the full `fs * 1.6`: reserving more than needed cannot push
  // anything off the frame, and the plot below starts where it always did.
  const text = String(cfg.title ?? "");
  const tf = titleFontSize(cfg, style);
  return {
    kind: "text",
    x: 0,
    y: 0,
    w: titleRoom(cfg),
    h: fs * 1.6 + extraLinesHeight(lineCount(text), tf),
    text: clipToWidth(text, tf, titleRoom(cfg), true),
    fontSize: tf,
    bold: true,
    color: style.text,
    align: "left",
    valign: "top",
    name: "title",
  };
}

/**
 * The footnote line, or null when there is nothing to print on it. Shrink to fit, then clip, as a last resort: a
 * footnote that fits keeps its size and position.
 */
export function footnoteNode(cfg: ChartConfig, style: ChartStyle, text: string): SceneNode | null {
  if (!text) return null;
  const fs = style.fontSize;
  const room = Math.max(1, cfg.width - 4);
  let ff = fs * 0.85;
  // Stops AT the floor, not past it: the next half-point down is below `MIN_LABEL_FS`,
  // and what still does not fit there is clipped (`clipToWidth`), not shrunk further.
  while (ff > MIN_LABEL_FS && widestLine(text, ff, false) > room) ff = Math.max(MIN_LABEL_FS, ff - 0.5);
  // A footnote with line breaks is anchored to the bottom edge, so its extra
  // lines must be given to the box or they grow UP into the axis.
  const extra = extraLinesHeight(lineCount(text), ff);
  return {
    kind: "text",
    x: 2,
    y: cfg.height - fs * 1.15 - extra,
    w: room,
    h: fs * 1.1 + extra,
    text: clipToWidth(text, ff, room),
    fontSize: ff,
    color: style.mutedText,
    align: "left",
    valign: "bottom",
    name: "footnote",
  };
}

/**
 * The denominator behind a "100% = N" note: the series total for pies, the
 * uniform per-category denominator for 100% charts (null when categories
 * have different denominators — the note would be a lie then).
 */
function hundredPercentTotal(cfg: ChartConfig): number | null {
  const { data, kind } = cfg;
  if (kind === "pie" || kind === "doughnut") {
    const total = data.categories.reduce((a, _, c) => a + Math.max(0, data.series[0]?.values[c] ?? 0), 0);
    return total > 0 ? total : null;
  }
  if (kind === "stacked100") {
    const denominators = data.categories.map((_, c) => {
      const d = data.hundredPercent?.[c];
      return d != null && d > 0 ? d : data.series.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0);
    });
    if (!denominators.length || denominators[0] <= 0) return null;
    return denominators.every((d) => Math.abs(d - denominators[0]) < 1e-9) ? denominators[0] : null;
  }
  return null;
}

/** The sum the "100% = N" note prints, or null where none is written. */
export const notedTotal = (cfg: ChartConfig, decor: Decorations): number | null =>
  decor.hundredPercentNote ? hundredPercentTotal(cfg) : null;

/**
 * The format of that sum. It counts among the numbers the layout formats, and here they count with it: the note and the
 * labels it stands under print one number of decimals. Where every label is a percentage, the note is alone.
 */
export function notedTotalFormat(cfg: ChartConfig, decor: Decorations, total: number): NumberFormat {
  // A pie draws its first series, and of that what is above zero.
  const [rows, least] = cfg.kind === "stacked100" ? [cfg.data.series, -Infinity] : [cfg.data.series.slice(0, 1), 0];
  const beside = cfg.kind === "doughnut" || decor.labelContent?.includes("value");
  const values = beside ? rows.flatMap((s) => s.values.filter((v): v is number => v != null && v > least)) : [];
  return resolveFormat([...values, total], cfg.numberFormat);
}

/** The height of a footnote's row. Lines past the first are reserved at the largest size the note is drawn at. */
export const footnoteRowH = (text: string | undefined, style: ChartStyle): number =>
  style.fontSize * 1.3 + extraLinesHeight(lineCount(text), style.fontSize * 0.85);

/** Height reserved at the bottom for the footnote / "100% =" line. */
export function footnoteH(cfg: ChartConfig, style: ChartStyle, decor: Decorations): number {
  // scatter.spread prints its cap on the footnote line, so it needs the row reserved even without a footnote.
  //
  // `hundredPercentNote` only draws a note for a pie, a doughnut or a 100% chart with one denominator
  // (`hundredPercentTotal` is null otherwise), so the reservation asks the same question, not the flag: a row
  // reserved for a note never written shrinks the plot and pushes the totals band off the chart.
  const note = notedTotal(cfg, decor) != null;
  return cfg.footnote || note || cfg.scatter?.spread ? footnoteRowH(cfg.footnote, style) : 0;
}

/**
 * One legend entry's placement: its top-left x, and the row it starts on.
 *
 * `row` is a distance DOWN the legend in row pitches (`fs * 1.6`), 0 for the first. A name that holds a line break
 * is taller than one pitch, so the rows under it start `units` pitches lower.
 */
export interface LegendSlot {
  x: number;
  row: number;
  /** Pitches this entry's own label occupies: 1 for a one-line name. */
  units: number;
}

/** A legend row's pitch as a multiple of the font size — what the drawers price a row at. */
const LEGEND_ROW_PITCH = 1.6;

/**
 * The whole row pitches a legend label occupies: 1 for a name with no break, else the first line plus each further
 * `LINE_PITCH * fs` line, rounded UP so a reservation is never smaller than the ink.
 */
function legendUnits(label: string): number {
  const lines = lineCount(label);
  return lines > 1 ? 1 + Math.ceil(((lines - 1) * LINE_PITCH) / LEGEND_ROW_PITCH) : 1;
}

/**
 * The wrap walk shared by `legendRow` (which places the chips) and `legendRowCount` (which reserves their
 * vertical space), so the two cannot disagree on how many rows a legend occupies. A chip that would cross `maxX`
 * starts a new row, but never the first of a row, so a single over-wide label still draws.
 */
export function legendWrapWalk(labels: string[], fs: number, x0: number, maxX: number): LegendSlot[] {
  const chip = fs * 0.7;
  const slots: LegendSlot[] = [];
  let x = x0;
  let row = 0;
  /** Pitches the current wrap row takes: its tallest label's. */
  let tall = 1;
  for (const label of labels) {
    const wLabel = textWidth(label, fs);
    if (x > x0 && x + chip + 3 + wLabel > maxX) {
      x = x0;
      row += tall;
      tall = 1;
    }
    const units = legendUnits(label);
    tall = Math.max(tall, units);
    slots.push({ x, row, units });
    x += chip + 3 + wLabel + 12;
  }
  return slots;
}

/**
 * Row pitches the wrapping legend occupies (0 when there are no labels): the number of wrap rows, or more when a
 * name holds a line break. Drawers and reservations multiply it by `fs * 1.6`.
 */
export function legendRowCount(labels: string[], fs: number, x0: number, maxX: number): number {
  return legendWrapWalk(labels, fs, x0, maxX).reduce((end, s) => Math.max(end, s.row + s.units), 0);
}

/**
 * Labels for the default series legend: a scenario-qualified series name, and only when there is more than one
 * series to tell apart. The frame code and the chip-drawing `legendRow` both derive their labels here so their
 * wrap walks land on the same row count.
 */
export function seriesLegendLabels(cfg: ChartConfig): string[] {
  return legendSeriesIndexes(cfg).map((i) => printedSeriesName(cfg.data.series[i]));
}

/** A series' name as a legend and a gutter print it: scenario-qualified. */
export function printedSeriesName(s: Pick<ChartConfig["data"]["series"][number], "name" | "scenario">): string {
  return s.scenario ? `${s.name} (${s.scenario})` : s.name;
}

/**
 * The indexes of the series a default legend names: those with some data, since a series with none draws nothing
 * for its chip to key. Indexes, not a filtered list, so a chip keeps its own series' colour.
 */
export function legendSeriesIndexes(cfg: ChartConfig): number[] {
  if (cfg.data.series.length <= 1) return [];
  return cfg.data.series.flatMap((s, i) => (s.values.some((v) => v != null) ? [i] : []));
}

/**
 * Every label the legend must carry: the config's own series, plus any the layout reports through
 * `decor.legendAlso` (a combo's line series are never in `cfg.data.series`). One function, so the fit predicate,
 * the reserved band and the drawn row agree.
 *
 * The single-series short-circuit lives in `seriesLegendLabels` and is deliberately NOT repeated here: a
 * one-column combo with one line is two series and wants a legend naming both.
 */
export function legendLabelsFor(cfg: ChartConfig, decor: Decorations): string[] {
  const extra = (decor.legendAlso ?? []).map((e) => e.label);
  if (!extra.length) return seriesLegendLabels(cfg);
  const own = cfg.data.series.filter((s) => s.values.some((v) => v != null));
  return [...own.map(printedSeriesName), ...extra];
}

/** The value-axis column of a chart whose tick labels fit it, in points. */
const VALUE_AXIS_W = 34;

/**
 * The tick labels of a vertical value axis, and the size they are drawn at before the width of their box has its
 * say. Read by both the draw (`chromeNodes`) and the reservation (`valueAxisGutter`), so they cannot disagree on
 * what the labels say or how large they are.
 *
 * Each label is centred on its tick, so the room it has is the spacing between adjacent ticks, and `tickScale`
 * shrinks the whole axis together when that is too tight (1 when the ticks clear each other). A label can hold a
 * line break through the number format's prefix or suffix, and then wants the pitch of its lines (`fs * 1.4` for
 * one).
 */
function valueTickStrip(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  scale: ValueScale,
): { marks: boolean; ticks: number[]; texts: string[]; tickScale: number } {
  const fs = style.fontSize;
  const { marks, ticks } = valueAxisTicks(decor, scale);
  // Tick labels are read against each other, so their precision comes from the tick step, not the tick
  // magnitude (see axisTickLabel).
  const axisLabel = axisTickLabel(ticks, scale.percent, cfg.numberFormat);
  const tickGap =
    ticks.length > 1 ? minOf(ticks.slice(1).map((t, i) => Math.abs(scale.toY(t) - scale.toY(ticks[i])))) : frame.h;
  const texts = ticks.map((t) => axisLabel(t));
  const tickScale = Math.min(1, tickGap / (fs * 1.4 + extraLinesHeight(maxLineCount(texts), fs * 0.9)));
  return { marks, ticks, texts, tickScale };
}

/**
 * The size of the value axis's tick strip once its WIDTH is accounted for: the share of the drawn size every kept
 * label may keep so the widest stands inside its box, and which labels are kept at all.
 *
 * The last resort for a box that cannot be made wide enough (`valueAxisGutter` caps the gutter at a share of the
 * chart). Shrunk together so the axis reads at one size. A label that would go below `MIN_LABEL_FS` is dropped;
 * the gridlines and dashes still carry the scale, and a number is never cut in half.
 */
export function tickWidthFit(
  texts: readonly string[],
  drawnFs: number,
  boxW: number,
): { scale: number; keep: boolean[] } {
  const floor = MIN_LABEL_FS / drawnFs;
  const fits = texts.map((t) => {
    const ink = textWidth(t, drawnFs);
    return ink <= boxW + CLIP_SLACK ? 1 : boxW / ink;
  });
  const keep = fits.map((f) => f >= floor);
  return { scale: Math.min(1, minOf(fits.filter((_, i) => keep[i]))), keep };
}

/**
 * The width of the left-hand value-axis column for this axis's tick labels: `VALUE_AXIS_W` while the widest of
 * them fits the box the draw gives it, else the measured text plus the box's margin. Measured at the size the
 * labels are drawn at (`valueTickStrip`), so an axis shrunk to clear itself does not pay for a size it never
 * reaches.
 */
function valueAxisGutter(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  scale: ValueScale,
): number {
  const { marks, texts, tickScale } = valueTickStrip(cfg, style, decor, frame, scale);
  const drawnFs = style.fontSize * 0.9 * tickScale;
  // A strip too tight to be legible is not drawn, so it needs no column.
  if (drawnFs < MIN_LABEL_FS) return VALUE_AXIS_W;
  // The box's margin: the label box is `frame.x - 4` wide, `- 6` beside the dashes.
  const pad = marks ? 6 : 4;
  const ink = Math.max(0, maxOf(texts.map((t) => textWidth(t, drawnFs))));
  return stripWidth(VALUE_AXIS_W, VALUE_AXIS_W - pad, ink, pad, cfg.width * STRIP_CAP);
}

/**
 * Compute the plot rectangle by reserving margins for the enabled decorations (title, totals row, category
 * labels, value axis, right-hand series labels).
 *
 * `scaleOf` builds the value scale against a frame. The value-axis column is sized from the labels that scale
 * prints, but the scale needs a frame (it maps onto the plot's height). The ticks are the same on any frame of
 * this height and the height does not depend on the column, so the scale is asked once against the frame at the
 * usual width and the column widened from what it prints. Omitted, the column keeps the usual width and
 * `chromeNodes` shrinks whatever it cannot hold.
 */
export function computeFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  seriesNames: string[],
  scaleOf?: (frame: Frame) => ValueScale,
  extraTop = 0,
): { frame: Frame; res: FrameReservations } {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const totalsH = totalsBandHeight(cfg, decor, style) + extraTop;
  const categoryAxisH = categoryStripHeight(cfg, decor, style);
  let valueAxisW = decor.valueAxis ? VALUE_AXIS_W : 2;
  // A combo's lines are not in this config, and their names stand in the same strip (after the bars'
  // own names where the base draws any, or alone beside a waterfall).
  const beside = [...seriesNames, ...(decor.legendAlso ?? []).map((e) => e.label)];
  const seriesLabelsW =
    decor.seriesLabels || beside.length
      ? Math.min(cfg.width * 0.3, Math.max(0, maxOf(beside.map((s) => textWidth(s, fs)))) + nameChipW(cfg, style) + 14)
      : 2;
  // Extra headroom when a difference arrow is drawn past the last column.
  const diffW = decor.difference ? 26 : 0;
  const lead = differenceLead(cfg, decor, style);
  const varianceH = varianceBandHeight(cfg, decor, style);
  const plotH = cfg.height - titleH - totalsH - varianceH - categoryAxisH - footnoteH(cfg, style, decor);
  // A total over a dot stands higher than one over a bar (`markReach`), so it takes that much of the room above the plot.
  const unitH = unitRoom(cfg, style, decor, totalsH - (printsTotals(cfg, decor) ? markReach(cfg) : 0), plotH);
  const place = (axisW: number): Frame =>
    fitPlot(cfg, {
      x: axisW,
      y: titleH + totalsH + unitH,
      w: cfg.width - axisW - (lead ? seriesLabelsW + lead : Math.max(seriesLabelsW, diffW + 2)) - 2,
      h: plotH - unitH,
    });
  let frame: Frame = place(valueAxisW);
  if (decor.valueAxis && scaleOf) {
    const wide = valueAxisGutter(cfg, style, decor, frame, scaleOf(frame));
    if (wide > valueAxisW) {
      valueAxisW = wide;
      frame = place(wide);
    }
  }
  return { frame, res: { titleH, totalsH, categoryAxisH, valueAxisW, seriesLabelsW, varianceH } };
}

/** Where a sideways chart's legend starts: over the bars, and past the value axis's title, which stands on the same line. */
export function sidewaysLegendX(cfg: ChartConfig, style: ChartStyle, plotX: number): number {
  if (!cfg.valueAxisTitle) return plotX;
  const fs = style.fontSize;
  return Math.max(plotX, Math.min(widestLine(cfg.valueAxisTitle, fs * 0.95, false), cfg.width * 0.4) + fs * 0.7);
}

/**
 * Can this horizontal frame pay for its series legend?
 *
 * One predicate for the reservation in `computeFrameHorizontal` and the draw in `horizontalChrome`: gating only
 * one of them has left the legend drawn over a band reserved as zero. On a frame with room the answer is always
 * yes; it fires when the legend's rows plus the title, value axis and footnote leave less than a plot.
 */
export function horizontalLegendFits(cfg: ChartConfig, style: ChartStyle, decor: Decorations): boolean {
  const fs = style.fontSize;
  const labels = decor.seriesLabels ? legendLabelsFor(cfg, decor) : [];
  if (!labels.length) return true;
  const catW = decor.categoryAxis
    ? Math.min(cfg.width * 0.3, Math.max(0, maxOf(cfg.data.categories.map((c) => textWidth(c, fs)))) + 8)
    : 2;
  const rows = legendRowCount(labels, fs, sidewaysLegendX(cfg, style, catW), cfg.width - 4);
  const legendH = rows > 0 ? rows * (fs * 1.6) + 4 : fs * 0.6;
  const left =
    cfg.height -
    titleHeight(cfg, style) -
    legendH -
    horizontalValueAxisHeight(cfg, style, decor) -
    footnoteH(cfg, style, decor);
  // A plot thinner than a couple of rows of text is not a chart, and a legend that has eaten it names bars
  // nobody can see.
  return left >= fs * 2.5;
}

/**
 * A label drawn just past the END of a sideways bar: `ink` points wide, with its
 * bar ending `reach` of the way along the plot (0 at the baseline, 1 at the far
 * edge).
 */
export interface EndLabel {
  ink: number;
  reach: number;
}

/**
 * The plot, narrowed until every label past a bar's end stands on the chart.
 *
 * The plot gives up exactly the width the labels ask for: a bar that ends short of the edge has room beside it
 * already, so a chart whose totals fit keeps its plot. `fits` asks the question the clip asks (a label begins
 * 3pt past the bar), and a label that fails it sets the plot to the width at which it ends 2pt inside the chart.
 * The strip is capped at a share of the chart; what the cap cannot hold is shrunk or dropped by the layout that
 * draws it (`endLabelFontSize`), never cut.
 *
 * Changes the frame's width only, so everything derived from its y and height (category centres, row pitch, the
 * label sizes the `ends` were measured at) stands.
 */
export function roomForEnds(cfg: ChartConfig, frame: Frame, ends: readonly EndLabel[]): Frame {
  const fits = (e: EndLabel) => frame.x + e.reach * frame.w + 3 + e.ink <= cfg.width + CLIP_SLACK;
  let w = frame.w;
  for (const e of ends) if (e.reach > 0 && !fits(e)) w = Math.min(w, (cfg.width - 2 - frame.x - 3 - e.ink) / e.reach);
  w = Math.max(w, cfg.width * (1 - STRIP_CAP) - frame.x - 2);
  return w < frame.w ? fitPlot(cfg, { ...frame, w }) : frame;
}

/**
 * The size a label drawn just past the end of a sideways bar may take, given where the bar ends (`barEnd`, in
 * chart coordinates): `fs` while it stands on the chart, shrunk to the room there is, and ZERO when it would
 * have to go below `MIN_LABEL_FS`.
 *
 * `roomForEnds` makes the room; this is the last resort when its strip cap stops it, so a total is shrunk or left
 * out, never printed as half of itself. Asked in the clip's own terms.
 */
export function endLabelFontSize(text: string, bold: boolean, fs: number, barEnd: number, canvasW: number): number {
  const fits = (f: number) => barEnd + 3 + textWidth(text, f, bold) <= canvasW + CLIP_SLACK;
  let f = fs;
  while (f > MIN_LABEL_FS && !fits(f)) f = Math.max(MIN_LABEL_FS, f - 0.5);
  return f >= MIN_LABEL_FS && fits(f) ? f : 0;
}

/**
 * A bold total standing just past the end of a sideways bar (`barEnd`), centred on its `row`, at the size
 * `endLabelFontSize` allows, or no node where it cannot be read there.
 */
export function endLabelNode(
  text: string,
  barEnd: number,
  row: number,
  fs: number,
  canvasW: number,
  style: ChartStyle,
  name: string,
): SceneNode | null {
  const fontSize = endLabelFontSize(text, true, fs, barEnd, canvasW);
  if (fontSize <= 0) return null;
  return {
    kind: "text",
    x: barEnd + 3,
    y: row - fontSize * 0.75,
    w: canvasW - barEnd - 3,
    h: fontSize * 1.5,
    text,
    fontSize,
    bold: true,
    color: style.text,
    align: "left",
    valign: "middle",
    name,
  };
}

/** On the config of bars whose lines have an axis of their own: the height of its row of numbers, between the legend and the plot. */
export const STRIP_ABOVE = Symbol("the row of the secondary axis above the plot");

/**
 * Plot rectangle for horizontal (bar) orientation: category labels on the
 * left, value axis at the bottom, totals to the right of the bar ends,
 * series legend row at the top.
 */
export function computeFrameHorizontal(
  cfg: ChartConfig & { [STRIP_ABOVE]?: number },
  style: ChartStyle,
  decor: Decorations,
): Frame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const catW = decor.categoryAxis
    ? Math.min(cfg.width * 0.3, Math.max(0, maxOf(cfg.data.categories.map((c) => textWidth(c, fs)))) + 8)
    : 2;
  // Reserve one row per wrapped legend row: many or long series names on a narrow chart make `legendRow` wrap,
  // and each extra row must push the plot down or the legend draws over the bars. The walk runs at the legend's
  // own x0 (`sidewaysLegendX`) and maxX (cfg.width - 4), as `legendRow` does, so the row counts agree.
  const legendLabels = decor.seriesLabels && horizontalLegendFits(cfg, style, decor) ? legendLabelsFor(cfg, decor) : [];
  const legendRows = legendLabels.length
    ? legendRowCount(legendLabels, fs, sidewaysLegendX(cfg, style, catW), cfg.width - 4)
    : 0;
  const legendH = legendRows > 0 ? legendRows * (fs * 1.6) + 4 : fs * 0.6;
  const strip = cfg[STRIP_ABOVE] ?? 0;
  const valueAxisH = horizontalValueAxisHeight(cfg, style, decor);
  const plotH = cfg.height - titleH - legendH - strip - valueAxisH - footnoteH(cfg, style, decor);
  const unitH = unitRoom(cfg, style, decor, legendH, plotH);
  const totalsW = printsTotals(cfg, decor) ? fs * 4 : fs * 0.8;
  return fitPlot(cfg, {
    x: catW,
    y: titleH + unitH + legendH + strip,
    w: cfg.width - catW - totalsW - 2,
    h: plotH - unitH,
  });
}

/**
 * Whether a crowded axis is better off with every so many of its names than with all of them made small or cut:
 * a reader fills in the days between two dates, and names cut to "2024…" say less than a few whole ones.
 */
function thinsOut(
  cfg: ChartConfig,
  names: readonly string[],
  drawn: readonly string[],
  shrink: number,
  tightest: number,
): boolean {
  const named = names.filter((n) => n.trim());
  // "Q1 22", "Q2 22" or "W1" to "W40": more than a handful of names that differ in their numbers only are a run too.
  const numbered =
    named.length > 6 && new Set(named.map((n) => n.replace(/\d+/g, "#"))).size === 1 && /\d/.test(named[0]);
  // "W10" beside "W11": a W or an M is wider than the average letter the fit is measured with, and there is no narrow one beside it to make up for it.
  if (numbered && maxOf(named.map((n) => (n.match(/[MW]/g) ?? []).length)) * WIDE_LETTER > tightest) return true;
  if (numbered || named.every((n) => lineCount(n) === 1 && parseDateToken(n, cfg.numberFormat?.locale) != null))
    return shrink < THIN_DATES_BELOW || drawn.some((d, i) => d !== names[i]);
  const told = new Set(drawn.filter((d) => d.trim() && d !== "…"));
  return told.size * 2 < new Set(named).size;
}

/** How much wider than an average letter a W or an M is, in ems. */
const WIDE_LETTER = 0.4;

/** Dates are thinned out rather than drawn smaller than this share of the chart's size. */
const THIN_DATES_BELOW = 0.7;

/** Every so many of the names, whole and evenly spaced, from the first on. */
function spacedNames(
  cfg: ChartConfig,
  style: ChartStyle,
  plotX: number,
  all: readonly string[],
  centers: readonly number[],
  y: number,
): SceneNode[] {
  // Where the first one, centred on its column, reaches in under the axis's "0", all are a little smaller and lower.
  const first = all.find((n) => n.trim()) ?? "";
  const under = centers[0] - textWidth(first, style.fontSize) / 2 < plotX;
  const fs = under ? style.fontSize * 0.85 : style.fontSize;
  const out: SceneNode[] = [];
  // Whole, but for one longer than half the chart.
  const names = all.map((n) => clipToWidth(labelLines(n).join(" "), fs, cfg.width / 2));
  const widest = maxOf(names.map((n) => textWidth(n, fs)));
  // The first and the last move in from the chart's edges, and the rest keep that much further apart.
  const apart = widest + fs / 2 + Math.max(0, widest / 2 - centers[0]);
  let last = -Infinity;
  let end = -Infinity;
  names.forEach((name, i) => {
    if (!name.trim() || centers[i] - last < apart) return;
    const w = textWidth(name, fs);
    const x = onCanvas(centers[i], w / 2, cfg.width);
    if (x - w / 2 < end + fs / 2) return;
    out.push({
      kind: "text",
      x: x - w / 2 - 1,
      y: under ? y + style.fontSize * 0.3 : y,
      w: w + 2,
      h: fs * 1.4,
      text: name,
      fontSize: fs,
      color: style.text,
      align: "center",
      valign: "top",
      name: `category-${i}`,
    });
    last = centers[i];
    end = x + w / 2;
  });
  return out;
}

/** The names under the columns or points, in one row at `y`. */
function categoryNameNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: Frame,
  centers: number[],
  y: number,
): SceneNode[] {
  const fs = style.fontSize;
  // Each name's own slot — the same width for all of them unless the centres
  // are uneven (a date-spaced line); see `categoryRooms`.
  const slots = categoryRooms(centers, frame.w, frame.x, frame.x + frame.w);
  const names = cfg.data.categories.map((c) => String(c ?? ""));
  const rooms = slots.map((s) => Math.max(1, s - 2));
  /**
   * One size for the whole axis, small enough that each name fits its slot (a name wider than its slot runs into
   * its neighbours). Shrunk together so the axis reads at one size, then clipped for the name no floor can fit;
   * where the names already fit this is `fs`.
   *
   * A name whose slot is narrower than an ellipsis at the floor is gone at every size, so it has no say in which
   * size that is: with a date-spaced line, two points a day apart would otherwise take every other name on the
   * axis down to the floor with them.
   */
  const catFs = (() => {
    const counts = rooms.map((room) => room >= textWidth("…", 5));
    let f = fs;
    while (f > MIN_LABEL_FS && names.some((c, i) => counts[i] && textWidth(c, f) > rooms[i]))
      f = Math.max(MIN_LABEL_FS, f - 0.5);
    return f;
  })();
  const drawn = names.map((c, i) => clipToWidth(c, catFs, rooms[i]));
  const tightest = minOf(slots.map((s, i) => (names[i].trim() ? s - textWidth(names[i], catFs) : Infinity))) / catFs;
  const spaced = thinsOut(cfg, names, drawn, catFs / fs, tightest)
    ? spacedNames(cfg, style, frame.x, names, centers, y)
    : [];
  if (spaced.length > 1) return spaced;
  return names.map((name, i) => ({
    kind: "text" as const,
    x: centers[i] - slots[i] / 2,
    y,
    w: slots[i],
    // Top-anchored, so a name with a line break grows DOWN by the pitch of its further lines; a name with none
    // keeps its box, even beside one that has.
    h: catFs * 1.4 + extraLinesHeight(lineCount(name), catFs),
    text: drawn[i],
    fontSize: catFs,
    color: style.text,
    align: "center",
    valign: "top",
    name: `category-${i}`,
  }));
}

/** Title, category labels, value axis, gridlines — shared chrome for all cartesian charts. */
export function chromeNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  centers: number[],
  scale?: ValueScale,
  zeroLine = true,
): SceneNode[] {
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  const t = titleNode(cfg, style);
  if (t) nodes.push(t);
  if (decor.gridlines && scale) {
    for (const t of scale.ticks) {
      // The caller's zero line stands there, where it draws one (`zeroLine`).
      if (t === 0 && zeroLine) continue;
      const y = scale.toY(t);
      nodes.push({
        kind: "line",
        x1: frame.x,
        y1: y,
        x2: frame.x + frame.w,
        y2: y,
        stroke: style.gridline,
        strokeWidth: 0.75,
        name: "gridline",
      });
    }
  }
  if (decor.valueAxis && scale) {
    const { marks, ticks, texts: tickTexts, tickScale } = valueTickStrip(cfg, style, decor, frame, scale);
    // Dropped outright when the spacing cannot pay for a LEGIBLE label: a fit with no floor would answer with a
    // stack of one-point labels. The datamarks and gridlines stay, since they still carry the scale.
    const tickLegible = fs * 0.9 * tickScale >= MIN_LABEL_FS;
    // The same answer for the width of the box the labels stand in (the gutter `computeFrame` sized from these
    // labels): 1 for every label where that gutter could be made wide enough; where it could not (the cap on a
    // narrow chart) the axis shrinks together, and a label that would need less than the floor is left out rather
    // than cut.
    const boxW = marks ? frame.x - 6 : frame.x - 4;
    const fit = tickWidthFit(tickTexts, fs * 0.9 * tickScale, boxW);
    // Together with the spacing fit, as one size for the axis. A fit of 1 is an
    // exact multiplication, so a strip that fits keeps every number it had.
    const drawScale = tickScale * fit.scale;
    for (const [ti, t] of ticks.entries()) {
      const y = scale.toY(t);
      if (marks) {
        nodes.push({
          kind: "line",
          x1: frame.x - DATAMARK_LENGTH,
          y1: y,
          x2: frame.x,
          y2: y,
          stroke: style.axis,
          strokeWidth: 1,
          name: "datamark",
        });
      }
      if (!tickLegible || !fit.keep[ti]) continue;
      // Per TICK, not per axis: a squeezed plot puts its topmost ticks in the title's band while the ones below
      // are still well placed. The box grows by this tick's extra lines and stays centred on the tick.
      const grow = extraLinesHeight(lineCount(tickTexts[ti]), fs * 0.9 * drawScale);
      if (printsOnTitle(cfg, style, y - fs * 0.7 * drawScale - grow / 2)) continue;
      nodes.push({
        kind: "text",
        x: 0,
        y: y - fs * 0.7 * drawScale - grow / 2,
        w: boxW,
        h: fs * 1.4 * drawScale + grow,
        text: tickTexts[ti],
        fontSize: fs * 0.9 * drawScale,
        color: style.mutedText,
        align: "right",
        valign: "middle",
        name: "value-axis",
      });
    }
  }
  if (cfg.valueAxisTitle) {
    /**
     * The unit is a SHORT label at the top of the value axis (`ChartConfig.valueAxisTitle`, e.g. `€m`). Its width
     * is clipped to a share of the chart: clipping keeps author text where the other remedies deleted the unit,
     * and the share is of the chart rather than of the axis column because a chart without a value axis has none.
     *
     * The `y` is deliberately NOT floored at the title's ink: that removes the title collisions by moving the unit
     * down into the category names on short charts, and a clamp with no free destination is not a fix. Where the
     * unit belongs on a crowded chart is left undecided.
     */
    const unitFs = fs * 0.95;
    /** At most this share of the chart, so a long unit cannot span it. */
    const room = cfg.width * 0.4;
    /**
     * The unit yields to the title. Both are left-aligned at `x: 0`, so only `y` decides, and `Math.max(0, …)`
     * parks the unit inside the title's band on a chart whose plot cannot start below both. Decided on the INK of
     * the box as drawn, not on boxes (`bandTop < titleHeight` would drop the unit from an ordinary 480x300 chart).
     * Dropping is right here because on such small frames the engine already drops the category names, the axis
     * strip and the legend ("Chrome yields to the title" in docs/MANUAL.md).
     *
     * The thresholds are not sensitive: charts that clear the title and charts that overlap it are several points
     * apart in ink, so any value between them decides every chart the same way.
     */
    // The unit stands on the legend's row, over the one a second axis has between that and the plot.
    const foot = frame.y - ((cfg as { [STRIP_ABOVE]?: number })[STRIP_ABOVE] ?? 0);
    const places = unitLeads(cfg, decor).map((lead) => foot - fs * lead);
    // A plot too low to give the line up keeps the unit close to it, off the title.
    const rise = unitRise(cfg, style);
    const bandTop =
      places.find((over) => over - rise >= titleHeight(cfg, style) - 0.01) ?? Math.max(0, foot - fs * 1.5);
    // The ink of the box as it will ACTUALLY be drawn (the clamped `y`, not the raw one): deciding on the
    // unclamped position drops the unit from short charts that have no title to collide with.
    const unitInkTop = bandTop + fs * 1.4 - unitFs * 1.05 - rise;
    const yieldsToTitle = !!cfg.title && unitInkTop < titleInkBottom(cfg, style);
    /**
     * A unit whose raised lines would leave the canvas yields the same way: a line printed above the chart is on
     * the slide, and a clamp back inside would only move it onto the top tick. A one-line unit cannot ask (its ink
     * top is at least `bandTop + 0.4 * fs`), so only a unit with a break does.
     */
    const offCanvas = rise > 0 && unitInkTop < 0;
    const unitText = yieldsToTitle || offCanvas ? "" : clipToWidth(cfg.valueAxisTitle, unitFs, room);
    // Nothing legible fits: drop rather than push an empty box into the scene.
    if (unitText)
      nodes.push({
        kind: "text",
        x: 0,
        y: bandTop - rise,
        w: Math.min(Math.max(frame.x - 4, textWidth(unitText, fs)), room),
        h: fs * 1.4 + rise,
        text: unitText,
        fontSize: unitFs,
        color: style.mutedText,
        align: "left",
        valign: "bottom",
        name: "value-axis-title",
      });
  }
  const catY = frame.y + frame.h + varianceBandHeight(cfg, decor, style) + 3;
  // The whole strip or none of it: these names share one y, so a chart short enough to push them into the title
  // pushes all of them. The same at the other end: `fitPlot` floors the plot at `MIN_PLOT_SIDE`, so on a frame
  // shorter than that (small multiples can ask for panels a few points tall) the plot's bottom edge, where this
  // strip is placed from, is already past the foot of the chart, and a name printed under the chart is on the
  // slide. `catInk` is the ink of the LAST line of the tallest name (`categoryAxisHeight` priced those lines into
  // the strip).
  const catInk = catY + fs * 1.21 + extraLinesHeight(categoryLines(cfg), fs);
  if (decor.categoryAxis && !printsOnTitle(cfg, style, catY) && catInk <= cfg.height) {
    pushAll(nodes, categoryNameNodes(cfg, style, frame, centers, catY));
  }
  return nodes;
}

/** Baseline (zero line) — drawn on top of columns, think-cell style. */
export function baselineNode(frame: Frame, y: number, style: ChartStyle): SceneNode {
  return {
    kind: "line",
    x1: frame.x,
    y1: y,
    x2: frame.x + frame.w,
    y2: y,
    stroke: style.axis,
    strokeWidth: 1,
    name: "baseline",
  };
}
