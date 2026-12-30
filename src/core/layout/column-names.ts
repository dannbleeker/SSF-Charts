/**
 * The right-hand gutter in which an upright chart names its series, and the
 * rules for which series get a name. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Series } from "../types";
import { extraLinesHeight, lineCount, maxLineCount, textWidth, type SceneNode, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { seriesColor } from "../style";
import { chipPaint } from "./column-legend";
import { clusteredApart, MIN_LABEL_FS, nameChipW, printedSeriesName, titleHeight, type Frame } from "./frame";
import { segmentOrder } from "./segment-order";

/**
 * Does a series that drew NO mark in the last column still get its name in the right-hand gutter? Yes when it carries
 * data anywhere and is not a spacer. The gutter is where an upright chart names its series (there is no legend
 * upright), each name anchored to the series' mark in the LAST category; a series whose last cell is blank, or a
 * measured 0 on a bar kind, has no mark there and would be named nowhere. A series with no data at all stays unnamed
 * (nothing to point at), and so does a transparent spacer, which is a gap in the stack.
 */
export function namesWithoutMark(s: Series, fill: string): boolean {
  return fill !== "transparent" && s.values.some((v) => v != null);
}

/**
 * Where a stacked or clustered series with no mark in the last column is named: at the level it would have stood on
 * there, as the area kind does for a blank last cell, which keeps the gutter in stack order. A stack's level is the
 * running top of the stack below it; every clustered bar stands on the baseline.
 */
export function unmarkedAnchor(
  s: Series,
  fill: string,
  H: boolean,
  frame: Frame,
  qOf: (v: number) => number,
  level: number,
): number | null {
  if (!namesWithoutMark(s, fill)) return null;
  return H ? frame.x + qOf(level) : frame.y + frame.h - qOf(level);
}

/** One name in the right-hand gutter, before it is spread. */
export interface GutterName {
  name: string;
  /** The chip before the name, where the columns stand side by side (`nameChipW`): the series, and how its columns are painted. */
  chip?: TextNode["swatch"];
  y: number | null;
  /** Node name to emit. Omitted for a config's own series — see below. */
  nodeName?: string;
}

/** `name` on two lines, broken at the space nearest its middle, or as it is where it has none or a line break already. */
function onTwoLines(name: string): string {
  if (lineCount(name) > 1) return name;
  const mid = name.length / 2;
  const before = name.lastIndexOf(" ", mid);
  const after = name.indexOf(" ", mid);
  const at = after < 0 || (before > 0 && mid - before <= after - mid) ? before : after;
  return at > 0 ? `${name.slice(0, at)}\n${name.slice(at + 1)}` : name;
}

/**
 * Right-hand series labels at the last column's segment midpoints, greedily pushed apart so they never overlap.
 */
export function seriesLabelNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: { x: number; y: number; w: number; h: number },
  midYs: (number | null)[],
  /**
   * Names that belong in this gutter but are NOT in `cfg.data.series`, such as a combo's lines. They share this strip
   * of canvas, so they are spread together with the columns: one spread over every name in the gutter keeps the
   * pitch honest and leaves de-collision nothing to do.
   */
  extra: GutterName[] = [],
): SceneNode[] {
  /**
   * Named BEFORE SORTING: a config's own series are emitted as `series-label-<n>` where n is their position DOWN THE
   * GUTTER, not their datasheet index, and the extras carry their own names, so interleaving them cannot renumber
   * the columns.
   */
  const chips = nameChipW(cfg, style) > 0;
  const drawn = cfg.data.series.flatMap((s, si) => {
    const color = seriesColor(style, si, s.color);
    const chip =
      chips && color !== "transparent" ? { ...chipPaint(cfg, style, color, s), name: `legend-chip-${si}` } : undefined;
    return midYs[si] == null ? [] : [{ name: printedSeriesName(s), y: midYs[si], chip, si }];
  });
  // Names with no mark in the last column share one level, and are read as the stack is: its last part on top. Lines are no
  // stack, and stay in the order of the sheet.
  const place: number[] = cfg.data.series.map((_, si) => -si);
  const stack = cfg.kind === "line" ? [] : cfg.data.series;
  segmentOrder(cfg.segmentOrder, stack, cfg.data.categories.length - 1).forEach((si, i) => (place[si] = i));
  const down = [...drawn].sort((a, b) => a.y - b.y || place[b.si] - place[a.si]);
  // Clustered columns are named in their own order: the heights of the last ones say nothing of whose name stands where.
  const own: GutterName[] = (clusteredApart(cfg) ? drawn : down).map(({ name, chip }, i) => ({
    name,
    chip,
    y: down[i].y,
    nodeName: `series-label-${i}`,
  }));
  const entries = [...own, ...extra]
    .filter((e): e is GutterName & { y: number } => e.y != null)
    .sort((a, b) => a.y - b.y);
  const oneLine = placeNames(cfg, style, frame, entries);
  // A name too wide for the gutter is drawn on two lines where that keeps the names larger than one line would.
  const room = gutterRoom(cfg, style, frame);
  if (!entries.some((e) => textWidth(e.name, style.fontSize) > room)) return oneLine;
  const twoLines = placeNames(
    cfg,
    style,
    frame,
    entries.map((e) => (textWidth(e.name, style.fontSize) > room ? { ...e, name: onTwoLines(e.name) } : e)),
  );
  return (twoLines[0]?.fontSize ?? 0) > (oneLine[0]?.fontSize ?? 0) ? twoLines : oneLine;
}

/** The width a name in the gutter has. */
const gutterRoom = (cfg: ChartConfig, style: ChartStyle, frame: { x: number; w: number }) =>
  Math.max(1, cfg.width - (frame.x + frame.w + 4 + nameChipW(cfg, style)));

/** The names of the gutter, top first, spread so none stands on another and drawn at the one size that fits them all. */
function placeNames(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: { x: number; y: number; w: number; h: number },
  names: readonly (GutterName & { y: number })[],
): TextNode[] {
  const entries = names.map((e) => ({ ...e }));
  const fs = style.fontSize;
  const lineH = fs * 1.35;
  /** Font the labels are actually drawn at — reduced only if they must be spread. */
  let labelFs = fs;
  /**
   * How tall each name's block is, and so how far apart two neighbours' centres must be: `lineH` for a one-line name,
   * plus the pitch of every further line for a name with a line break (Alt+Enter in a series-name cell). Priced at
   * `fs`, not the size the names end up drawn at, since the shrink below can only make a name smaller.
   */
  const boxH = (e: GutterName) => lineH + extraLinesHeight(lineCount(e.name), fs);
  const gapBetween = (a: GutterName, b: GutterName) => (boxH(a) + boxH(b)) / 2;
  // Push overlapping labels apart, then clamp back into the frame.
  const spreadDown = () => {
    for (let i = 1; i < entries.length; i++) {
      const need = gapBetween(entries[i - 1], entries[i]);
      if (entries[i].y - entries[i - 1].y < need) entries[i].y = entries[i - 1].y + need;
    }
  };
  spreadDown();
  // The floor is the TITLE's bottom, not the canvas top: the title is a full-width band, and walking the topmost label into it would
  // cross the two texts.
  const lastH = entries.length ? boxH(entries[entries.length - 1]) / 2 : 0;
  const bottom = Math.max(lastH, Math.min(frame.y + frame.h, cfg.height - lastH));
  // Clamped at `bottom` so the band can never invert.
  const top = entries.length ? Math.min(titleHeight(cfg, style) + boxH(entries[0]) / 2, bottom) : 0;
  // A tall name beside the topmost mark reaches over it: the names go down, as far as they push each other.
  if (entries.length && entries[0].y < top) {
    entries[0].y = top;
    spreadDown();
  }
  const overflow = entries.length
    ? entries[entries.length - 1].y + boxH(entries[entries.length - 1]) / 2 - (frame.y + frame.h)
    : 0;
  if (overflow > 0) {
    for (const e of entries) e.y -= overflow;
    for (let i = entries.length - 2; i >= 0; i--) {
      const need = gapBetween(entries[i], entries[i + 1]);
      if (entries[i + 1].y - entries[i].y < need) entries[i].y = entries[i + 1].y - need;
    }
    // Only the BOTTOM was clamped, so the upward propagation could walk past the canvas top. Where the gap cannot be honoured, spread evenly over the band that IS available and shrink to it
    // (`collide.ts` only moves labels up, so it cannot rescue one already above the canvas). Each end holds half ITS
    // OWN block, so a name with a line break at either end keeps its first and last line on the canvas.
    if (entries[0].y < top) {
      const step = entries.length > 1 ? (bottom - top) / (entries.length - 1) : 0;
      // The shrink below is floored at MIN_LABEL_FS, so a band too short to give every label a line of its own would
      // pitch them CLOSER than their height, down to the same point. Past that floor the labels are DROPPED: a label
      // that cannot be told apart from its neighbour is not a label, and a chart visibly missing its series names is
      // honest where a stack of hidden ones is not. Only for two or more: a single label overlaps nothing.
      // A name's block, per point of font: the 1.25 a one-line name has always allowed, plus a pitch for every further
      // line of the tallest. The spread is even, so the tallest name is the one the step must hold.
      const block = 1.25 + extraLinesHeight(maxLineCount(entries.map((e) => e.name)), 1);
      if (entries.length > 1 && step < MIN_LABEL_FS * block) return [];
      entries.forEach((e, i) => (e.y = top + i * step));
      // Spread AND shrunk: the step is below the gap the labels wanted, so every neighbouring pair overlaps, and
      // `series-label-` is in `collide.ts`'s MOVABLE list, whose nudge only goes UP and would return the labels
      // REORDERED, each naming the wrong line. Shrink to the step so nothing overlaps.
      labelFs = Math.max(MIN_LABEL_FS, Math.min(fs, step / block));
    }
  }
  const x = frame.x + frame.w + 4 + nameChipW(cfg, style);
  // The gutter is reserved from the series names but the reservation is capped, so on a narrow chart the names would
  // run off the right edge. Shrunk together and then clipped (labels that differ in size read as a hierarchy that is
  // not there), as a minimum with the crowding font so neither fix undoes the other.
  const room = gutterRoom(cfg, style, frame);
  let nameFs = labelFs;
  while (nameFs > MIN_LABEL_FS && entries.some((e) => textWidth(e.name, nameFs) > room))
    nameFs = Math.max(MIN_LABEL_FS, nameFs - 0.5);
  return entries.map((e) => {
    // Centred on the mark it names, so a name with a line break grows both ways.
    const h = lineH + extraLinesHeight(lineCount(e.name), nameFs);
    return {
      kind: "text" as const,
      x,
      y: e.y - h / 2,
      w: room,
      h,
      text: clipToWidth(e.name, nameFs, room),
      fontSize: nameFs,
      color: style.text,
      align: "left" as const,
      valign: "middle" as const,
      // Assigned above, before the sort, so an extra cannot renumber a column.
      name: e.nodeName ?? "series-label",
      ...(e.chip ? { swatch: e.chip } : {}),
    };
  });
}
