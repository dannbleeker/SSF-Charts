/**
 * The right-hand gutter in which an upright chart names its series, and the
 * rules for which series get a name. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Series } from "../types";
import { extraLinesHeight, lineCount, maxLineCount, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { seriesColor } from "../style";
import { MIN_LABEL_FS, titleHeight, type Frame } from "./frame";

/**
 * Does a series that drew NO mark in the last column still get its name in the
 * right-hand gutter? Yes when it carries data anywhere and is not a spacer.
 *
 * The gutter is where an upright chart names its series — there is no legend
 * upright — and each name is anchored to the series' mark in the LAST category.
 * A series whose last cell is blank (a product discontinued before the final
 * period, a period not yet reported), or a measured 0 on a bar kind, has no mark
 * there, so its anchor stayed null, `seriesLabelNodes` filtered it out, and a
 * series that was drawn in every earlier column was named NOWHERE. Measured
 * 2026-10-24 on `Legacy [30, 20, blank]` at 480x300 and 960x540: stacked,
 * clustered, stacked100, line, mekko and the columns of a combo all drew its two
 * marks and no name. `test/combo.test.ts` is plain that this is not cosmetic: "A
 * series with no name anywhere on the chart is not a cosmetic problem".
 *
 * A series with no data at all stays unnamed, as it was — it draws nothing for
 * the name to point at — and so does a transparent spacer, which is a gap in the
 * stack and not a series anybody reads.
 */
export function namesWithoutMark(s: Series, fill: string): boolean {
  return fill !== "transparent" && s.values.some((v) => v != null);
}

/**
 * Where a stacked or clustered series with no mark in the last column is named:
 * at the level it would have stood on there, which is the answer the area kind
 * has always given for a blank last cell (`lastSegMid` from a zero-height band)
 * and keeps the gutter in stack order. A stack's level is the running top of the
 * stack below it; every clustered bar stands on the baseline.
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
  color: string;
  y: number | null;
  /** Node name to emit. Omitted for a config's own series — see below. */
  nodeName?: string;
}

/**
 * Right-hand series labels at the last column's segment midpoints,
 * greedily pushed apart so they never overlap (think-cell placement).
 */
export function seriesLabelNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: { x: number; y: number; w: number; h: number },
  midYs: (number | null)[],
  /**
   * Names that belong in this gutter but are NOT in `cfg.data.series`.
   *
   * A combo's lines are the whole of it. They are drawn after the columns and
   * share this strip of canvas, and until 2026-08-28 they were placed by their
   * own code afterwards — so this function spread the columns to fill a gutter
   * it thought it had to itself, and the global de-collision pass then inherited
   * ten labels in a strip sized for seven with only "up" available. It pushed
   * four of them 24 points and closed one pitch to 2.8, which is an overlap this
   * function had deliberately prevented.
   *
   * Passing them here is the fix: one spread over every name in the gutter, so
   * the pitch is honest and de-collision has nothing to do — which is what the
   * comments below always claimed.
   */
  extra: GutterName[] = [],
): SceneNode[] {
  const fs = style.fontSize;
  const lineH = fs * 1.35;
  /** Font the labels are actually drawn at — reduced only if they must be spread. */
  let labelFs = fs;
  /**
   * NAMED BEFORE SORTING, and that is deliberate. A config's own series are
   * emitted as `series-label-<n>` where n is their position DOWN THE GUTTER, not
   * their index in the datasheet — which is what this function has always done,
   * so numbering them here keeps every existing name identical. The extras carry
   * their own names, so interleaving them cannot renumber the columns.
   */
  const own: GutterName[] = cfg.data.series
    .map((s, i) => ({
      name: s.scenario ? `${s.name} (${s.scenario})` : s.name,
      color: seriesColor(style, i, s.color),
      y: midYs[i],
    }))
    .filter((e) => e.y != null)
    .sort((a, b) => (a.y as number) - (b.y as number))
    .map((e, i) => ({ ...e, nodeName: `series-label-${i}` }));
  const entries = [...own, ...extra]
    .filter((e): e is GutterName & { y: number } => e.y != null)
    .sort((a, b) => a.y - b.y);
  /**
   * How tall each name's block is, and so how far apart two neighbours' centres
   * must be: `lineH` for a one-line name, with the pitch of every further line on
   * top for a name that holds a line break (Alt+Enter in a series-name cell). It
   * was `lineH` for all of them, so two broken names were pitched 13.5pt apart
   * and drew 24pt of ink each — the second line of one across the first of the
   * next. Priced at `fs`, not at the size the names end up drawn at: the shrink
   * below can only make a name smaller than this. For names with no break the
   * two are `lineH` and `lineH`, whose mean is `lineH` exactly.
   */
  const boxH = (e: GutterName) => lineH + extraLinesHeight(lineCount(e.name), fs);
  const gapBetween = (a: GutterName, b: GutterName) => (boxH(a) + boxH(b)) / 2;
  // Push overlapping labels apart, then clamp back into the frame.
  for (let i = 1; i < entries.length; i++) {
    const need = gapBetween(entries[i - 1], entries[i]);
    if (entries[i].y - entries[i - 1].y < need) entries[i].y = entries[i - 1].y + need;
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
    // Only the BOTTOM was clamped, so the upward propagation walked straight
    // past the canvas top: twelve series on a 240×160 chart put two labels at
    // negative y, and thirty on a 400×300 put the topmost at −123. `collide.ts`
    // refuses to nudge a label off the top for the reason that applies here too
    // — an overlapping label still reads, an off-canvas one is lost — but it
    // only moves labels UP, so it cannot rescue one already emitted above the
    // canvas. Spread evenly over the band when the gap cannot be honoured,
    // which is what `layoutSlope.place()` does after the same discovery.
    //
    // The floor is the TITLE's bottom, not the canvas top. These labels sit in
    // the right-hand gutter, so moving them down cannot land them on the plot —
    // but the title is a FULL-WIDTH band, and on six kinds the upward
    // propagation walked the topmost label into the middle of it, at a size
    // where a reader sees the two texts crossed rather than one clamped. It is
    // the same "cannot honour the gap" case the canvas-top branch already
    // handles, so it takes the same answer: spread over the band that IS
    // available, and shrink to it.
    // Each end holds half ITS OWN block, so a name with a line break at either
    // end of the gutter keeps its first and last line on the canvas.
    const lastH = boxH(entries[entries.length - 1]) / 2;
    const bottom = Math.max(lastH, Math.min(frame.y + frame.h, cfg.height - lastH));
    // Clamped at `bottom` so the band can never invert. With no title this is
    // `lineH / 2` and both the test and the spread are exactly as before.
    const top = Math.min(titleHeight(cfg, style) + boxH(entries[0]) / 2, bottom);
    if (entries[0].y < top) {
      const step = entries.length > 1 ? (bottom - top) / (entries.length - 1) : 0;
      // The shrink below is floored at MIN_LABEL_FS, so a band too short to give
      // every label a line of its own does not get one by shrinking — it gets
      // labels pitched CLOSER than their own height, which is the overlap the
      // shrink exists to prevent. At the limit the band has no height at all
      // (`top === bottom`, a short frame whose title has eaten the gutter) and
      // every label is placed at the SAME POINT: three series names drawn on
      // top of one another, the reader seeing one of them and having no way to
      // know which line it names. `collide.ts` cannot rescue them either — its
      // nudge only goes up, all of them want the same place, and they exhaust
      // the budget still stacked.
      //
      // So past that floor the labels are DROPPED, which is the answer every
      // other reservation in this engine already gives when it cannot be paid
      // for (the radar's ticks, the sunburst's ring, the pie's outside labels):
      // a label that cannot be told apart from its neighbour is not a label,
      // and a chart visibly missing its series names is honest where a stack of
      // hidden ones is not. Only for two or more — a single label overlaps
      // nothing, so the pitch says nothing about it.
      // A name's block, per point of font: the 1.25 this has always allowed a
      // one-line name, and a pitch for every further line of the tallest. The
      // spread is even, so the tallest name is the one the step must hold.
      const block = 1.25 + extraLinesHeight(maxLineCount(entries.map((e) => e.name)), 1);
      if (entries.length > 1 && step < MIN_LABEL_FS * block) return [];
      entries.forEach((e, i) => (e.y = top + i * step));
      // Spread AND shrunk, because a spread alone trades one defect for a worse
      // one. The step here is by definition below the gap the labels wanted, so
      // every neighbouring pair overlaps — and `series-label-` is in
      // `collide.ts`'s MOVABLE list, whose nudge only goes UP. It therefore
      // pushed each label past the one above it and returned them REORDERED:
      // every label on the canvas, each naming the wrong line. An unreadably
      // small label is a bad chart; a legible label naming someone else's line
      // is a wrong one. Shrink to the step so nothing overlaps and the
      // de-collision pass has nothing to do.
      labelFs = Math.max(MIN_LABEL_FS, Math.min(fs, step / block));
    }
  }
  const x = frame.x + frame.w + 4;
  // The gutter these sit in is reserved from the series names, but the
  // reservation is capped — so on a chart too narrow to pay for it the names
  // ran off the RIGHT edge, by 20pt on a 120pt-wide stacked column. This
  // function already shrinks for vertical crowding a few lines up; it never
  // asked whether a name FITS the gutter it is being put in.
  //
  // Shrunk together and then clipped, for the reason the vertical case gives
  // and one more: labels that differ in size read as a hierarchy that is not
  // there. Taken as a minimum with the crowding font so neither fix can undo
  // the other, and last-resort in both directions, so a chart whose names
  // already fit is untouched.
  const room = Math.max(1, cfg.width - x);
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
    };
  });
}
