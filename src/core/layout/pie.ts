import type { ChartConfig, ChartStyle, Decorations } from "../types";
import {
  cutName,
  clipTextToFrame,
  contrastInk,
  polar,
  textWidth,
  type LineNode,
  type SceneNode,
  type TextNode,
  type WedgeNode,
} from "../scene";
import { tightBox } from "../collide";
import { formatNumber, resolveFormat } from "../format";
import { lineMeetsBox } from "./line-labels";
import { MIN_LABEL_FS, READABLE_FS, footnoteH, titleHeight, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import { layoutGauge } from "./pie-gauge";
import {
  breakoutLabelSizes,
  clearDrawnLabels,
  fitSliceLabel,
  isRightHalf,
  leaderNode,
  ringAnchors,
  sliceLabeller,
  type RingLabel,
} from "./pie-labels";
import { MAX_SHIFT_BOXES, placeOutsideLabels, type LabelPlan } from "./pie-spread";
import { planInside, type InsidePlace, type InsidePlan, type InsideSlice } from "./pie-inside";
import { pairsOutOfOrder, slicesLabelledOverWedges } from "./pie-collide";
import {
  dropSpeckLeaders,
  leaderField,
  routeLeaders,
  trimLeadersAtLabels,
  trimLeadersAtWedges,
  type LeaderJob,
} from "./pie-leaders";
import { maxOf, pushAll } from "../agg";

/** One drawn slice: its value and the category it is (or "other", the collapsed breakout). */
type Slice = { v: number; c: number | "other" };

/** What the pie draws, before any geometry: the slices and the numbers they carry. */
interface PieModel {
  values: number[];
  /** The honest sum shown in the doughnut hole. */
  total: number;
  /** `total`, guarded for the angle maths: all-zero data used to display the fallback "1" as the headline number. */
  denom: number;
  fmt: ReturnType<typeof resolveFormat>;
  doughnut: boolean;
  /** The category indices collapsed into one "Other" slice and detailed in a stacked bar beside the pie. */
  breakout: number[];
  hasBreakout: boolean;
  otherSum: number;
  slices: Slice[];
  /** Variable-radius pie: the metric each slice's radius encodes, and the largest of it. Null for a plain pie. */
  radius: { vals: (number | null)[]; max: number } | null;
}

/** Where the ring sits in the frame, and how big the labels around it may be. */
interface PieFrame {
  titleH: number;
  footH: number;
  cx: number;
  cy: number;
  r: number;
  /** A doughnut's hole; 0 for a pie. */
  holeR: number;
  /** The largest an outside label may be, given the band the frame leaves for it. */
  outerFs: number;
  /** The outer labels fit at all; below the floor the ring is dropped and the arc takes the room. */
  outerLabelsFit: boolean;
}

/** A slice's label; `name` stands in for the category name (a name cut short to make the label fit). */
type SliceText = (v: number, c: number | "other", name?: string) => string;

/** The slices a pie draws, and the numbers its geometry and labels are judged on. */
function pieModel(
  cfg: ChartConfig,
  values: number[],
  total: number,
  fmt: ReturnType<typeof resolveFormat>,
  doughnut: boolean,
): PieModel {
  const { data } = cfg;
  const denom = total || 1;
  // Bar-of-pie breakout: these category indices collapse into one "Other"
  // slice, detailed in a stacked bar on the right (pie only).
  const breakout = !doughnut
    ? [...new Set((cfg.pie?.breakout ?? []).filter((c) => c >= 0 && c < values.length && values[c] > 0))]
    : [];
  const hasBreakout = breakout.length > 0;
  // Variable-radius pie: angle still encodes the first series, radius encodes a
  // second metric — a "Radius" datasheet row (or the second series). Pie only.
  const radiusRow = data.series.find((s) => /^radius$/i.test(s.name.trim()))?.values;
  const radiusVals = radiusRow ?? (cfg.pie?.variableRadius ? data.series[1]?.values : undefined);
  const varR = !!radiusVals && !doughnut && !hasBreakout;
  // `|| 1` guards only the all-zero Radius row. The floor of 1 that stood here also
  // scaled any pie whose radius metric is below 1 against 1, so a Radius of 0.4 /
  // 0.8 drew its slices at 0.70r / 0.90r where 40 / 80 drew 0.75r / 1.00r — the
  // unit decided how much of the ring the largest slice reached.
  const radius = varR
    ? { vals: radiusVals!, max: Math.max(0, maxOf(radiusVals!.map((v) => Math.max(0, v ?? 0)))) || 1 }
    : null;
  // Slice list: with a breakout, the collapsed categories become one muted
  // "Other" slice drawn last, and the pie rotates so Other faces the bar
  // (its midpoint at 3 o'clock).
  const otherSum = breakout.reduce((a, c) => a + values[c], 0);
  const slices: Slice[] = [
    ...values.map((v, c) => ({ v, c: c as number | "other" })).filter((s) => !breakout.includes(s.c as number)),
    ...(hasBreakout ? [{ v: otherSum, c: "other" as const }] : []),
  ];
  return { values, total, denom, fmt, doughnut, breakout, hasBreakout, otherSum, slices, radius };
}

/** The angle the first slice starts at: 12 o'clock, or rotated so a breakout's "Other" faces 3 o'clock. */
const startAngle = (m: PieModel) => (m.hasBreakout ? 90 + ((m.otherSum / m.denom) * 360) / 2 : 0);

/**
 * Where the ring sits and how much of the frame its labels may take.
 *
 * `LABEL_SHARE` is how much of a half-extent the outer labels may take from the arc.
 *
 * The margins they want are flat — `fs * 7` either side for the text and
 * `fs * 2.2` above and below for the ring — so on a small frame they are most
 * of it: a pie under ~140pt wide once had nothing left and fell to the 1pt
 * floor below, a 2pt dot with four labels drawn around it.
 *
 * Paying that bill ALL AT ONCE is what this share replaces. The margins used
 * to be taken in full the moment the frame could afford them, so the arc
 * collapsed at the threshold: growing a chart from 160 to 170 points wide took
 * its radius from 75 to 15, and a 280pt-wide pie was no bigger than a 160pt
 * one. A chart that gets SMALLER as its frame grows is the kind of thing a
 * user reads as a bug, because it is one.
 */
function pieFrame(cfg: ChartConfig, style: ChartStyle, decor: Decorations, m: PieModel): PieFrame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const cx = m.hasBreakout ? cfg.width * 0.3 : cfg.width / 2;
  const cy = titleH + (cfg.height - titleH - footH) / 2;
  const availH = cfg.height - titleH - footH;
  const LABEL_SHARE = 0.5;
  const halfH = availH / 2;
  /**
   * The horizontal margin is SOFT: an outer label is clipped to the room it
   * actually gets (see `room` in `sliceLabel`), so the margin can be any size and
   * the labels simply say less. Capping it is therefore all this axis needs — the
   * arc grows monotonically with the frame, and above ~280pt the full `fs * 7`
   * fits inside the share and nothing moves at all.
   */
  const marginX = Math.min(fs * 7, cfg.width * 0.5 * LABEL_SHARE);
  /**
   * The vertical one is HARD in a way the horizontal is not: a label above or
   * below the ring has nowhere to go, and clipping its text does not make it any
   * shorter. What DOES make the band shorter is drawing the labels smaller, and
   * the band is `outerFs * 2.2` — so the size the ring is drawn at is what pays
   * for it, and this axis becomes a slope rather than a step too.
   *
   * Shrink-then-drop, which is the same order the inside labels take (see
   * `insideLabelFs`) and the funnel's rows and the butterfly's names before them.
   * Below the 5pt floor the ring is dropped outright and the arc takes the room,
   * because a label nobody can read is not worth the chart it displaced — the
   * answer the radar's web and the sunburst's ring give to the same question.
   *
   * `LABEL_SHARE` means the same thing on both axes — what the LABELS may take —
   * which is worth stating because the two spend it differently and the senses
   * are easy to invert. At 0.5 an inverted one is numerically identical, so the
   * mistake would not show up until somebody tuned the constant and found the
   * arc gaining width and losing height from the same edit.
   *
   * That leaves one residual step of about 6 points, where the floor is crossed
   * at a frame roughly 66pt tall. It is inherent to having a floor at all, and
   * it replaces a 17-point one; the horizontal step it sits beside was 60.
   */
  const outerFs = Math.min(fs, (halfH * LABEL_SHARE) / 2.2);
  const outerLabelsFit = outerFs >= MIN_LABEL_FS;
  const rWidth = m.hasBreakout ? cfg.width * 0.24 : cfg.width * 0.5 - marginX;
  const rHeight = halfH - (outerLabelsFit ? outerFs * 2.2 : fs * 0.5);
  // Floor at a positive radius: on a very narrow/short frame the terms above go
  // negative, which would mirror wedges through the centre and hand the doughnut
  // hole negative radii. Every sibling round chart (gauge, sunburst, radar)
  // clamps the same way.
  /**
   * AND THE EXPLODE OFFSET COMES OUT OF THE RADIUS, not out of the reservation.
   *
   * An exploded slice is pushed `rr * 0.08` along its own midline, and both its
   * arc and its outside label go with it — so the label anchored on the moved
   * centre sits 8% of the radius beyond the band `rHeight` reserved for it, and
   * on a 960x540 doughnut that is 9.6pt below the chart. Shrinking the radius by
   * the same 8% puts the moved slice back inside the envelope the un-exploded
   * one had. A pie with no exploded slice is untouched.
   */
  const explodes = (cfg.pie?.explode?.length ?? 0) > 0;
  const r = Math.max(1, Math.min(rWidth, rHeight) / (explodes ? 1.08 : 1));
  // A doughnut is a RING: its slices stop at the hole's edge instead of running to
  // the centre under a disc painted over them. That disc was filled with
  // `style.background` (white by default) — an opaque 129pt patch on the user's
  // real slide wherever the slide is not white, which the pane's own white canvas
  // hides and no setting reaches. All three renderers draw annular wedges (the
  // gauge and the sunburst already use them), so the hole is simply not drawn.
  const holeR = m.doughnut ? r * 0.55 : 0;
  return { titleH, footH, cx, cy, r, holeR, outerFs, outerLabelsFit };
}

/**
 * The width of the chord across a slice at the radius its label sits on: the size the inside labels were first
 * shrunk to. It is only the UPPER bound of the size now (`planInside` measures the ink against the wedge itself),
 * since a chord is the width of a line at right angles to the wedge and a label lies along the page.
 */
const insideChord = (r: number, spanDeg: number) => 2 * (r * 0.62) * Math.sin((Math.min(spanDeg, 180) * Math.PI) / 360);

/**
 * One size for every inside label, small enough that each fits its own slice.
 *
 * These were drawn at the chart font and fitted to nothing: a name wider than
 * its own wedge ran across the neighbouring slices, and on a small frame past
 * the edge of the chart, where the frame clip cut it to an ellipsis. Both the
 * preview and the deck showed "mericas 38…" on a 200x150 pie.
 *
 * Shrunk TOGETHER, the way the funnel's rows and the butterfly's category names
 * are: a pie whose labels are each at a different size reads as a mistake
 * rather than as a fit. Only slices big enough to GET an inside label take
 * part, which is what bounds it — a thin slice is labelled outside and cannot
 * drag the rest down with it.
 *
 * Last resort, like its siblings: at any size where the labels already fit this
 * is `fs` and nothing moves, which is every pie at 300x200 and above.
 */
function insideLabelFs(m: PieModel, sliceText: SliceText, r: number, fs: number, enabled: boolean): number {
  if (m.doughnut || m.radius || !enabled) return fs;
  const wants = m.slices
    .map(({ v, c }) => ({ span: (v / m.denom) * 360, text: sliceText(v, c) }))
    .filter((w) => w.span >= 30);
  let f = fs;
  while (f > 5 && wants.some((w) => textWidth(w.text, f) > insideChord(r, w.span))) f -= 0.5;
  return f;
}

/**
 * How big each OUTSIDE label may be, given the one next to it. `null` drops it.
 *
 * WHY THIS EXISTS. An outside label's only fit rule was `room` in `sliceLabel` —
 * horizontal distance to the frame edge — which cannot see a neighbour. With
 * a handful of slices that never mattered; at 24 it is 46 of this project's 75
 * known text overlaps, because adjacent labels sit two or three points apart
 * vertically and each one thinks it has the whole margin to itself.
 *
 * De-collision is NOT the fix here, and the reason is written in `collide.ts`:
 * `resolveLabelCollisions` nudges upward only, and pie labels are not in
 * `MOVABLE` precisely because a nudge past a neighbour would leave the label
 * beside the wrong wedge with its leader line pointing at it. "A label that
 * names someone else's line" is the failure that file exists to prevent.
 *
 * So: SHRINK, THEN DROP — the order this file already takes for the whole
 * ring, for inside labels, and that the funnel's rows and the butterfly's
 * names take before it (`neighbourBudget`) — and the smallest slices lose their
 * labels first: a dropped label is put back, largest share first, where the
 * labels that stand leave it room (`placeOutsideLabels`). Where a SMALL slice
 * has none on its own height, its label may hang a little way along its side,
 * keeping its order and with its leader running to it, so a wedge is not left
 * without a name; nothing passes a neighbour, so nothing ends up beside the
 * wrong slice. The wedges are all still drawn, so no data leaves the chart.
 *
 * AN ESTIMATE, judged from the full radius round the un-moved centre — which
 * is where every label is drawn unless its slice is exploded (a variable-radius pie hangs them on the ring's outer
 * edge, `outerRadius`, which is that radius). An exploded slice's label is checked again once drawn, by
 * `clearDrawnLabels` at the end of the layout; the budget is left as it is so that a chart it already got right does
 * not move.
 */
function outsideLabelBudget(m: PieModel, f: PieFrame, ctx: SliceCtx): LabelPlan {
  if (!f.outerLabelsFit) return { size: m.slices.map(() => null), dy: m.slices.map(() => 0) };
  const radius = f.r + f.outerFs * 0.8;
  const anchors = ringAnchors(
    m.slices.map((s) => s.v),
    m.denom,
    360,
    startAngle(m),
    f.cx,
    f.cy,
    radius,
  );
  const outside = m.slices.map((_, i) => !ctx.insidePlan.at[i]);
  // Whether a label's whole text fits the width left beside the ring at the height it would hang at: a crowd
  // is not squeezed to a size that cuts a name its room would have held (a name nothing holds is cut as ever).
  const texts = m.slices.map(({ v, c }) => ctx.sliceText(v, c));
  const roomAt = (i: number, y: number) => {
    const dx = Math.sqrt(Math.max(0, radius * radius - (y - f.cy) ** 2));
    const x = f.cx + (anchors[i].right ? dx : -dx);
    return Math.max(ctx.style.fontSize, (anchors[i].right ? ctx.cfg.width - x : x) - 4);
  };
  const fits = (i: number, y: number, size: number) =>
    textWidth(texts[i], size) <= roomAt(i, y) + 0.5 ||
    textWidth(texts[i], MIN_LABEL_FS) > roomAt(i, anchors[i].y) + 0.5;
  // A crowd is never drawn larger than the names inside the wedges of the same pie: on a narrow chart those are
  // squeezed to a few points, and outside names twice their size would read as the ones that matter.
  const cap = outside.every(Boolean) ? f.outerFs : Math.max(MIN_LABEL_FS, Math.min(f.outerFs, ctx.insidePlan.fs));
  return placeOutsideLabels(anchors, f.outerFs, 1.25, f.cy - radius, f.cy + radius, outside, fits, cap, ctx.shiftBoxes);
}

/**
 * Which labels go inside their wedge, at what size and where (`planInside`), and which hang outside: only a slice of a
 * plain pie that is at least 30 degrees wide is a candidate, and one whose label cannot be made to lie inside it goes
 * outside while the whole label fits there.
 */
function insidePlanner(
  m: PieModel,
  f: PieFrame,
  sliceText: SliceText,
  names: (c: number | "other") => string,
  style: ChartStyle,
  on: boolean,
  width: number,
  readableFs: number,
): (readable: number, held: ReadonlySet<number>, spare?: boolean) => InsidePlan {
  const start = insideLabelFs(m, sliceText, f.r, style.fontSize, on);
  if (!on || m.doughnut || m.radius) return () => ({ fs: start, at: m.slices.map(() => null) });
  let a0 = startAngle(m);
  const slices = m.slices.map(({ v, c }): InsideSlice | null => {
    const span = (v / m.denom) * 360;
    const start = a0;
    a0 += span;
    if (span < 30) return null;
    const name = names(c);
    const full = sliceText(v, c);
    const mid = start + span / 2;
    const px = f.cx + Math.sin((mid * Math.PI) / 180) * (f.r + f.outerFs * 0.8);
    const room = Math.sin((mid * Math.PI) / 180) >= 0 ? width - px : px;
    return {
      a0: start,
      span,
      nameLen: name.length,
      label: (keep) => (keep === null ? full : sliceText(v, c, cutName(name, keep))),
      outsideHolds: f.outerLabelsFit && textWidth(full, f.outerFs) <= room - 4,
      outsideReadable: f.outerLabelsFit && textWidth(full, Math.min(f.outerFs, readableFs)) <= room - 4,
    };
  });
  return (readable, held, spare) =>
    planInside(slices, f.r, start, MIN_LABEL_FS, Math.max(readable, MIN_LABEL_FS), held, spare);
}

/**
 * An outside label that fits `room`: the whole label, or with the NAME cut short and an ellipsis so that the number
 * after it stays. The empty string where not even that fits, so that no label is drawn rather than one without its
 * number. A label with no number in it is cut at its end, as ever.
 */
function fitOutside(ctx: SliceCtx, s: { v: number; c: number | "other" }, lf: number, room: number): string {
  const name = s.c === "other" ? (ctx.cfg.labels?.other ?? "Other") : ctx.cfg.data.categories[s.c as number];
  return fitSliceLabel(ctx.decor, name, (n) => ctx.sliceText(s.v, s.c, n), lf, room);
}

/** What the slice loop shares across slices. */
interface SliceCtx {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  model: PieModel;
  frame: PieFrame;
  sliceText: SliceText;
  /** The one size every inside label is drawn at, and where each goes (`null`: outside). */
  insidePlan: InsidePlan;
  nodes: SceneNode[];
  /** Every label drawn, kept to be checked against its neighbours where it landed. */
  ringLabels: RingLabel[];
  /** The leaders of the labels that were moved, drawn once all the labels are. */
  leaderJobs: LeaderJob[];
  /** How far a label may be moved off its slice's height, in label boxes. */
  shiftBoxes: number;
  /** How many labels had to be left out because their leader could not be drawn clear. */
  routeDrops: number;
  /** The slices whose outside label hangs out past an exploded wedge (`clear`), because it was drawn over one without. */
  hungOut: Set<string>;
}

/** One slice as drawn: where it is and how big. */
interface DrawnSlice {
  v: number;
  c: number | "other";
  /** The slice's midline angle, and the (possibly exploded) centre and radius it is drawn at. */
  mid: number;
  span: number;
  ecx: number;
  ecy: number;
  rr: number;
  /** The radius the OUTSIDE label hangs from: the ring's outer edge, which is `rr` itself except in a variable-radius pie. */
  labelR: number;
  fill: string;
  /** Where the label sits inside the slice (no leader), or `null` when it hangs outside it. */
  place: InsidePlace | null;
  /** The outside label's neighbour budget, or null when it is dropped. */
  budget: number | null;
  /** How far the outside label hangs from its slice's own height, to make room for a neighbour's. */
  dy: number;
}

/**
 * Where an outside label hangs: on the circle round the slice's centre that every
 * outside label stands on, `dy` from the height its own slice puts it at. A label
 * moved along that circle stays clear of the ring wherever it lands, which one
 * moved straight up or down does not near the top and the foot of the pie.
 */
function outsideLabelAt(s: DrawnSlice, radius: number): { x: number; y: number } {
  const p = polar(s.ecx, s.ecy, radius, s.mid);
  if (!s.dy) return p;
  const y = Math.min(Math.max(p.y + s.dy, s.ecy - radius), s.ecy + radius);
  const dx = Math.sqrt(Math.max(0, radius * radius - (y - s.ecy) ** 2));
  return { x: s.ecx + (isRightHalf(s.mid) ? dx : -dx), y };
}

/**
 * One slice's label — and, outside the ring, its leader line — added to the
 * scene.
 *
 * An OUTSIDE label runs away from the slice edge with nothing to stop it.
 * The radius reserves at most `fs * 7` for labels — a guess, where the
 * breakout path measures the widest label it actually has — so any category
 * name wider than that guess put ink off the chart. "A very long category label
 * indeed" on a 480pt frame reached x = 548: 68pt past the right edge, and
 * neither PowerPoint renderer wraps or clips a text box, so in a deck that is a
 * label lying across whatever sits beside the chart on the slide.
 *
 * Clipped to what is actually there, which is what `clipToWidth` is for and what
 * the agenda already does with its chapter titles.
 *
 * An inside label is bounded by its own SLICE rather than by the frame, so it
 * takes the text and the size `planInside` gave it (the chord, see `insideChord`, is only that size's upper bound).
 * Shrink first and clip second, the same order as the funnel's rows and the
 * butterfly's category names: shrinking keeps the whole word, and the clip is
 * only there for the label no floor can fit.
 */
function sliceLabel(ctx: SliceCtx, s: DrawnSlice): void {
  const { cfg, style, frame, nodes } = ctx;
  const { outerFs } = frame;
  const { v, c, mid, rr, fill, place } = s;
  const inside = !!place;
  const other = c === "other";
  const label = ctx.sliceText(v, c);
  const p = place ? { x: s.ecx + place.dx, y: s.ecy + place.dy } : outsideLabelAt(s, s.labelR + outerFs * 0.8);
  const rightHalf = isRightHalf(mid);
  let lf = inside ? ctx.insidePlan.fs : (s.budget ?? outerFs);
  let room = inside ? Infinity : Math.max(style.fontSize, (rightHalf ? cfg.width - p.x : p.x) - 4);
  // "Other" faces the breakout bar, and a slice beside it may, which stands in the way of the frame's edge:
  // shrink the label to the gap, and only clip what no size above the floor fits.
  const bar = !inside && rightHalf && ctx.model.hasBreakout ? breakoutBarBox(ctx) : null;
  if (bar && (other || Math.abs(p.y - frame.cy) < bar.barH / 2 + lf)) {
    const gap = bar.barX - p.x - 4;
    const need = textWidth(label, lf);
    if (gap > 0 && need > gap && lf * (gap / need) >= MIN_LABEL_FS) lf = lf * (gap / need);
    // A name cut to "So… 6%" says nothing: smaller, more of it stays.
    else if (gap > 0 && need > gap) lf = Math.max(MIN_LABEL_FS, Math.min(lf, lf * 0.7));
    room = Math.min(room, Math.max(gap, 0));
  }
  const shown = place ? place.text : fitOutside(ctx, s, lf, room);
  const w = textWidth(shown, lf) + 4;
  // `clipToWidth` answers the EMPTY STRING when not even one character and
  // an ellipsis fit, and an empty text node is not nothing: it still has an
  // origin, and that origin is computed from the label's own anchor out on
  // the ring — 5pt left of a 60x300 doughnut, 2pt under an 80x60 pie. A node
  // that draws no ink is still a shape on the slide, so it is not drawn at
  // all, and the leader that would point at it goes with it.
  if (!shown) return;
  // Leader line from the arc edge toward the label, both ends held inside the chart.
  const leaderName = other ? "leader-other" : `leader-${c}`;
  // A label moved off its slice's height has its leader routed once every label is down (`routeLeaders`).
  if (!inside && !s.dy)
    nodes.push(leaderNode(cfg, style, s.ecx, s.ecy, rr + 1, s.labelR + outerFs * 0.65, mid, leaderName));
  const node: TextNode = {
    kind: "text",
    x: inside ? p.x - w / 2 : rightHalf ? p.x : p.x - w,
    y: p.y - lf * 0.75,
    w,
    h: lf * 1.5,
    text: shown,
    fontSize: lf,
    // Inside a slice the ink must contrast with THAT slice: a pale fill (the
    // default palette's #eda100, or any custom/per-point colour) printed white
    // on light — invisible. Outside, the label sits on the canvas.
    color: inside ? contrastInk(fill) : style.text,
    align: inside ? "center" : rightHalf ? "left" : "right",
    valign: "middle",
    name: other ? "label-other" : `label-${c}`,
  };
  nodes.push(node);
  if (!inside && s.dy)
    ctx.leaderJobs.push({
      name: leaderName,
      from: polar(s.ecx, s.ecy, rr + 1, mid),
      elbow: polar(s.ecx, s.ecy, s.labelR + outerFs * 0.35, mid),
      label: node,
      rightHalf,
    });
  // Checked again where it is drawn — see `clearDrawnLabels`.
  ctx.ringLabels.push({
    node,
    text: label,
    ...(inside ? {} : { clip: (f: number, r: number) => fitOutside(ctx, s, f, r) }),
    inside,
    rightHalf,
    px: p.x,
    cy: p.y,
    room,
    v,
    moved: !inside && !!s.dy,
  });
}

/**
 * The outer radius slice `c` is drawn at: the full `r` normally, scaled by the radius metric in variable-radius mode
 * (floored at half `r` so small slices stay visible).
 */
function sliceRadius(m: PieModel, r: number, c: number | "other"): number {
  const { radius } = m;
  return radius && c !== "other" ? r * 0.5 + (Math.max(0, radius.vals[c] ?? 0) / radius.max) * (r * 0.5) : r;
}

/**
 * The radius the outside labels hang from, which is the edge of the largest slice as drawn: `r` for a plain pie, and
 * for a variable-radius pie the biggest radius among the slices that have an arc.
 *
 * A label hung on its OWN slice's edge sat over a neighbour drawn at a larger radius (63 of 200 pies of 3 to 7 slices):
 * the small slice's name printed on the big one. On the ring's outer edge every label is clear of every wedge, as the
 * budget (`outsideLabelBudget`) already assumed, and its leader runs radially from its own slice's edge out to it,
 * inside that slice's own sector, so it crosses no other wedge either.
 *
 * In a variable-radius pie with a slice exploded the neighbours' labels hang 8% further out (`sliceNodes`), which is how far an exploded wedge
 * stands out from the centre, so none of them sits on it. The exploded slice's own label hangs from its own, moved,
 * centre and needs no more.
 */
function outerRadius(m: PieModel, r: number): number {
  if (!m.radius) return r;
  return maxOf(
    m.slices.filter((s) => s.v > 0).map((s) => sliceRadius(m, r, s.c)),
    r * 0.5,
  );
}

/** The slice wedges and their labels, clockwise from the start angle; returns where "Other" starts. */
function sliceNodes(ctx: SliceCtx): number {
  const { cfg, style, decor, model, frame, nodes } = ctx;
  const { cx, cy, r, holeR, outerLabelsFit } = frame;
  const { slices, denom, radius } = model;
  const outsideFs = outsideLabelBudget(model, frame, ctx);
  const edge = outerRadius(model, r);
  // In a variable-radius pie an exploded slice stands out to 1.08 of its radius, and a label beside it must clear that too: see `outerRadius`.
  const clear = radius && (cfg.pie?.explode?.length ?? 0) > 0 ? edge * 1.08 : edge;
  let angle = startAngle(model);
  let otherStart = 0;
  slices.forEach(({ v, c }, sliceIndex) => {
    const span = (v / denom) * 360;
    if (span <= 0) return;
    const other = c === "other";
    if (other) otherStart = angle;
    // Per-slice outer radius: full r normally, scaled by the radius metric in
    // variable-radius mode (floored at half r so small slices stay visible).
    const rr = sliceRadius(model, r, c);
    const fill = other ? style.neutral : seriesColor(style, c as number, cfg.data.series[0]?.colors?.[c as number]);
    // Exploding slice: offset the wedge radially to highlight it.
    const exploded = !other && (cfg.pie?.explode?.includes(c as number) ?? false);
    const off = exploded ? polar(0, 0, rr * 0.08, angle + span / 2) : { x: 0, y: 0 };
    const ecx = cx + off.x;
    const ecy = cy + off.y;
    const a0 = ((angle % 360) + 360) % 360;
    nodes.push({
      kind: "wedge",
      cx: ecx,
      cy: ecy,
      r: rr,
      innerR: holeR,
      startAngle: a0,
      endAngle: a0 + span,
      fill,
      stroke: style.background,
      strokeWidth: 1,
      name: other ? "slice-other" : `slice-${c}`,
    });
    const place = ctx.insidePlan.at[sliceIndex];
    // An outside label now needs room from its NEIGHBOUR as well as from the
    // ring — `outsideFs` is null when even the 5pt floor will not fit between
    // this label and the one next to it on the same side.
    const budget = outsideFs.size[sliceIndex];
    if (decor.segmentLabels && (place || (outerLabelsFit && budget !== null)))
      sliceLabel(ctx, {
        v,
        c,
        mid: angle + span / 2,
        span,
        ecx,
        ecy,
        rr,
        labelR: exploded ? edge : ctx.hungOut.has(String(c)) ? edge * 1.08 : clear,
        fill,
        place,
        budget,
        dy: outsideFs.dy[sliceIndex],
      });
    angle += span;
  });
  routeMovedLeaders(ctx, nodes);
  return otherStart;
}

/**
 * Draws the leaders of the moved labels once every label is down. A label whose
 * leader cannot be drawn clear of the others is taken out again — with the least
 * share first, so the larger shares keep theirs.
 */
function routeMovedLeaders(ctx: SliceCtx, nodes: SceneNode[]): void {
  const { cfg, style, ringLabels } = ctx;
  const wedges = nodes.filter((n): n is WedgeNode => n.kind === "wedge");
  const leadersNow = () => nodes.filter((n): n is LineNode => n.kind === "line" && /^leader-/.test(n.name ?? ""));
  const share = (j: LeaderJob) => ringLabels.find((r) => r.node === j.label)?.v ?? 0;
  const field = leaderField(
    ctx.leaderJobs,
    ringLabels.map((r) => r.node),
    leadersNow(),
    cfg,
    style,
    wedges,
  );
  const route = (js: LeaderJob[], without?: LeaderJob) =>
    routeLeaders(js, new Set(ringLabels.map((r) => r.node).filter((n) => n !== without?.label)), field);
  const drop = (j: LeaderJob) => {
    const at = nodes.indexOf(j.label);
    if (at >= 0) nodes.splice(at, 1);
    const ring = ringLabels.findIndex((r) => r.node === j.label);
    if (ring >= 0) ringLabels.splice(ring, 1);
    ctx.routeDrops++;
  };
  let jobs = ctx.leaderJobs;
  while (jobs.length) {
    const { lines, failed } = route(jobs);
    if (!failed.length) {
      trimLeadersAtLabels(
        leadersNow(),
        jobs.map((j) => j.label),
      );
      pushAll(nodes, lines);
      break;
    }
    // The smallest share among those with no way clear goes — or, where one with a smaller share than it stands in
    // its way (its label or its leader), that one: a larger share is never left out for a smaller one.
    const worst = failed.map((k) => jobs[k]).sort((x, y) => share(x) - share(y))[0];
    const smaller = jobs.filter((j) => share(j) < share(worst)).sort((x, y) => share(x) - share(y));
    const blocker = smaller.find((c) => {
      const rest = jobs.filter((j) => j !== c);
      return !route(rest, c).failed.some((k) => rest[k] === worst);
    });
    const gone = blocker ?? worst;
    drop(gone);
    jobs = jobs.filter((j) => j !== gone);
  }
  // No leader enters a wedge but its own (an exploded slice stands over its neighbour's leader).
  trimLeadersAtWedges(leadersNow(), wedges);
  dropSpeckLeaders(nodes);
}

/**
 * The slices drawn with labels allowed to move as far as the ring needs, and where a moved label's leader could not be
 * drawn clear of the wedges and labels beside it, again with a smaller reach, down to none: a leader that would cut across
 * a neighbour is a reason to move the label less before it is a reason to leave it out. The attempt that names the most
 * wedges stands, the largest reach among equals.
 */
function bestSliceNodes(ctx: SliceCtx): number {
  const { nodes } = ctx;
  const base = nodes.length;
  let best: { named: number; otherStart: number; nodes: SceneNode[]; ringLabels: RingLabel[] } | null = null;
  for (const reach of [MAX_SHIFT_BOXES, 1.5, 1, 0.5, 0]) {
    ctx.shiftBoxes = reach;
    ctx.ringLabels = [];
    ctx.leaderJobs = [];
    ctx.routeDrops = 0;
    const otherStart = sliceNodes(ctx);
    const named = nodes.slice(base).filter((n) => n.kind === "text" && /^label-/.test(n.name ?? "")).length;
    if (!best || named > best.named) best = { named, otherStart, nodes: nodes.slice(base), ringLabels: ctx.ringLabels };
    if (!ctx.routeDrops) break;
    nodes.length = base;
  }
  nodes.length = base;
  pushAll(nodes, best!.nodes);
  ctx.ringLabels = best!.ringLabels;
  return best!.otherStart;
}

/** A bar shorter than this cannot be told apart, let alone labelled; it is left out. */
const MIN_BREAKOUT_BAR_H = 4;

/**
 * The breakout's detail bar box, or null where it does not fit. Asked by the bar
 * itself and by the "Other" label, which must stop short of the bar where there is one.
 */
function breakoutBarBox(ctx: Pick<SliceCtx, "cfg" | "style" | "frame">) {
  const { cfg, style, frame } = ctx;
  const fs = style.fontSize;
  const barW = fs * 2.8;
  const barH = Math.max(0, Math.min(frame.r * 1.9, cfg.height - frame.titleH - frame.footH - fs * 2));
  const barX = cfg.width * 0.64;
  return barH < MIN_BREAKOUT_BAR_H || barX + barW > cfg.width ? null : { barX, barW, barH };
}

/**
 * The detail bar for the breakout categories, joined to the "Other" slice by
 * connector lines.
 *
 * The bar is `fs * 2.8` wide at 64% of the frame and as tall as the ring allows
 * less two lines of text, so a small frame at a large font leaves it a NEGATIVE
 * height, and a narrow one leaves it hanging off the right edge. A bar that does
 * not fit is not drawn — nor its connectors and labels: "Other" is still there,
 * labelled, and says what the slice is.
 */
function breakoutBarNodes(ctx: SliceCtx, otherStart: number): SceneNode[] {
  const { cfg, style, decor, model, frame } = ctx;
  const { cx, cy, r } = frame;
  const { values, breakout, otherSum, denom } = model;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const box = breakoutBarBox(ctx);
  if (!box) return nodes;
  const { barX, barW, barH } = box;
  const barY = cy - barH / 2;
  // Other's boundary edges → bar corners. The slice is centered at
  // 3 o'clock, so its start edge (90° − span/2) is the upper one.
  const eTop = polar(cx, cy, r, otherStart);
  const eBot = polar(cx, cy, r, otherStart + (otherSum / denom) * 360);
  nodes.push(
    {
      kind: "line",
      x1: eTop.x,
      y1: eTop.y,
      x2: barX,
      y2: barY,
      stroke: style.mutedText,
      strokeWidth: 0.75,
      dash: [3, 3],
      name: "breakout-conn-0",
    },
    {
      kind: "line",
      x1: eBot.x,
      y1: eBot.y,
      x2: barX,
      y2: barY + barH,
      stroke: style.mutedText,
      strokeWidth: 0.75,
      dash: [3, 3],
      name: "breakout-conn-1",
    },
  );
  let y = barY;
  // Each name fitted against the next one down — see `breakoutLabelSizes`. The
  // text is the one a slice of the same size gets on the ring.
  const labelX = barX + barW + 5;
  const segs = breakout.map((c) => ({ v: values[c], text: ctx.sliceText(values[c], c) }));
  const labelFs = breakoutLabelSizes(segs, barY, barH, otherSum, fs, cfg.width - labelX);
  breakout.forEach((c, j) => {
    const h = (values[c] / otherSum) * barH;
    const fill = seriesColor(style, c, cfg.data.series[0]?.colors?.[c]);
    nodes.push({
      kind: "rect",
      x: barX,
      y,
      w: barW,
      h,
      fill,
      stroke: style.background,
      strokeWidth: 1,
      name: `breakout-seg-${c}`,
    });
    const lf = labelFs[j];
    if (decor.segmentLabels && lf != null) {
      nodes.push({
        kind: "text",
        x: labelX,
        y: y + h / 2 - lf * 0.75,
        w: cfg.width - barX - barW - 7,
        h: lf * 1.5,
        text: segs[j].text,
        fontSize: lf,
        color: style.text,
        align: "left",
        valign: "middle",
        name: `breakout-label-${c}`,
      });
    }
    y += h;
  });
  return nodes;
}

/**
 * The total in the middle of a doughnut, fitted to the HOLE it sits in — or
 * nothing, when no size above the floor fits.
 *
 * It was drawn at `fs * 1.3` whatever the ring's size, so on a small frame at a
 * large font the number was taller than the whole chart — 22.3pt below the foot
 * of an 80x60 doughnut at 32pt — and wider than the hole it is supposed to be
 * inside at almost any cramped size. A label is fitted to the mark it sits on;
 * here the mark is a circle of radius `holeR`, so the bound is that circle's own
 * box, and past the floor there is no number rather than one lying across the
 * ring.
 */
function holeLabelNode(style: ChartStyle, frame: PieFrame, m: PieModel): SceneNode | null {
  const fs = style.fontSize;
  const { cx, cy, r, holeR } = frame;
  const holeBox = holeR * 2;
  const text = formatNumber(m.total, m.fmt);
  let holeFs = Math.min(fs * 1.3, holeBox / 1.8);
  while (holeFs > MIN_LABEL_FS && textWidth(text, holeFs, true) > holeBox * 0.9) holeFs -= 0.5;
  // The box moves with the font, and is `fs` ITSELF where the font was not
  // shrunk: `holeFs / 1.3` is 13.999999999999998 for an `fs` of 14, which
  // can round to a different EMU and move a slide by a tenth of a
  // point. A last resort that changes an ordinary chart is not one.
  const holeUnit = holeFs === fs * 1.3 ? fs : holeFs / 1.3;
  if (holeFs < MIN_LABEL_FS || textWidth(text, holeFs, true) > holeBox * 0.9) return null;
  return {
    kind: "text",
    x: cx - r * 0.5,
    y: cy - holeUnit * 0.9,
    w: r,
    h: holeUnit * 1.8,
    text,
    fontSize: holeFs,
    bold: true,
    color: style.text,
    align: "center",
    valign: "middle",
    name: "hole-label",
  };
}

/**
 * An outside label that a breakout's connector runs through goes off it, up or down, with its leader's end. It stays, and the
 * connector stops short of it (`breakConnectors`), where every way off would draw a leader through a name.
 */
function clearConnectors(nodes: SceneNode[], ringLabels: RingLabel[], height: number): void {
  const lines = nodes.filter((n): n is LineNode => n.kind === "line");
  const conns = lines.filter((l) => /^breakout-conn-/.test(l.name ?? ""));
  const texts = nodes.filter((n): n is TextNode => n.kind === "text");
  const wedges = nodes.filter((n): n is WedgeNode => n.kind === "wedge");
  for (const ring of ringLabels) {
    if (ring.inside || !conns.some((l) => lineMeetsBox(l, tightBox(ring.node)))) continue;
    const home = tightBox(ring.node);
    const others = texts.filter((t) => t !== ring.node).map(tightBox);
    const leader = lines.find((l) => l.name === ring.node.name!.replace("label", "leader"));
    const led = (d: number) => !leader || !others.some((o) => lineMeetsBox({ ...leader, y2: leader.y2 + d }, o));
    const leaders = lines.filter((l) => l !== leader && /^leader-/.test(l.name ?? ""));
    const clear = (b: typeof home) =>
      b.y >= 0 &&
      b.y + b.h <= height &&
      ![...conns, ...leaders].some((l) => lineMeetsBox(l, b)) &&
      !wedges.some((s) => {
        const dx = Math.max(b.x - s.cx, 0, s.cx - b.x - b.w);
        const dy = Math.max(b.y - s.cy, 0, s.cy - b.y - b.h);
        return Math.hypot(dx, dy) < s.r;
      }) &&
      !others.some((o) => b.x < o.x + o.w && b.x + b.w > o.x && b.y < o.y + o.h && b.y + b.h > o.y);
    // Away from the bar's middle, where the connectors open: the other way it would stand among the labels of "Other".
    const away = ring.cy < height / 2 ? -1 : 1;
    const tries = Array.from({ length: 16 }, (_, k) => (away * (k + 1) * home.h) / 4);
    const by = tries.find((d) => clear({ ...home, y: home.y + d }) && led(d));
    if (by === undefined) continue;
    ring.node.y += by;
    ring.cy += by;
    if (leader) leader.y2 += by;
  }
}

/** The connectors stop short of a slice's label that could not be moved off them, and go on behind it. */
function breakConnectors(nodes: SceneNode[]): SceneNode[] {
  const boxes = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? "")).map(tightBox);
  let piece = 2;
  return nodes.flatMap((line) => {
    if (line.kind !== "line" || !/^breakout-conn-/.test(line.name ?? "")) return [line];
    const [dx, dy] = [line.x2 - line.x1, line.y2 - line.y1];
    /** The part of the line, from 0 to 1, that lies between two values on one axis. */
    const within = (from: number, d: number, lo: number, hi: number) =>
      d ? [(lo - from) / d, (hi - from) / d].sort((a, b) => a - b) : from > lo && from < hi ? [0, 1] : [1, 0];
    let parts = [[0, 1]];
    for (const b of boxes) {
      const [x, y] = [within(line.x1, dx, b.x - 2, b.x + b.w + 2), within(line.y1, dy, b.y - 2, b.y + b.h + 2)];
      const [from, to] = [Math.max(x[0], y[0]), Math.min(x[1], y[1])];
      if (from >= to || !lineMeetsBox(line, b)) continue;
      parts = parts.flatMap(([a, z]) =>
        to <= a || from >= z
          ? [[a, z]]
          : [
              [a, from],
              [to, z],
            ],
      );
    }
    // A piece shorter than a dash and its gap says nothing.
    parts = parts.filter(([a, z]) => (z - a) * Math.hypot(dx, dy) >= 6);
    if (parts.length === 1 && parts[0][0] === 0 && parts[0][1] === 1) return [line];
    return parts.map(([a, z], i) => ({
      ...line,
      x1: line.x1 + a * dx,
      y1: line.y1 + a * dy,
      x2: line.x1 + z * dx,
      y2: line.y1 + z * dy,
      name: i ? `breakout-conn-${piece++}` : line.name,
    }));
  });
}

/** The slices, the breakout bar and the hole's total, drawn once with the labels checked against their neighbours. */
function drawSlices(ctx: SliceCtx, doughnut: boolean, base: number): SceneNode[] {
  const { cfg, style, model, frame, nodes } = ctx;
  nodes.length = base;
  const otherStart = bestSliceNodes(ctx);
  if (model.hasBreakout && model.otherSum > 0) {
    pushAll(nodes, breakoutBarNodes(ctx, otherStart));
    clearConnectors(nodes, ctx.ringLabels, cfg.height);
  }
  if (doughnut) {
    const hole = holeLabelNode(style, frame, model);
    if (hole) nodes.push(hole);
  }
  // A copy: where nothing is left out the answer is `nodes` itself, which the next drawing starts again from.
  return breakConnectors(clearDrawnLabels(nodes, ctx.ringLabels, cfg.width));
}

/**
 * The scene, with no outside label printed over a wedge that is not its own.
 *
 * An exploded slice stands out to 1.08 of its radius, and (outside a variable-radius pie) a neighbour's label hangs at 1 of it, so a name next to it could
 * end up over the pushed-out wedge and read as that slice's name (about a tenth of exploded pies of 2 to 36 slices). A pie
 * with none printed over a wedge is drawn once, as it always was. Otherwise the slices whose label collides are drawn
 * again with it hung out to the exploded edge (`hungOut`) and the label passes, which move and route as they did before,
 * decide the rest; where that does not clear them the names that are still over a wedge go.
 */
function drawSlicesClearOfExploded(ctx: SliceCtx, doughnut: boolean): SceneNode[] {
  const base = ctx.nodes.length;
  const exploded = new Set((ctx.cfg.pie?.explode ?? []).map(String));
  let scene = drawSlices(ctx, doughnut, base);
  let over = slicesLabelledOverWedges(scene);
  if (!over.length) return scene;
  // A name hung out past its neighbours' can overtake the one before it: those pairs are hung out too, but only the ones
  // this made (a pie that was out of order before is left as it was).
  const was = new Set(pairsOutOfOrder(scene, exploded));
  const madeOutOfOrder = (sc: SceneNode[]) => pairsOutOfOrder(sc, exploded).filter((k) => !was.has(k));
  let order = madeOutOfOrder(scene);
  for (let pass = 0; (over.length || order.length) && pass < 6; pass++) {
    const before = ctx.hungOut.size;
    [...over, ...order.flatMap((k) => k.split("|"))].forEach((c) => ctx.hungOut.add(c));
    if (ctx.hungOut.size === before) break;
    const again = drawSlices(ctx, doughnut, base);
    const [left, moved] = [slicesLabelledOverWedges(again), madeOutOfOrder(again)];
    // Never worse than the pass before.
    if (left.length + moved.length > over.length + order.length) break;
    [scene, over, order] = [again, left, moved];
  }
  if (!over.length) return scene;
  const gone = new Set(over.flatMap((c) => [`label-${c}`, `leader-${c}`]));
  return scene.filter((n) => !gone.has(n.name ?? ""));
}

/** Whether two inside plans put the same labels in the same places at the same size. */
const samePlan = (a: InsidePlan, b: InsidePlan) =>
  a.fs === b.fs && a.at.every((x, i) => (x === null) === (b.at[i] === null) && (!x || x.text === b.at[i]!.text));

/** How a label is drawn: its size, and whether its name is cut. */
type Shown = { f: number; cut: boolean };

/** The labels of a drawn pie, by the slice they name: their size, and whether the name is cut (a label not drawn is not in it). */
const labelSizes = (nodes: SceneNode[], width: number) =>
  new Map<string, Shown>(
    clipTextToFrame(nodes, width)
      .filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""))
      .map((n) => [n.name!, { f: n.fontSize, cut: n.text.includes("…") }] as [string, Shown]),
  );

/**
 * The pie drawn with its inside labels no smaller than `readable` (`planInside`), and never with a name fewer or a label
 * smaller than the pie drew before that rule (`plan(MIN_LABEL_FS)` is that): a label that went outside and
 * was not drawn there, or drawn smaller than it was, goes back inside, below `readable` as it always could, since
 * there is no room for it outside. Where putting them back does not answer it, the pie is drawn as it was.
 */
function drawNoWorse(
  m: PieModel,
  plan: (readable: number, held: ReadonlySet<number>, spare?: boolean) => InsidePlan,
  draw: (p: InsidePlan) => SceneNode[],
  readable: number,
  width: number,
): SceneNode[] {
  const was = plan(MIN_LABEL_FS, new Set());
  let now = plan(readable, new Set());
  if (samePlan(was, now)) return draw(was);
  const wasScene = draw(was);
  const before = labelSizes(wasScene, width);
  const held = new Set<number>();
  const nameOf = (i: number) => (m.slices[i].c === "other" ? "label-other" : `label-${m.slices[i].c}`);
  let spare = false;
  for (let pass = 0; pass < 3; pass++) {
    const scene = draw(now);
    const after = labelSizes(scene, width);
    const lost = ([k, b]: [string, Shown]) => {
      const a = after.get(k);
      return !a || a.f < Math.min(b.f, readable) - 1e-9 || (a.cut && !b.cut);
    };
    const worse = new Set([...before].filter(lost).map(([k]) => k));
    if (!worse.size) return scene;
    const moved = was.at.map((_, i) => i).filter((i) => was.at[i] && !now.at[i]);
    const own = moved.filter((i) => worse.has(nameOf(i)));
    // A label that was outside before and got smaller, or one that is not a moved one: the crowd is the trouble.
    // The second time round the labels held inside no longer take the others out with them (`spare`).
    if (pass === 0) (own.length === worse.size ? own : moved).forEach((i) => held.add(i));
    else spare = true;
    now = plan(readable, held, spare);
    if (samePlan(was, now)) break;
  }
  return wasScene;
}

/**
 * Pie / doughnut chart from the first series; one slice per category,
 * colored by category. Slices start at 12 o'clock, clockwise, largest-first
 * ordering left to the data (think-cell keeps sheet order too).
 * Labels sit inside the slice when it is wide enough, otherwise outside.
 */
export function layoutPie(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const values = data.categories.map((_, c) => Math.max(0, data.series[0]?.values[c] ?? 0));
  // `total` is the honest sum shown in the doughnut hole / gauge centre;
  // `denom` guards the angle math against all-zero data (which used to display
  // the fallback "1" as the headline number).
  const total = values.reduce((a, b) => a + b, 0);
  // The total is printed in the hole (or the gauge centre) beside the slices, so it is one of the values
  // the shared precision is chosen from — three 9s were "9.0" under a hole that said "27.0".
  const fmt = resolveFormat([...values, total], cfg.numberFormat);
  const doughnut = cfg.kind === "doughnut";
  // Semi-circle gauge: a half-doughnut scorecard (180° arc).
  if (doughnut && cfg.pie?.semi) return layoutGauge(cfg, style, decor, values, total, fmt);

  const model = pieModel(cfg, values, total, fmt, doughnut);
  const frame = pieFrame(cfg, style, decor, model);
  const { cx, cy, r } = frame;
  const titleN = titleNode(cfg, style);

  const labelText = sliceLabeller(cfg, decor, fmt, model.denom);
  const nameOf = (c: number | "other") =>
    c === "other" ? (cfg.labels?.other ?? "Other") : data.categories[c as number];
  const sliceText: SliceText = (v, c, name) => labelText(v, name ?? nameOf(c));
  const readableFs = Math.min(READABLE_FS, style.fontSize);
  const plan = insidePlanner(model, frame, sliceText, nameOf, style, !!decor.segmentLabels, cfg.width, readableFs);
  const draw = (insidePlan: InsidePlan): SceneNode[] =>
    drawSlicesClearOfExploded(
      {
        cfg,
        style,
        decor,
        model,
        frame,
        sliceText,
        insidePlan,
        nodes: titleN ? [titleN] : [],
        ringLabels: [],
        leaderJobs: [],
        shiftBoxes: MAX_SHIFT_BOXES,
        routeDrops: 0,
        hungOut: new Set(),
      },
      doughnut,
    );
  const drawn = drawNoWorse(model, plan, draw, readableFs, cfg.width);
  return {
    nodes: drawn,
    anchors: {
      categoryX: values.map(() => cx),
      categoryWidth: values.map(() => r),
      columnTop: values.map(() => cy - r),
      columnValue: values,
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 },
    },
  };
}
