import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { clipTextToFrame, contrastInk, polar, textWidth, type SceneNode, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { authoredDecimals, formatNumber, resolveFormat, segmentLabel, shareDecimals } from "../format";
import { MIN_LABEL_FS, footnoteH, titleHeight, titleNode, titleInkBottom } from "./frame";
import type { LayoutResult } from "./column";

/**
 * Pie / doughnut chart from the first series; one slice per category,
 * colored by category. Slices start at 12 o'clock, clockwise, largest-first
 * ordering left to the data (think-cell keeps sheet order too).
 * Labels sit inside the slice when it is wide enough, otherwise outside.
 */
/** A point held inside the chart's own box — for chrome that hangs off the ring. */
function clampToFrame(p: { x: number; y: number }, cfg: ChartConfig): { x: number; y: number } {
  return { x: Math.min(Math.max(p.x, 0), cfg.width), y: Math.min(Math.max(p.y, 0), cfg.height) };
}

/**
 * A `valign: middle` label's INK, in multiples of its font size: 0.44 of it above
 * the line through the middle of its box and 0.57 below. The same two figures the
 * boxplot's mean marks and the sunburst's outside labels are fitted with — a box
 * is `fs * 1.5` tall here, and two boxes overlapping says nothing about whether
 * any ink does.
 */
const INK_UP = 0.44;
const INK_DOWN = 0.57;
/** How snugly a label shrunk to a gap fills it: just inside, as the sunburst's gap pass takes it. */
const SNUG = 0.95;

/**
 * The largest size a breakout name can be drawn at in the `room` beside the bar:
 * `fs` where it already fits (the frame clip lets ink through to half a point
 * past the frame, and so does this), otherwise the size at which it just does —
 * continuous, like the neighbour fit it is held against, so a name the neighbour
 * fit left uncut is not moved by a rounding of this one — and the floor where no
 * size does, the clip then ellipsizing it as it would any name nothing can fit.
 */
function fitToRoom(text: string, fs: number, room: number): number {
  const w = textWidth(text, fs);
  if (w <= room + 0.5) return fs;
  let f = (fs * (room + 0.5)) / w;
  while (f > MIN_LABEL_FS && textWidth(text, f) > room + 0.5) f *= 0.999;
  return Math.max(f, MIN_LABEL_FS);
}

/**
 * The size each label beside the breakout bar is drawn at, in `breakout` order
 * (top segment first). `null` drops it. Each segment's middle is worked out with
 * the bar's own arithmetic, step for step, so the centres judged here are the
 * centres drawn.
 *
 * WHY THIS EXISTS. Every label was centred on its own segment at the chart font
 * with nothing looking at the label next to it — and a breakout exists to detail
 * the SMALL slices, so neighbouring segments thinner than a line of text are its
 * ordinary case, not an edge. Slices of 0.6 and 0.5 under one of 20 drew
 * "Benelux 0%" and "DACH 0%" 5.7pt apart at 10pt: 166pt² of ink through each
 * other, on a 480x300 chart. The pie never reaches `resolveLabelCollisions`, so
 * nothing downstream was going to catch it.
 *
 * NOTHING MOVES, which is the rule the ring's own labels keep (see `outsideFs`)
 * and holds for a sharper reason here: these labels have no leader line. The one
 * thing that says which segment a name belongs to is that it sits beside it, so
 * spreading the names apart — the obvious remedy, and the one first proposed —
 * would set a name beside its neighbour's segment with nothing to say it had
 * moved. That is the mislabel `collide.ts` exists to prevent.
 *
 * So SHRINK, THEN DROP, in the sunburst's form of it: a pair whose ink meets is
 * shrunk to the gap between their centres, and where even the floor cannot fit
 * that gap, ONE of them goes — the smaller share's, ties to the lower. Dropping
 * both, which a per-label budget like the ring's would do, loses a name the
 * survivor's room could carry. The segment itself is always drawn, so no data
 * leaves the chart; only a name does.
 *
 * A bar whose names already clear each other keeps every label at `fs`, so its
 * scene is byte-identical to what it was.
 *
 * EACH NAME IS ALSO FITTED TO THE WIDTH BESIDE THE BAR, which `room` is. It was
 * drawn at `fs` whatever the frame, and on a narrow one the frame clip then cut
 * it to "Benelux…" or emptied it. It is held to the size its room allows, to
 * the floor like the rest (`fitToRoom`), once the neighbour check below has
 * run, so a name that was neither cut nor crowded keeps exactly the size it had.
 *
 * ONLY THE NAMES THAT ARE DRAWN TAKE PART. `room` is what lies between the
 * label's left edge and the frame, and a name that cannot put even one letter
 * and an ellipsis there at `fs` is emptied by the frame clip and never drawn.
 * Fitting it anyway shrank it into a stub that the clip then let through — "C…"
 * at 11pt beside a 160x120 bar that had shown no names at all — which is not a
 * label recovered but one invented. It stays at `fs`, and the clip drops it as
 * it always has.
 */
function breakoutLabelSizes(
  segs: { v: number; text: string }[],
  top: number,
  barH: number,
  total: number,
  fs: number,
  room: number,
): (number | null)[] {
  const values = segs.map((s) => s.v);
  const size: (number | null)[] = values.map(() => fs);
  // The largest size each name can be drawn at in the room beside the bar.
  const fit: number[] = values.map(() => fs);
  // The labels still standing, in bar order: each new one is checked against
  // the last of them, and checked again against the one before if that goes.
  const kept: { j: number; cy: number }[] = [];
  let y = top;
  values.forEach((v, j) => {
    const h = (v / total) * barH;
    const cy = y + h / 2;
    y += h;
    if (!clipToWidth(segs[j].text, fs, room)) return;
    fit[j] = fitToRoom(segs[j].text, fs, room);
    while (kept.length) {
      const prev = kept[kept.length - 1];
      const gap = cy - prev.cy;
      const upper = size[prev.j] as number;
      const lower = size[j] as number;
      // The upper label's ink hangs INK_DOWN below its centre, the lower one's
      // rises INK_UP above its own: clear when the two fit in the gap.
      if (upper * INK_DOWN + lower * INK_UP <= gap) break;
      const fit = (gap / (INK_UP + INK_DOWN)) * SNUG;
      if (fit >= MIN_LABEL_FS) {
        size[prev.j] = Math.min(upper, fit);
        size[j] = Math.min(lower, fit);
        break;
      }
      if (values[prev.j] >= v) {
        size[j] = null;
        break;
      }
      // The one above is the smaller share and goes; this label is then judged
      // against whatever stands above THAT.
      size[prev.j] = null;
      kept.pop();
    }
    if (size[j] !== null) kept.push({ j, cy });
  });
  return size.map((sz, j) => (sz === null ? sz : Math.min(sz, fit[j])));
}

/** A ring label as drawn, with what it takes to draw it again smaller. */
interface RingLabel {
  node: TextNode;
  /** The whole label, before it was clipped to `room`. */
  text: string;
  /** Inside its slice (centred on `px`, no leader) rather than outside it. */
  inside: boolean;
  rightHalf: boolean;
  /** The point on the ring it runs away from (or is centred on), and the middle of its box. */
  px: number;
  cy: number;
  room: number;
  /** The slice's value: of two labels that cannot both stay, the smaller share's goes. */
  v: number;
}

/**
 * A text node's ink as the frame clip will leave it, or `null` when the clip
 * empties it — such a label is not drawn, so it is in nobody's way.
 */
function drawnInk(node: TextNode, width: number) {
  const t = clipTextToFrame([{ ...node }], width)[0];
  if (!t) return null;
  const w = textWidth(t.text, t.fontSize);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const mid = t.y + t.h / 2;
  return { x0: x, x1: x + w, y0: mid - t.fontSize * INK_UP, y1: mid + t.fontSize * INK_DOWN };
}

/** Whether two labels' drawn ink meets, in both directions. */
function inkMeets(a: TextNode, b: TextNode, width: number): boolean {
  const p = drawnInk(a, width);
  const q = drawnInk(b, width);
  if (!p || !q) return false;
  return Math.min(p.x1, q.x1) > Math.max(p.x0, q.x0) && Math.min(p.y1, q.y1) > Math.max(p.y0, q.y0);
}

/**
 * Every label checked against its neighbours where it is drawn, and the scene
 * without the ones that had to go: the outside labels (`clearDrawnRingLabels`)
 * and the inside ones (`clearInsideLabels`).
 */
function clearDrawnLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const kept = clearInsideLabels(
    nodes,
    labels.filter((l) => l.inside),
    width,
  );
  return clearDrawnRingLabels(
    kept,
    labels.filter((l) => !l.inside),
    width,
  );
}

/**
 * Inside labels checked against each other, and the scene without the ones that
 * had to go.
 *
 * WHY THIS EXISTS. Each inside label is fitted to the chord of its OWN slice
 * (`insideFs`) and to nothing beside it. On a small frame the shared size has
 * already reached the floor and the slices are a few points apart, so two names
 * can meet: on a 300x60 pie of 30/25/20/15/10, "De…" and "E…" shared 0.57pt² of
 * ink, and the same pair at 60x300. The pie skips the decoration stage, so
 * nothing downstream was going to catch it.
 *
 * The remedy is the ring's own — SHRINK, THEN DROP, nothing moves — in the form
 * the inside labels' own fit takes, half a point at a time: the pair is drawn
 * smaller (the larger of the two first, re-clipped to its chord at each size)
 * until their ink clears, and where even the floor will not do it the smaller
 * share's label goes and the other returns to the size it had. Only a pair
 * whose ink meets is touched, so a pie whose labels already clear is
 * byte-identical. Measured through the frame clip, like the ring's: a label it
 * empties takes no part.
 */
function clearInsideLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const draw = (l: RingLabel, fs: number) => {
    // Re-clipped at the new size, as `clearDrawnRingLabels` does, and re-centred
    // on the point the label was placed at.
    const text = clipToWidth(l.text, fs, l.room);
    const w = textWidth(text, fs) + 4;
    Object.assign(l.node, { x: l.px - w / 2, y: l.cy - fs * 0.75, w, h: fs * 1.5, text, fontSize: fs });
  };
  const gone = new Set<RingLabel>();
  for (let changed = true; changed;) {
    changed = false;
    for (let i = 0; i < labels.length; i++)
      for (let j = i + 1; j < labels.length; j++) {
        const [a, b] = [labels[i], labels[j]];
        if (gone.has(a) || gone.has(b) || !inkMeets(a.node, b.node, width)) continue;
        changed = true;
        const before = [{ ...a.node }, { ...b.node }];
        let cleared = false;
        for (let f = Math.min(a.node.fontSize, b.node.fontSize) - 0.5; f >= MIN_LABEL_FS && !cleared; f -= 0.5) {
          for (const l of [a, b]) if (l.node.fontSize > f) draw(l, f);
          cleared = !inkMeets(a.node, b.node, width);
        }
        if (cleared) continue;
        Object.assign(a.node, before[0]);
        Object.assign(b.node, before[1]);
        gone.add(a.v < b.v ? a : b);
      }
  }
  if (!gone.size) return nodes;
  const names = new Set([...gone].map((l) => l.node.name));
  return nodes.filter((n) => !names.has(n.name));
}

/**
 * Every outside label checked against its neighbours WHERE IT IS DRAWN, and the
 * scene without the ones that had to go.
 *
 * WHY THIS EXISTS. `outsideFs` budgets each label from an anchor on the FULL
 * radius, round the un-moved centre. Two things draw a label somewhere else. A
 * variable-radius slice is drawn at its own radius, anywhere from half of `r` to
 * all of it, and its label goes with it; an exploded slice is pushed out along
 * its own midline, and so is its label. So labels the budget judged clear could
 * meet: "Cat 6 1%" and "Cat 7 7%" on a 480x300 variable-radius pie were 3pt
 * apart and shared 22pt² of ink, and an exploded slice's label on an ordinary
 * pie landed 58pt² into its neighbour's.
 *
 * Measured on the drawn INK and in both directions, because at different radii
 * two labels on the same side can sit level and still be a label's width apart
 * — a check on height alone would shrink names that were never in each other's
 * way. Only a pair whose ink actually meets is touched, so every chart the
 * budget already got right is byte-identical, including the ones where it was
 * stricter than it needed to be.
 *
 * The remedy is the budget's own — SHRINK, THEN DROP, nothing moves — in the
 * sunburst's form, the same as the breakout bar's (`breakoutLabelSizes`): the
 * pair is shrunk to the height between their centres, and where that is below
 * the floor ONE goes, the smaller share's, and its leader line with it. The
 * leader is `leader-` with the label's own suffix. Shrinking only ever takes ink
 * away, so a pair once cleared stays clear and the passes end; a re-clip at the
 * smaller size can show a few more letters, which is why it is checked again.
 *
 * A LEADER NEEDS ITS LABEL. The frame clip runs after the layout and empties an
 * outside label that has no room, so on a 60x300 variable-radius pie the leader
 * line that was drawn for one stayed on the slide with nothing at its end. Each
 * label the clip empties has its leader taken here, matched by the label's own
 * name suffix; the label itself is left for the clip, which drops it as before.
 *
 * AS THE FRAME CLIP WILL LEAVE IT, which is not always as it leaves here. The
 * label's own room has a floor of `fs`, so on a narrow chart a label can run past
 * the frame, and `clipTextToFrame` then shortens it or empties it. Measured
 * before that, a 60x300 pie had pairs that met in this function and not on the
 * slide — and shrinking one of them let the clip keep a "C…" it had always
 * dropped. So each label is measured through that same clip, and one it empties
 * takes no part: it is not drawn, so it is in nobody's way.
 */
function clearDrawnRingLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const meet = (a: RingLabel, b: RingLabel) => inkMeets(a.node, b.node, width);
  const gone = new Set<RingLabel>();
  for (let changed = true; changed;) {
    changed = false;
    for (let i = 0; i < labels.length; i++)
      for (let j = i + 1; j < labels.length; j++) {
        const [a, b] = [labels[i], labels[j]];
        if (gone.has(a) || gone.has(b) || a.rightHalf !== b.rightHalf || !meet(a, b)) continue;
        changed = true;
        const fit = (Math.abs(a.cy - b.cy) / (INK_UP + INK_DOWN)) * SNUG;
        if (fit < MIN_LABEL_FS) {
          gone.add(a.v < b.v ? a : b);
          continue;
        }
        for (const l of [a, b]) {
          if (l.node.fontSize <= fit) continue;
          // Re-clipped at the new size, as the sunburst does: a smaller font
          // fits more of the name into the same room. Re-anchored from the ring
          // point, because a right-aligned box's x is `px - w`.
          const text = clipToWidth(l.text, fit, l.room);
          const w = textWidth(text, fit) + 4;
          Object.assign(l.node, { x: l.rightHalf ? l.px : l.px - w, y: l.cy - fit * 0.75, w, h: fit * 1.5, text });
          l.node.fontSize = fit;
        }
      }
  }
  // A label the frame clip empties is dropped by it, after this, and its leader
  // would be left pointing at nothing: the leader goes now, the label is the
  // clip's to drop as it always was.
  const emptied = labels.filter((l) => !gone.has(l) && !drawnInk(l.node, width));
  if (!gone.size && !emptied.length) return nodes;
  const leaderOf = (l: RingLabel) => l.node.name?.replace(/^label-/, "leader-");
  const names = new Set([...gone].flatMap((l) => [l.node.name, leaderOf(l)]).concat(emptied.map(leaderOf)));
  return nodes.filter((n) => !names.has(n.name));
}

export function layoutPie(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const values = data.categories.map((_, c) => Math.max(0, data.series[0]?.values[c] ?? 0));
  // `total` is the honest sum shown in the doughnut hole / gauge centre;
  // `denom` guards the angle math against all-zero data (which used to display
  // the fallback "1" as the headline number).
  const total = values.reduce((a, b) => a + b, 0);
  const denom = total || 1;
  const fmt = resolveFormat(values, cfg.numberFormat);
  const doughnut = cfg.kind === "doughnut";
  // Semi-circle gauge: a half-doughnut scorecard (180° arc).
  if (doughnut && cfg.pie?.semi) return layoutGauge(cfg, style, decor, values, total, fmt);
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
  const maxRad = varR ? Math.max(0, ...radiusVals!.map((v) => Math.max(0, v ?? 0))) || 1 : 1;

  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const cx = hasBreakout ? cfg.width * 0.3 : cfg.width / 2;
  const cy = titleH + (cfg.height - titleH - footH) / 2;
  const availH = cfg.height - titleH - footH;
  /**
   * How much of a half-extent the outer labels may take from the arc.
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
  const LABEL_SHARE = 0.5;
  const halfH = availH / 2;
  /**
   * The horizontal margin is SOFT: an outer label is clipped to the room it
   * actually gets (see `room` below), so the margin can be any size and the
   * labels simply say less. Capping it is therefore all this axis needs — the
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
   * `insideFs`) and the funnel's rows and the butterfly's names before them.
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
  const outerLabelsFit = outerFs >= 5;
  const rWidth = hasBreakout ? cfg.width * 0.24 : cfg.width * 0.5 - marginX;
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
  const holeR = doughnut ? r * 0.55 : 0;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  // Slice list: with a breakout, the collapsed categories become one muted
  // "Other" slice drawn last, and the pie rotates so Other faces the bar
  // (its midpoint at 3 o'clock).
  const otherSum = breakout.reduce((a, c) => a + values[c], 0);
  const slices: { v: number; c: number | "other" }[] = [
    ...values.map((v, c) => ({ v, c: c as number | "other" })).filter((s) => !breakout.includes(s.c as number)),
    ...(hasBreakout ? [{ v: otherSum, c: "other" as const }] : []),
  ];
  /** The label a slice gets, so the fit below measures the text that is drawn. */
  const sliceLabelText = (v: number, c: number | "other") =>
    segmentLabel(decor.labelContent ?? ["category", "percent"], {
      value: v,
      fraction: v / denom,
      series: data.series[0]?.name ?? "",
      category: c === "other" ? (cfg.labels?.other ?? "Other") : data.categories[c as number],
      fmt,
      percentDecimals: shareDecimals(v / denom, authoredDecimals(cfg.numberFormat)),
    });

  /**
   * The room an INSIDE label has: the chord of its own slice at the radius the
   * label sits on. A wedge is not a box, and this is the width of the one across
   * the middle of the text — conservative for the corners, which is the right
   * direction for a label that must not cross into the next slice.
   */
  const insideChord = (spanDeg: number) => 2 * (r * 0.62) * Math.sin((Math.min(spanDeg, 180) * Math.PI) / 360);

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
  const insideFs = (() => {
    if (doughnut || varR || !decor.segmentLabels) return fs;
    const wants = slices
      .map(({ v, c }) => ({ span: (v / denom) * 360, text: sliceLabelText(v, c) }))
      .filter((w) => w.span >= 30);
    let f = fs;
    while (f > 5 && wants.some((w) => textWidth(w.text, f) > insideChord(w.span))) f -= 0.5;
    return f;
  })();

  /**
   * How big each OUTSIDE label may be, given the one next to it. `null` drops it.
   *
   * WHY THIS EXISTS. An outside label's only fit rule was `room` below —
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
   * names take before it. Nothing moves, so nothing can end up beside the wrong
   * slice; the smallest slices lose their labels first, because their angular
   * gaps are smallest, and those are the labels worth least. The wedges are all
   * still drawn, so no data leaves the chart.
   *
   * Compared on the SAME SIDE only. Left and right labels are separated by the
   * whole pie horizontally and never collide however close their anchors sit in
   * y — comparing across would drop labels that were never in each other's way.
   *
   * AN ESTIMATE, judged from the full radius round the un-moved centre — which
   * is where every label is drawn unless its slice is exploded or the pie has a
   * variable radius. For those two the labels are checked again once they are
   * drawn, by `clearDrawnRingLabels` at the end of this function; the budget is
   * left as it is so that a chart it already got right does not move.
   */
  const outsideFs: (number | null)[] = (() => {
    if (!outerLabelsFit) return slices.map(() => null);
    let a = hasBreakout ? 90 + ((otherSum / denom) * 360) / 2 : 0;
    const anchors = slices.map(({ v }) => {
      const span = (v / denom) * 360;
      const mid = a + span / 2;
      a += span;
      const p = polar(cx, cy, r + outerFs * 0.8, mid);
      return { y: p.y, right: ((mid % 360) + 360) % 360 < 180, span };
    });
    return anchors.map((me, i) => {
      if (me.span <= 0) return null;
      let gap = Infinity;
      for (let j = 0; j < anchors.length; j++) {
        if (j === i || anchors[j].span <= 0 || anchors[j].right !== me.right) continue;
        gap = Math.min(gap, Math.abs(anchors[j].y - me.y));
      }
      // A lone label on its side has no neighbour to yield to.
      const fs = gap === Infinity ? outerFs : Math.min(outerFs, gap / 1.25);
      return fs >= 5 ? fs : null;
    });
  })();

  let angle = hasBreakout ? 90 + ((otherSum / denom) * 360) / 2 : 0;
  let otherStart = 0;
  const ringLabels: RingLabel[] = [];
  slices.forEach(({ v, c }, sliceIndex) => {
    const span = (v / denom) * 360;
    if (span <= 0) return;
    const other = c === "other";
    if (other) otherStart = angle;
    // Per-slice outer radius: full r normally, scaled by the radius metric in
    // variable-radius mode (floored at half r so small slices stay visible).
    const rr = varR && !other ? r * 0.5 + (Math.max(0, radiusVals![c as number] ?? 0) / maxRad) * (r * 0.5) : r;
    const fill = other
      ? style.neutral
      : (data.series[0]?.colors?.[c as number] ?? style.palette[(c as number) % style.palette.length]);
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

    // NB: `angle` is advanced at the END of this callback, so nothing in here may
    // `return` — an early exit skips the advance and every later slice starts at
    // the same place. It is written as a condition on the block for that reason.
    const inside = span >= 30 && !doughnut && !varR;
    // An outside label now needs room from its NEIGHBOUR as well as from the
    // ring — `outsideFs` is null when even the 5pt floor will not fit between
    // this label and the one next to it on the same side.
    const roomFromNeighbour = outsideFs[sliceIndex];
    if (decor.segmentLabels && (inside || (outerLabelsFit && roomFromNeighbour !== null))) {
      const mid = angle + span / 2;
      const label = sliceLabelText(v, c);
      const p = polar(ecx, ecy, inside ? rr * 0.62 : rr + outerFs * 0.8, mid);
      const rightHalf = ((mid % 360) + 360) % 360 < 180;
      // An OUTSIDE label runs away from the slice edge with nothing to stop it.
      // The radius reserves a FIXED `fs * 7` for labels — a guess, where the
      // breakout path 180 lines below measures the widest label it actually has
      // — so any category name wider than that guess put ink off the chart.
      // "A very long category label indeed" on a 480pt frame reached x = 548:
      // 68pt past the right edge, and neither PowerPoint renderer wraps or clips
      // a text box, so in a deck that is a label lying across whatever sits
      // beside the chart on the slide.
      //
      // Clipped to what is actually there, which is what `clipToWidth` is for
      // and what the agenda already does with its chapter titles.
      //
      // An inside label is bounded by its own SLICE rather than by the frame, so
      // it takes the chord (see `insideChord`) and the size the whole set was
      // shrunk to. Shrink first and clip second, the same order as the funnel's
      // rows and the butterfly's category names: shrinking keeps the whole word,
      // and the clip is only there for the label no floor can fit.
      const lf = inside ? insideFs : (roomFromNeighbour ?? outerFs);
      const room = inside ? insideChord(span) : Math.max(fs, (rightHalf ? cfg.width - p.x : p.x) - 4);
      const shown = clipToWidth(label, lf, room);
      const w = textWidth(shown, lf) + 4;
      // `clipToWidth` answers the EMPTY STRING when not even one character and
      // an ellipsis fit, and an empty text node is not nothing: it still has an
      // origin, and that origin is computed from the label's own anchor out on
      // the ring — 5pt left of a 60x300 doughnut, 2pt under an 80x60 pie. A node
      // that draws no ink is still a shape on the slide, so it is not drawn at
      // all, and the leader that would point at it goes with it.
      if (shown) {
        if (!inside) {
          // Leader line from the arc edge toward the label. Both ends held inside
          // the chart: the ring can sit against the frame's edge on a narrow one,
          // and a leader that runs `outerFs * 0.65` further out then leaves it —
          // 1.3pt to the left of a 60x300 doughnut. A leader is a pointer, so a
          // shorter one still points; the alternative is a line on the slide
          // beside the chart.
          const a = clampToFrame(polar(ecx, ecy, rr + 1, mid), cfg);
          const b = clampToFrame(polar(ecx, ecy, rr + outerFs * 0.65, mid), cfg);
          nodes.push({
            kind: "line",
            x1: a.x,
            y1: a.y,
            x2: b.x,
            y2: b.y,
            stroke: style.mutedText,
            strokeWidth: 0.75,
            name: other ? "leader-other" : `leader-${c}`,
          });
        }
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
        // Checked again where it is drawn — see `clearDrawnLabels`.
        ringLabels.push({ node, text: label, inside, rightHalf, px: p.x, cy: p.y, room, v });
      }
    }
    angle += span;
  });

  // Detail bar for the breakout categories, joined by connector lines.
  if (hasBreakout && otherSum > 0) {
    const barW = fs * 2.8;
    const barH = Math.min(r * 1.9, cfg.height - titleH - footH - fs * 2);
    const barX = cfg.width * 0.64;
    const barY = cy - barH / 2;
    const mainsCount = slices.length - 1;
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
    const segs = breakout.map((c) => ({ v: values[c], text: sliceLabelText(values[c], c) }));
    const labelFs = breakoutLabelSizes(segs, barY, barH, otherSum, fs, cfg.width - labelX);
    breakout.forEach((c, j) => {
      const h = (values[c] / otherSum) * barH;
      const fill = data.series[0]?.colors?.[c] ?? style.palette[(mainsCount + j) % style.palette.length];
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
  }

  if (doughnut) {
    /**
     * The total in the middle, fitted to the HOLE it sits in.
     *
     * It was drawn at `fs * 1.3` whatever the ring's size, so on a small frame
     * at a large font the number was taller than the whole chart — 22.3pt below
     * the foot of an 80x60 doughnut at 32pt — and wider than the hole it is
     * supposed to be inside at almost any cramped size. A label is fitted to the
     * mark it sits on; here the mark is a circle of radius `holeR`, so the
     * bound is that circle's own box, and past the floor there is no number
     * rather than one lying across the ring.
     */
    const holeBox = holeR * 2;
    const text = formatNumber(total, fmt);
    let holeFs = Math.min(fs * 1.3, holeBox / 1.8);
    while (holeFs > MIN_LABEL_FS && textWidth(text, holeFs, true) > holeBox * 0.9) holeFs -= 0.5;
    // The box moves with the font, and is `fs` ITSELF where the font was not
    // shrunk: `holeFs / 1.3` is 9.999999999999998 for an `fs` of 10, which
    // rounds to a different EMU and moved a showcase slide by a tenth of a
    // point. A last resort that changes an ordinary chart is not one.
    const holeUnit = holeFs === fs * 1.3 ? fs : holeFs / 1.3;
    if (holeFs >= MIN_LABEL_FS && textWidth(text, holeFs, true) <= holeBox * 0.9)
      nodes.push({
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
      });
  }

  return {
    nodes: clearDrawnLabels(nodes, ringLabels, cfg.width),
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

/**
 * Where a gauge's slice labels sit, in multiples of the chart font: the centre of
 * a label is `GAUGE_LABEL_OUT` outside the arc, and its box is
 * `GAUGE_LABEL_BOX` tall. A label for a slice at the very top is therefore
 * `OUT + BOX / 2` above the arc's peak, and one at the flat side hangs
 * `BOX / 2` below the centre line — the two bands the layout reserves.
 */
const GAUGE_LABEL_OUT = 0.8;
const GAUGE_LABEL_BOX = 1.5;

/**
 * How big each slice label may be, given the one next to it. `null` drops it.
 *
 * The gauge is a doughnut drawn over half a circle, and its labels crowd for
 * exactly the reason the full pie's outside labels did — 46 pairs of `label`
 * on `label` in the sweep, the same shape and the same cause. It never got the
 * fix the pie had because `layoutGauge` is a separate function that leaves
 * before any of that code runs.
 *
 * Same rule, then: SHRINK, THEN DROP, and nothing moves — so no name can end
 * up beside the wrong wedge with its leader pointing at it. Compared on the
 * SAME SIDE only, because the two halves are separated by the whole arc and
 * never collide however close their anchors sit in y.
 *
 * "Nothing moves" is true because the label band (`GAUGE_LABEL_OUT`) keeps the
 * vertical clamp from engaging: a clamped label is not where this compared it.
 */
function gaugeLabelSizes(
  values: number[],
  denom: number,
  cx: number,
  cy: number,
  r: number,
  fs: number,
  enabled: boolean,
): (number | null)[] {
  if (!enabled) return values.map(() => null);
  let a = 270;
  const anchors = values.map((v) => {
    const span = (v / denom) * 180;
    const mid = a + span / 2;
    a += span;
    const p = polar(cx, cy, r + fs * GAUGE_LABEL_OUT, mid);
    return { y: p.y, right: ((mid % 360) + 360) % 360 < 180, span };
  });
  return anchors.map((me, i) => {
    if (me.span <= 0) return null;
    let gap = Infinity;
    for (let j = 0; j < anchors.length; j++) {
      if (j === i || anchors[j].span <= 0 || anchors[j].right !== me.right) continue;
      gap = Math.min(gap, Math.abs(anchors[j].y - me.y));
    }
    // A lone label on its side has no neighbour to yield to.
    // 1.5, not the pie's 1.25: a gauge label's box is `lf * 1.5` tall where an
    // outside pie label's is 1.25, and a divisor copied from the other rule
    // leaves the pairs it was supposed to separate touching by the difference.
    const size = gap === Infinity ? fs : Math.min(fs, gap / GAUGE_LABEL_BOX);
    return size >= MIN_LABEL_FS ? size : null;
  });
}

/**
 * Semi-circle gauge (half doughnut): categories fill a 180° arc across the top
 * (9 o'clock → 12 → 3 o'clock), with a big total in the open centre. A
 * scorecard staple.
 */
function layoutGauge(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  values: number[],
  total: number,
  fmt: ReturnType<typeof resolveFormat>,
): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const denom = total || 1;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const availH = cfg.height - titleH - footH;
  const cx = cfg.width / 2;
  /** The label each slice will get, so the margin can be measured rather than guessed. */
  const sliceLabel = (v: number, c: number) =>
    segmentLabel(decor.labelContent ?? ["category", "percent"], {
      value: v,
      fraction: v / denom,
      series: data.series[0]?.name ?? "",
      category: data.categories[c],
      fmt,
      percentDecimals: shareDecimals(v / denom, authoredDecimals(cfg.numberFormat)),
    });
  // The side margin has to hold the LABELS. `fs * 3` is 30pt at the default
  // font, and "Others 12%" is 58 — so the outer labels of the shipped showcase
  // gauge ran 32pt past the right edge of the slide. Measure the widest label
  // and reserve that, never less than the old guess (so a gauge whose labels
  // are short is unchanged).
  const sideMargin = decor.segmentLabels
    ? Math.max(fs * 3, values.reduce((m, v, c) => Math.max(m, textWidth(sliceLabel(v, c), fs) + 4), 0) + fs * 0.8)
    : fs * 3;
  /**
   * THE LABEL BAND. A label for a slice near the top is centred `GAUGE_LABEL_OUT`
   * outside the arc, so on an untitled gauge it started above y=0, was clamped
   * onto the arc, and two such labels were clamped onto each other. The arc now
   * starts below a band tall enough for a full-size label, and stops short of the
   * foot by the half a label that hangs below the flat side — so no label needs
   * the vertical clamp. A gauge with no slice labels needs neither and keeps
   * its old `fs * 0.3` and its old height, and so does one too short to pay for
   * the band and still leave the arc its 20pt floor — it is still a gauge, and
   * its labels are clamped as they always were.
   */
  const hang = fs * (GAUGE_LABEL_BOX / 2);
  const fullBand = fs * GAUGE_LABEL_OUT + hang;
  const banded = !!decor.segmentLabels && availH - fullBand - hang >= 20;
  const band = banded ? fullBand : fs * 0.3;
  const rMax = banded ? Math.min(availH * 0.82, availH - band - hang) : availH * 0.82;
  const r = Math.max(20, Math.min(cfg.width / 2 - sideMargin, rMax));
  const cy = titleH + r + band; // arc peak below the label band, flat side at cy
  const innerR = r * 0.58;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  /**
   * Where the big centre total will land, computed BEFORE the labels are placed.
   *
   * The note at its own push says "the centre is empty by construction so there
   * is nothing for it to land on". That is true of the centre and not of the
   * BOX: the total is clamped to stay inside the chart, and on a short gauge the
   * clamp carries it down into the band the slice labels use. 58 pairs of
   * `label` on `gauge-total` in the variant sweep — a number the gauge exists to
   * show, with a category name printed through it.
   *
   * The total wins, which is the same verdict its own note reaches for a
   * different reason. It is the headline; a slice label is a name for one wedge,
   * and the leader line still points at that wedge whether or not the name is
   * beside it.
   */
  /**
   * FITTED TO THE ARC IT SITS IN, which it was not.
   *
   * The box is `r * 2` wide and the text was always `fs * 1.7`, so on a small
   * gauge the number is drawn WIDER than its own box — centred, it then spills
   * equally off both sides. At 160x120 and an 18pt font that is a 30.6pt number
   * in a 40pt box, reaching 22pt to the left of where the box starts and onto
   * the slice label there. A box-to-box check cannot see it, which is how it
   * survived the check that was written for exactly this collision.
   *
   * Measured BOLD, because it is drawn bold. The first version asked `textWidth`
   * for the plain width and came out 2% short — enough that an 80x60 gauge still
   * had a 40.8pt number in a 40pt box and the test written for this caught it.
   *
   * Shrunk, not dropped, and not clamped either: the note at the push below is
   * right that this is the number the gauge exists to show. It stays as large as
   * the arc can hold it. Below the legibility floor there is nothing sensible
   * left to do, so the floor wins and the number is small but present — a gauge
   * with no total is not a gauge.
   */
  const totalFsPre = Math.max(
    MIN_LABEL_FS,
    Math.min(fs * 1.7, ((r * 2 - 2) / Math.max(1, textWidth(formatNumber(total, fmt), 1, true))) as number),
  );
  const totalHPre = (fs * 2 * totalFsPre) / (fs * 1.7);
  const totalBox = {
    x: cx - r,
    y: Math.max(0, Math.min(cy - totalFsPre, cfg.height - totalHPre)),
    w: r * 2,
    h: totalHPre,
  };

  const gaugeFs = gaugeLabelSizes(values, denom, cx, cy, r, fs, !!decor.segmentLabels);

  let angle = 270; // start at 9 o'clock, sweep clockwise over the top to 3 o'clock
  values.forEach((v, c) => {
    const span = (v / denom) * 180;
    if (span <= 0) return;
    const fill = data.series[0]?.colors?.[c] ?? style.palette[c % style.palette.length];
    const a0 = ((angle % 360) + 360) % 360;
    nodes.push({
      kind: "wedge",
      cx,
      cy,
      r,
      innerR,
      startAngle: a0,
      endAngle: a0 + span,
      fill,
      stroke: style.background,
      strokeWidth: 1,
      name: `slice-${c}`,
    });
    if (decor.segmentLabels) {
      const mid = angle + span / 2;
      const label = sliceLabel(v, c);
      const p = polar(cx, cy, r + fs * GAUGE_LABEL_OUT, mid);
      /**
       * FITTED TO THE CHART, then dropped.
       *
       * The x below is clamped into the frame, and a clamp cannot place a box
       * wider than the frame: `Math.min(cfg.width - w, …)` goes negative, the
       * `Math.max(0, …)` pins it to the left edge, and the label runs off the
       * right — 60.6pt past a 60x300 gauge, 40.6pt past an 80x60 one. The side
       * margin above sizes the arc so the labels fit, but it cannot make room
       * that a 60-point-wide chart does not have.
       *
       * Same shrink-then-drop as every other label here: a gauge with no room
       * for its legends is still a gauge, and its total is drawn in the middle.
       */
      // Starts from the neighbour budget rather than the chart font, then the
      // frame fit below narrows it further if the chart is also too narrow.
      const budget = gaugeFs[c];
      if (budget == null) {
        angle += span;
        return;
      }
      let lf = budget;
      while (lf > MIN_LABEL_FS && textWidth(label, lf) + 4 > cfg.width) lf -= 0.5;
      if (textWidth(label, lf) + 4 > cfg.width) {
        angle += span;
        return;
      }
      const w = textWidth(label, lf) + 4;
      const rightHalf = ((mid % 360) + 360) % 360 < 180;
      // Both ends held inside the chart, exactly as the pie's own leaders are:
      // the arc can sit against the frame's edge on a narrow gauge, and a leader
      // reaching `fs * 0.65` further out then leaves it. A pointer that is a
      // little shorter still points.
      const a = clampToFrame(polar(cx, cy, r + 1, mid), cfg);
      const b = clampToFrame(polar(cx, cy, r + fs * 0.65, mid), cfg);
      nodes.push({
        kind: "line",
        x1: a.x,
        y1: a.y,
        x2: b.x,
        y2: b.y,
        stroke: style.mutedText,
        strokeWidth: 0.75,
        name: `leader-${c}`,
      });
      // Clamped as a floor: the margin above sizes the arc so the labels fit,
      // but on a chart too narrow to hold them at all the arc bottoms out at
      // its 20pt minimum and the label would still leave the canvas.
      const lx = Math.max(0, Math.min(cfg.width - w, rightHalf ? p.x : p.x - w));
      // Clamped vertically too. A slice ending near the gauge's flat side puts
      // its label level with the centre line, and on a short chart the centre
      // line is close enough to the foot that the box hangs 6pt below it. The
      // leader above says which slice this names, so a label nudged up off the
      // edge still reads as that slice's.
      // CLEAR OF THE TITLE, not merely on the canvas — the fourth time this
      // engine has clamped a label to y=0 and found the title already there. A
      // slice near the top of the arc puts its label above the arc's peak, and on
      // a short gauge `Math.max(0, …)` pinned it into the title's band: 16 pairs
      // in the variant sweep, every one of them a gauge.
      //
      // Moved rather than dropped, because the leader line is already drawn and
      // still points at the wedge — a label a few points lower still reads as
      // that slice's, which is the same argument the vertical clamp below makes.
      const ly = Math.max(
        titleInkBottom(cfg, style),
        Math.min(cfg.height - lf * GAUGE_LABEL_BOX, p.y - lf * (GAUGE_LABEL_BOX / 2)),
      );
      // THE CENTRE TOTAL WINS. Its box is clamped into the chart too, and on a
      // short gauge that carries it down into this band. The leader line is
      // already drawn and still points at the wedge, so what is lost is a name,
      // not the identification.
      if (
        lx < totalBox.x + totalBox.w &&
        totalBox.x < lx + w &&
        ly < totalBox.y + totalBox.h &&
        totalBox.y < ly + lf * GAUGE_LABEL_BOX
      ) {
        angle += span;
        return;
      }
      nodes.push({
        kind: "text",
        x: lx,
        y: ly,
        w,
        h: lf * GAUGE_LABEL_BOX,
        text: label,
        fontSize: lf,
        color: style.text,
        align: rightHalf ? "left" : "right",
        valign: "middle",
        name: `label-${c}`,
      });
    }
    angle += span;
  });
  // Big total in the open centre of the arc.
  // Computed with the label budget above, so the box the labels were checked
  // against is the box that is drawn. Two copies of this arithmetic is how a
  // collision check comes to guard a rectangle nothing occupies.
  const totalFs = totalFsPre;
  const totalH = totalHPre;
  nodes.push({
    kind: "text",
    x: cx - r,
    // HELD INSIDE THE CHART. Hung from the centre line it is `fs * 1.7` tall at
    // a font of the same size, so on a 60pt gauge at 18pt the box ends 5pt below
    // the chart. Clamped rather than shrunk or dropped: this is the number the
    // gauge exists to show, the centre is empty by construction so there is
    // nothing for it to land on, and a gauge whose own total is a few points
    // higher than the centre line still reads as that total.
    y: Math.max(0, Math.min(cy - totalFs, cfg.height - totalH)),
    w: r * 2,
    h: totalH,
    text: formatNumber(total, fmt),
    fontSize: totalFs,
    bold: true,
    color: style.text,
    align: "center",
    valign: "middle",
    name: "gauge-total",
  });

  return {
    nodes,
    anchors: {
      categoryX: values.map(() => cx),
      categoryWidth: values.map(() => r),
      columnTop: values.map(() => cy - r),
      columnValue: values,
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r },
    },
  };
}
