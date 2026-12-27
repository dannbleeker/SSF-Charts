import type { SceneNode, TextNode } from "./scene";
import { textWidth } from "./scene";
import { maxOf, minOf } from "./agg";
import { BoxHash, gridCellFor, gridCellRobust } from "./grid";
import { MIN_LABEL_FS } from "./layout/frame";

/**
 * Global label de-collision pass (a lightweight take on think-cell's
 * guaranteed non-overlapping labels): after layout + decorations, outside
 * labels (totals, difference/value-line labels, series labels) are
 * nudged upward (a point's number, or a difference caption, also downward) until they clear every other label's tight box.
 * Inside-segment and axis labels stay fixed — they own their space.
 */

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Movable label name prefixes, in nudge-priority order (later = moves). */
const MOVABLE = [
  /^total-/,
  /^value-line-label/,
  // The column series' names and the combo LINE's name share one gutter, so
  // they share one rank. Separate tiers put the line's name in the later one,
  // where it settled against names already fixed and could only move UP —
  // so on a 160x120 combo at the default font it climbed from 58.5 to 31.0,
  // past "Services" at 48.6, and the gutter read Margin % / Services / Product
  // top to bottom against lines running the other way. A label that names
  // someone else's line is the failure the settle order below exists to
  // prevent, and it is prevented WITHIN a rank only: same rank, sorted
  // bottom-up, each nudge moves a label away from the one beneath it, so two of
  // them can never cross.
  /^(?:combo-)?series-label-/,
  /^diff-label$/,
  // The combo line's point labels, LAST so they are the ones that move: the
  // column's value label is anchored to the bar it sits on, where the line's
  // label is a floater above a point. They were absent, so on an ordinary
  // 480x300 combo at the default font a line label and a column label were drawn
  // through each other — this pass exists for exactly that and was simply never
  // told about them.
  /^combo-label-/,
];

/**
 * Labels that may be flipped BELOW their mark when there is no room above.
 *
 * The nudge only goes up, for a good reason — of two labels naming different
 * things, pushing one down crosses the one beneath it and they end up naming
 * each other's marks. That reason does not apply to a label anchored to a
 * single POINT: below its point is as true as above it, which is where
 * think-cell puts one when the room above is spent.
 *
 * Without the flip these labels had nowhere to go. On a 480x300 combo at a 26pt
 * font a line's point label sat on the column total beneath it, was nudged 143
 * points up over ten tries, and came to rest inside the TITLE — every nudge
 * legal, the budget exhausted, and the collision merely relocated onto a worse
 * partner. Restricted to this list rather than opened to every movable label,
 * because a series label really can be reordered by moving down.
 */
const FLIPPABLE = [/^combo-label-/];

/**
 * The furthest a label anchored to a single mark may be nudged, in multiples of
 * its own font size. Past this it is restored to where the layout put it, and
 * `unplaceableComboLabels` decides whether it survives at all.
 */
const MAX_ANCHORED_TRAVEL = 2;

/**
 * The farthest `resolveLabelCollisions` carries a label that is not anchored to
 * a single mark: ten upward steps of 0.55 em, in multiples of its own size. A
 * series name is free to travel this far, so a placer that is meant to do at
 * least as well as the pass it replaces for them must be allowed the same.
 */
export const MAX_NUDGE_TRAVEL = 5.5;

/**
 * Flippable labels whose bound BELOW is measured from their mark: a combo's point
 * labels, which hang just above a marker they name.
 */
const POINT_LABEL = /^combo-label-/;

/**
 * Labels that may step DOWN when the climb is blocked or spent, though they are
 * not anchored to a single point: the difference caption.
 *
 * It reads to the right of an arrow and says the same from a little lower, so
 * `MAX_LOWER` font sizes of travel is nothing the arrow cannot carry. It needs
 * this where the arrow is not drawn at all (a mekko, a 100% stack: every column
 * shares the plot ceiling, so there is no value axis to measure against) and the
 * caption stands on the plot ceiling, in the row of the column totals, with the
 * top of the canvas over its head. Seven mekko columns at 480x300 laid "+100%"
 * on the fourth column's total (40.6 pt2), and no upward nudge could clear it.
 *
 * Not FLIPPABLE: that list also caps the CLIMB at two font sizes, and this
 * caption has always been free to climb the full 5.5.
 */
const LOWERABLE = [/^diff-label$/];

/** The farthest a LOWERABLE label may step down from where the layout put it, in font sizes. */
const MAX_LOWER = 2;

const canFlip = (name: string | undefined) => !!name && FLIPPABLE.some((re) => re.test(name));
const canLower = (name: string | undefined) => !!name && LOWERABLE.some((re) => re.test(name));

const movableRank = (name: string | undefined): number => {
  if (!name) return -1;
  return MOVABLE.findIndex((re) => re.test(name));
};

/** Actual painted extent of a text node, given its alignment. */
export function tightBox(n: TextNode): Box {
  const w = Math.min(n.w, textWidth(n.text, n.fontSize, n.bold));
  const h = Math.min(n.h, n.fontSize * 1.25);
  const x = n.align === "left" ? n.x : n.align === "right" ? n.x + n.w - w : n.x + (n.w - w) / 2;
  const y = n.valign === "top" ? n.y : n.valign === "bottom" ? n.y + n.h - h : n.y + (n.h - h) / 2;
  return { x, y, w, h };
}

export const overlaps = (a: Box, b: Box) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;

/** A point's number a little smaller where it hangs over its mark, where that clears it: `true`, or `false` and as it was. */
function smallerAtHome(node: TextNode, settled: BoxHash<Box>): boolean {
  const { fontSize } = node;
  if (node.valign !== "bottom") return false;
  for (let f = fontSize - 0.5; f >= Math.max(MIN_LABEL_FS, fontSize * 0.7); f -= 0.5) {
    node.fontSize = f;
    const box = tightBox(node);
    if (!settled.some(box, (s) => overlaps(box, s))) return true;
  }
  node.fontSize = fontSize;
  return false;
}

export function resolveLabelCollisions(nodes: SceneNode[], canvasH?: number): void {
  // A band's name settles last (`settleBandLabels`) and finds its own place: nothing here moves for it.
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && !/^band-label-/.test(n.name ?? ""));
  const fixed: Box[] = [];
  const movable: { node: TextNode; rank: number }[] = [];
  for (const t of texts) {
    const rank = movableRank(t.name);
    if (rank >= 0) movable.push({ node: t, rank });
    else fixed.push(tightBox(t));
  }
  // Lower rank settles first and becomes an obstacle for the rest; within a
  // rank, the LOWEST label settles first.
  //
  // The order within a rank used to be the order the layout emitted, and the
  // nudge only ever goes up — so of two overlapping labels the one that
  // happened to come first stayed put and the other was pushed past it. On a
  // chart dense enough that its series labels cannot all fit at their minimum
  // gap, that reordered them: every label still on the canvas, each naming the
  // wrong line. Settling bottom-up makes the nudge move a label AWAY from the
  // one below it, which can never cross.
  movable.sort((a, b) => a.rank - b.rank || b.node.y - a.node.y);

  // Spatial hash over the settled boxes so each movable label tests only its
  // neighbourhood, not the whole settled set on every one of its ≤10 nudges. The
  // exact `overlaps` test still decides, so the nudged positions are identical.
  //
  // The cells that answer overlap tests are sized by a typical box, so one wide title does not make every label
  // share a bucket with it; `climbIntoGap` looks at the cells of the widest box (`nearby`), as it always has.
  const boxes = [...fixed, ...movable.map((m) => tightBox(m.node))];
  const settled = new BoxHash<Box>(gridCellRobust(boxes), gridCellFor(boxes));
  for (const b of fixed) settled.insert(b, b);
  for (const { node } of movable) {
    const startY = node.y;
    let box = tightBox(node);
    let tries = 0;
    let clear = !settled.some(box, (s) => overlaps(box, s));
    // How far a label anchored to a SINGLE MARK may travel before it stops being
    // that mark's label. The budget below is ten steps of 0.55 em, so without a
    // bound a combo point label could climb 5.5 times its own font size: measured
    // over 25 kinds x 8 frames x 7 fonts, 68 of them moved and the worst went
    // 123pt — five em — ending as a number floating in the title band with
    // nothing under it, while every other family stayed within 1.7em. A label
    // that far from its point is not labelling it, and the reader has no way to
    // tell which point it came from.
    //
    // Restored rather than left where the climb ran out, which is what the flip
    // below already does and for the same reason: a label that moved and did not
    // clear collides somewhere its author did not choose.
    //
    // Only the anchored ones (`FLIPPABLE`, a combo's point labels). A series label names a LINE and reads correctly anywhere along
    // it, and a total names the column beneath it however high it sits.
    const cap = canFlip(node.name) ? node.fontSize * MAX_ANCHORED_TRAVEL : Infinity;
    while (!clear && tries < 10) {
      if (startY - node.y + node.fontSize * 0.55 > cap) {
        node.y = startY;
        box = tightBox(node);
        break;
      }
      node.y -= node.fontSize * 0.55; // nudge upward
      box = tightBox(node);
      tries++;
      if (box.y < 0) {
        // Nudging would push the label off the top of the canvas (y=0 for every
        // chart). An overlapping label still reads; an off-canvas one is lost — so
        // give up and restore. Without this, a column total sharing the totals row
        // with the fixed grand-total label was nudged clean off the top.
        node.y = startY;
        box = tightBox(node);
        break;
      }
      clear = !settled.some(box, (s) => overlaps(box, s));
    }
    // Not for a point label: its own flip decides it, and `tightLabelPriority` what is left.
    if (!clear && !canFlip(node.name)) {
      const climbed = node.y;
      if (climbIntoGap(node, startY, Math.min(cap, node.fontSize * 5.5), settled)) {
        box = tightBox(node);
        clear = true;
      } else node.y = climbed;
    }
    // Up was blocked or spent, so try BELOW the mark — from the label's own
    // starting point, never from wherever the failed climb left it. Only for a
    // label anchored to a single point (see FLIPPABLE), and only while the
    // canvas height is known: without it there is no bottom edge to refuse at,
    // and this would push labels off the foot of the chart the way the guard
    // above stops it pushing them off the head.
    if (!clear && canvasH != null && (canFlip(node.name) || canLower(node.name))) {
      node.y = startY;
      /**
       * HOW FAR BELOW ITS MARK A POINT LABEL MAY LAND, which the climb above has a
       * cap for and this loop had none.
       *
       * Ten steps of 0.55 em is 5.5 em, and the first text-clear spot was taken
       * wherever it fell. A combo's "66" went from y 103 to 158 — 3.8 em under
       * its own marker, inside the column beneath it and under that column's "68"
       * — because another label had flipped into the space beneath the marker
       * first and the only clear spot left was past it. That is the failure the
       * cap exists to prevent ("a label that far from its point is not labelling
       * it"), reached by the other direction. About 1% of random default-font
       * combos end with a point label two em or more under its marker.
       *
       * Measured from the MARK, not from where the label started: the label
       * starts above its marker, so getting just under it already costs 1.7-2.2
       * em, and the climb's own bound (travel from the start) would refuse the
       * ordinary flip. The mark is read off the label's own box — `valign` says
       * which edge faces it (a point label hangs above its marker, so its bottom).
       * Refused, the label stays home like every other label that found no place,
       * and `unplaceableComboLabels` decides whether it survives.
       */
      const home = tightBox(node);
      const markY = node.valign === "bottom" ? home.y + home.h : node.valign === "top" ? home.y : home.y + home.h / 2;
      const reach = POINT_LABEL.test(node.name ?? "")
        ? markY + node.fontSize * MAX_ANCHORED_TRAVEL
        : canLower(node.name)
          ? home.y + node.fontSize * MAX_LOWER
          : Infinity;
      // On the way down a point's number passes its own mark: a place there is the last one taken.
      const past = POINT_LABEL.test(node.name ?? "") ? markY + node.fontSize * 0.25 : -Infinity;
      let onMark: number | undefined;
      for (let down = 0; down < 10; down++) {
        node.y += node.fontSize * 0.55;
        const cand = tightBox(node);
        if (cand.y + cand.h > canvasH) break;
        if (cand.y > reach) break;
        if (!settled.some(cand, (s) => overlaps(cand, s))) {
          if (cand.y < past) onMark ??= node.y;
          else {
            clear = true;
            break;
          }
        }
      }
      // Neither direction cleared: leave it where the layout put it. A label
      // moved and still colliding is strictly worse than one that never moved —
      // it collides somewhere its author did not choose. A point's number that found a
      // place only on its own mark is drawn a little smaller at home, or else takes it.
      if (!clear) {
        node.y = startY;
        if (onMark !== undefined && !smallerAtHome(node, settled)) node.y = onMark;
      }
      box = tightBox(node);
    }
    settled.insert(box, box);
  }
}

/**
 * WHAT A SLOT KEEPS OFF EVERY OBSTACLE, and it is not for looks. `overlaps`
 * above is a strict inequality over floats, and two boxes that touch exactly —
 * which is what "the nearest free centre" is, by construction — come out of the
 * sums a hair either side of equal. `resolveLabelCollisions` then sees an
 * overlap, nudges the label it settles second, and the slot is gone.
 *
 * Measured on the names `seriesLabelNodes` shrinks to fit, whose pitch is
 * EXACTLY their tight height (`step / 1.25` at a 1.25 box): seven touching names
 * on a 120x90 dual-axis combo each climbed a step or two through that pass, and
 * the top one onto a line name placed in the clear air above them.
 */
const AIR = 0.05;

/**
 * The vertical centre NEAREST `want` at which a label `h` tall, painting across
 * `x0..x1`, keeps clear of `obstacles` — or null when no centre within
 * `maxTravel` of it does.
 *
 * ONE DIMENSION ON PURPOSE. A name in the right-hand gutter may move up or down
 * its strip and nowhere else: sideways is the plot on one side and the canvas
 * edge on the other, and a name that left its column would stop reading as part
 * of the strip. So the question is only which stretches of y an obstacle shuts
 * the label out of, and every answer is either `want` itself or one of those
 * stretches' two ends — just above an obstacle or just below it.
 *
 * `lo` and `hi` bound the label's own painted extent (the title's ink above,
 * the canvas below), not its centre, so a caller passes the same limits it
 * would give a box.
 */
export function nearestClearCentre(
  want: number,
  h: number,
  x0: number,
  x1: number,
  lo: number,
  hi: number,
  obstacles: Box[],
  maxTravel: number,
): number | null {
  const half = h / 2;
  const a = lo + half;
  const b = hi - half;
  if (b < a) return null;
  // A centre c is shut out by an obstacle in this column when it lies strictly
  // inside (top - half - AIR, bottom + half + AIR): the label's box would then
  // cross it or come within AIR of it.
  const shut = obstacles
    .filter((o) => o.x < x1 && o.x + o.w > x0)
    .map((o): [number, number] => [o.y - half - AIR, o.y + o.h + half + AIR]);
  const free = (c: number) => c >= a && c <= b && !shut.some(([s, e]) => c > s && c < e);
  const candidates = [want, a, b, ...shut.flat()];
  let best: number | null = null;
  for (const c of candidates) {
    if (!free(c) || Math.abs(c - want) > maxTravel) continue;
    if (best == null || Math.abs(c - want) < Math.abs(best - want)) best = c;
  }
  return best;
}

/**
 * Whether a box meets text that stands where it is for a combo's point labels: the column totals, every label that
 * does not move for anyone (column labels, axes, names) and the line's own name. A spot a number is moved to must
 * clear these, or the de-collision after it drops the number for standing there.
 */
export function standingTexts(nodes: SceneNode[]): (b: Box) => boolean {
  const boxes = nodes
    .filter(
      (n): n is TextNode =>
        n.kind === "text" &&
        !!n.text &&
        (/^(?:total|combo-series-label)-/.test(n.name ?? "") || movableRank(n.name) < 0),
    )
    .map(tightBox);
  const hash = new BoxHash<Box>(gridCellRobust(boxes));
  for (const b of boxes) hash.insert(b, b);
  return (b) => hash.some(b, (o) => overlaps(b, o));
}

/** The area two boxes share: the repo's rule for two numbers drawn through each other is more than a point squared. */
const sharedArea = (a: Box, b: Box) =>
  Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) *
  Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));

/** The point labels `separatePointLabels` moved off where they hung: of two on each other, these go first. */
export const movedPointLabels = new WeakSet<TextNode>();

/**
 * The numbers of lines close together at one category (upright they are separated by `separatePointLabels` and can be
 * nudged back onto one another by the de-collision after it; sideways they stand beside their marks and meet when the
 * values are close): of two on each other the one that was moved goes first, and otherwise the later line's, so the
 * first is not drawn through. Per category and in series order, so a category's cost is its square in the series
 * count (capped).
 */
function dropPointLabelsOnEachOther(points: TextNode[], drop: Set<SceneNode>): void {
  const byCategory = new Map<string, TextNode[]>();
  for (const p of points) {
    const c = (p.name ?? "").slice((p.name ?? "").lastIndexOf("-") + 1);
    const g = byCategory.get(c);
    if (g) g.push(p);
    else byCategory.set(c, [p]);
  }
  for (const g of byCategory.values()) {
    if (g.length > 48) continue;
    const kept: ReturnType<typeof tightBox>[] = [];
    // The ones still where they hung come first and are kept; then the moved ones, each series after the last.
    g.sort((p, q) => Number(movedPointLabels.has(p)) - Number(movedPointLabels.has(q)));
    for (const p of g) {
      // The paint, not the line box (which is a quarter taller): two numbers whose boxes touch are not on each other.
      const t = tightBox(p);
      const b = { x: t.x, y: t.y + p.fontSize * 0.2, w: t.w, h: p.fontSize * 1.01 };
      if (kept.some((k) => sharedArea(b, k) > 1)) drop.add(p);
      else kept.push(b);
    }
  }
}

/**
 * A combo chart's two families of value labels — the column totals and the
 * line's point labels — can both want the same band on a short frame, and on a
 * short frame neither can move.
 *
 * `resolveLabelCollisions` above resolves every one of these if the canvas is
 * unbounded: the point label is FLIPPABLE, so it goes below its point, landing
 * at y 57-75 on a 60pt-tall chart. That destination is off the bottom, so the
 * flip is correctly refused and the label stays where the layout put it —
 * drawn through the total. Shrinking does not help either, because the two are
 * centred at the same y whenever the column total and the line value coincide,
 * which is a property of the DATA.
 *
 * So one of them has to go, and `decor.tightLabelPriority` says which. This runs
 * AFTER de-collision on purpose: only labels that are still colliding once every
 * legal move has been tried are dropped, so a roomy chart keeps both and so does
 * a short chart whose data happens to separate them.
 *
 * Returns the nodes to drop rather than mutating, so the caller owns the scene
 * array and this stays a pure decision — the same split as `positionalSweepPlan`
 * and `chooseGroupMembers`.
 */
export function unplaceableComboLabels(nodes: SceneNode[], priority: "columns" | "line" = "columns"): Set<SceneNode> {
  // `!!n.text`, never `n.text.trim()`: `text` is `string` in the types and a
  // number in a config someone pasted, so calling a string method on it throws.
  // `resolveLabelCollisions` above tests truthiness for the same reason and
  // `textWidth` coerces with `String(text ?? "")`. The hostile-input sweep
  // caught this within one run of adding it.
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const totals = texts.filter((t) => /^total-/.test(t.name ?? ""));
  const points = texts.filter((t) => /^combo-label-/.test(t.name ?? ""));
  const drop = new Set<SceneNode>();
  dropPointLabelsOnEachOther(points, drop);
  // The loser is dropped, the winner is left exactly as de-collision settled it.
  const [losers, keepers] = priority === "line" ? [totals, points] : [points, totals];
  // Only "is there anything to drop". This used to also require the KEEPER
  // family to exist, which is why a HORIZONTAL combo — which draws no column
  // totals at all — got no drop pass whatever it collided with, and its point
  // labels sat on the line's own name with nothing able to separate them.
  if (!losers.length) return drop;
  // The keeper family, plus every label that will not move for anyone: the
  // title, the category names, the segment labels. A point label capped to two
  // em of travel can no longer climb out from under those, and one left sitting
  // on a category name is as unreadable as one sitting on a total. Movable
  // labels are deliberately not in this list — they may still settle elsewhere,
  // and dropping a label because of something that has not stopped moving is
  // how a pass like this starts eating its own output.
  const others = [
    ...keepers,
    ...texts.filter((t) => movableRank(t.name) < 0),
    // The line's own NAME, which settles a rank ahead of these labels and so is
    // fixed by the time they are placed — movable in principle, immovable in
    // practice for them. Sideways it sits at the line's last point, in the same
    // few points of canvas the last point labels want, and one label naming the
    // series is worth more than one more number on a chart that already carries
    // its column totals.
    ...texts.filter((t) => /^combo-series-label-/.test(t.name ?? "")),
  ];
  // Measured once, not once per loser: `tightBox` measures the text, nothing
  // moves in this loop, and on a wide combo whose point labels all survive the
  // repeated measuring was most of the build (200 categories: 60ms, 15ms after).
  const otherBoxes = others.map(tightBox);
  for (const l of losers) {
    const lb = tightBox(l);
    if (otherBoxes.some((kb) => overlaps(lb, kb))) drop.add(l);
  }
  return drop;
}

/**
 * Axis tick numbers a point label has been drawn over. The tick numbers go.
 *
 * SCATTER AND BUBBLE ONLY, by the names involved. The placer that positions
 * point labels is given a band a line and a half TALLER than the plot, and that
 * extra strip is where the x tick numbers live. That was decided and measured:
 * confining the band to the plot takes the overlapping-text count for these two
 * kinds from 889 to 599 and drops 56 of 301 point labels on a chart as
 * comfortable as 480x300. The verdict was that a point's label is DATA and a
 * tick number is chrome, so the chrome yields.
 *
 * IT DID NOT ACTUALLY YIELD. Both were drawn, on top of each other — the one
 * overlap the frame gate allows by name, and 140 pairs across the sweep. A
 * number printed through another number is not chrome giving way; it is two
 * unreadable numbers where the decision called for one readable one. This is the
 * pass that carries out the verdict already reached.
 *
 * The tick numbers are dropped, never moved. Moving one puts it beside the wrong
 * gridline, which on an axis is the same class of lie a pie label beside the
 * wrong wedge would be.
 *
 * NOT bounded by "keep at least N ticks". A bound like that would have to keep a
 * number the reader cannot see, which is the state this pass exists to end — and
 * the gridlines stay whatever happens, so the axis keeps its structure. Where
 * every tick on an axis is covered, the chart was already telling the reader
 * nothing on that axis, and now it says so honestly.
 */
export function tickLabelsUnderPointLabels(nodes: SceneNode[]): Set<SceneNode> {
  const drop = new Set<SceneNode>();
  // `!!n.text` rather than `.trim()`, for the reason above: `text` is typed as a
  // string and arrives as a number from a pasted config.
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const points = texts.filter((t) => /^label-\d+$/.test(t.name ?? ""));
  if (!points.length) return drop;
  const boxes = points.map(tightBox);
  for (const t of texts) {
    if (t.name !== "x-axis" && t.name !== "y-axis") continue;
    const tb = tightBox(t);
    if (boxes.some((b) => overlaps(tb, b))) drop.add(t);
  }
  return drop;
}

/** The gap a label shifted against another keeps from it, in points. */
const AIR_GAP = 2;

/** The gap kept between two numbers standing at one height, in font sizes: about a space. */
export const SPACE = 0.4;

/**
 * The grand total, stepped sideways off a label it still sits on.
 *
 * It is a FIXED anchor above, so the movable column totals nudge around it —
 * but the last column's total is a movable label that cannot move: on a chart
 * whose last column is also the tallest, that total sits in the row at the very
 * top of the canvas, the grand total hangs in the same row at the right edge,
 * and nudging the total up leaves the canvas (12 columns at 480x300: "98" under
 * "675", 12.6 pt2 shared). The other way out is the grand total: it is one
 * number for the whole chart and reads from anywhere along that row, where a
 * column's total names the column beneath it.
 *
 * So, after the pass above has settled everything else, a grand total that is
 * still covering text moves left to the nearest place that covers none, and
 * stays where it is when there is none. A grand total on nothing is untouched.
 */
export function clearGrandTotal(nodes: SceneNode[]): void {
  const grand = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "grand-total");
  if (!grand) return;
  const others = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && n !== grand).map(tightBox);
  const own = tightBox(grand);
  const hit = others.filter((o) => overlaps(own, o));
  if (!hit.length) return;
  // Flush against the left edge of each label in the way, and of each label past it.
  const shifts = others.map((o) => own.x + own.w - (o.x - AIR_GAP)).filter((d) => d > 0 && own.x - d >= 0);
  shifts.sort((a, b) => a - b);
  const clear = shifts.find((d) => !others.some((o) => overlaps({ ...own, x: own.x - d }, o)));
  if (clear !== undefined) grand.x -= clear;
}

/**
 * The grand total over the column's total it would share a row with, where the title leaves room: nudged past it by
 * `resolveLabelCollisions`, the column's own total stood ABOVE it, and the grand total, next to the column, read as its.
 */
export function liftGrandTotal(nodes: SceneNode[], top: number): void {
  const grand = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "grand-total");
  if (!grand) return;
  const own = tightBox(grand);
  const under = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && /^total-/.test(n.name ?? ""));
  const hit = under.map(tightBox).filter((b) => overlaps(own, b));
  if (!hit.length) return;
  const dy = own.y + own.h - minOf(hit.map((b) => b.y)) + AIR_GAP;
  if (own.y - dy >= top) grand.y -= dy;
}

/**
 * A callout bubble, moved off the text it sits on.
 *
 * A bubble hovers 4.2 font sizes over its anchor, and the clamp that keeps it on
 * the canvas (decor `calloutNodes`) pushes it DOWN into whatever else is up there
 * when the anchor is the tallest mark: the column totals first (a 960x540 stack
 * of [100, 40, 20] covered the first column's "100"), and, once those were
 * cleared, a boxplot's median label, a treemap tile's name and a value line's
 * label. A mekko publishes no `valueToY`, so every bubble hangs on the plot's
 * ceiling, where its totals are, and a line's bubble lands on a neighbouring
 * point's label. Every one of those is a fixed label by now — the passes before
 * this one have settled — and the bubble is the only thing left that can give way.
 *
 * The bubble has room all round: it is a comment ABOUT its anchor and its tail
 * still points there from a little way off. The BOX is opaque, so it is the box,
 * not the sentence's ink, that must clear the text. One rule for every kind: the
 * whole bubble (box, text and the tail's start) takes the NEAREST spot, sideways
 * or up or down, where the box covers no label, its tail runs through none, it
 * stays on the canvas under the title, and it covers no more of the data marks
 * than it does now. A bubble over plain marks is allowed, so where no such spot
 * exists the nearest label-free one is taken, over marks or with its tail through a label (a mekko's
 * totals span the plot's ceiling, and below them is data); where there is none
 * at all, the spot covering least text, else the present one. A bubble covering
 * no label is not touched.
 *
 * The CAGR and difference arrows count too: the head and the start are kept clear like a label (the arrow seemed to
 * grow out of the comment), and the line between them is kept off where a spot within `reach` allows.
 */
export function clearCallouts(nodes: SceneNode[], canvasW: number, canvasH: number, top = 0): void {
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const marks = nodes.filter(isDataMark).map((n) => ({ x: n.x, y: n.y, w: n.w, h: n.h }));
  // Another callout is an obstacle by its BOX, which is opaque and wider than its sentence.
  const boxes = new Map<string, Box>();
  for (const n of nodes) if (n.kind === "rect" && n.name?.startsWith("callout-box-")) boxes.set(n.name, n);
  const obstacle = (t: TextNode): Box => {
    const box = boxes.get((t.name ?? "").replace("callout-text-", "callout-box-"));
    return box ? { x: box.x, y: box.y, w: box.w, h: box.h } : tightBox(t);
  };
  // The CAGR and difference arrows: both ends are opaque-bubble obstacles like a label, the line between is kept off where there is room.
  const arrows = arrowObstacles(nodes);
  const budget = { left: MAX_CHART_CALLOUT_TESTS };
  for (const text of texts) {
    const at = /^callout-text-(\d+)$/.exec(text.name ?? "");
    if (!at) continue;
    // `i`, as in decor.ts where these names are built: the name grammar classifies
    // the hole by that spelling.
    const i = at[1];
    const box = nodes.find((n) => n.kind === "rect" && n.name === `callout-box-${i}`);
    const tail = nodes.find((n) => n.kind === "line" && n.name === `callout-tail-${i}`);
    const mine: Box = box?.kind === "rect" ? { x: box.x, y: box.y, w: box.w, h: box.h } : { ...text };
    const others = [...texts.filter((t) => t !== text).map(obstacle), ...arrows.ends];
    const text0 = overlapArea(mine, others);
    // On the arrow's line alone, the bubble only moves to a spot that is clear in every way.
    const lineOnly = text0 <= 1;
    if (lineOnly && !arrows.lines.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, mine))) continue;
    const mark0 = overlapArea(mine, marks);
    const line = tail?.kind === "line" ? tail : undefined;
    const spot = nearestClearSpot(
      mine,
      line,
      others,
      marks,
      text0,
      mark0,
      canvasW,
      canvasH,
      top,
      arrows.lines,
      lineOnly,
      arrows.ends.length,
      budget,
    );
    if (!spot) continue;
    text.x += spot.dx;
    text.y += spot.dy;
    if (box?.kind === "rect") {
      box.x += spot.dx;
      box.y += spot.dy;
    }
    if (line) {
      line.x1 += spot.dx;
      line.y1 = tailStartY(mine.y + spot.dy, mine.h, line.y2);
    }
  }
}

/** The tail leaves the edge of the box that faces its anchor. */
const tailStartY = (boxY: number, boxH: number, anchorY: number) =>
  boxY + boxH / 2 > anchorY ? boxY + 1 : boxY + boxH - 1;

/** How far from its anchor a label may start and still be the one that sits over it, and the air left between a tail's end and that label. */
const TAIL_ANCHOR_REACH = 6;
const TAIL_END_GAP = 1.5;

/**
 * A callout's tail ends just short of the label that sits over its anchor.
 *
 * The tail runs to the top of its column, and on a stack, a cluster, a combo or a waterfall with totals the total
 * stands over that very point: the line was drawn straight through "74". `clearCallouts` lets the last `TAIL_TIP` of a
 * tail touch such a label so the bubble can stay beside its column, and the labels settle after the tail is made, so
 * the tail is shortened here, last, to where it meets the label: it still points at the column. A label the tail
 * crosses further from the anchor is not this one's business (`clearCallouts` keeps the tail off those).
 */
export function trimCalloutTails(nodes: SceneNode[]): void {
  let texts: { b: Box; lifted: number }[] | undefined;
  for (const tail of nodes) {
    if (tail.kind !== "line" || !/^callout-tail-\d+$/.test(tail.name ?? "")) continue;
    texts ??= nodes
      .filter((n): n is TextNode => n.kind === "text" && !!n.text && !/^callout-/.test(n.name ?? ""))
      // A column's number may stand a line higher, over a value line (`clearTotalsOfLevelLines`).
      .map((n) => ({ b: tightBox(n), lifted: /^(total|label)-/.test(n.name ?? "") ? n.fontSize * 1.5 : 0 }));
    const { x1, y1, x2, y2 } = tail;
    const len = Math.hypot(x2 - x1, y2 - y1);
    if (!(len > 0)) continue;
    let end = 1;
    for (const { b, lifted } of texts) {
      const near = {
        x: b.x - TAIL_ANCHOR_REACH,
        y: b.y - TAIL_ANCHOR_REACH,
        w: b.w + 2 * TAIL_ANCHOR_REACH,
        h: b.h + 2 * TAIL_ANCHOR_REACH + lifted,
      };
      if (x2 < near.x || x2 > near.x + near.w || y2 < near.y || y2 > near.y + near.h) continue;
      const t = segmentEntry(x1, y1, x2, y2, b);
      // A tail that starts inside the label has nothing in front of it to stop at.
      if (t !== null && t > 0) end = Math.min(end, t - TAIL_END_GAP / len);
    }
    if (end >= 1 || end <= 0) continue;
    tail.x2 = x1 + (x2 - x1) * end;
    tail.y2 = y1 + (y2 - y1) * end;
  }
}

/** The most obstacles whose edges are tried as places for a bubble, nearest first; the rest still count as in the way. */
const MAX_CALLOUT_EDGES = 48;
/** Air between a bubble's border and the label beside it: the text measure is an estimate, the box is opaque. */
const CALLOUT_GAP = 4;
/** The last stretch of a tail, at its anchor, which may touch the label that sits on the anchor. */
const TAIL_TIP = 3;
/** The most box-against-label tests one bubble's search may spend, so a crowded chart cannot stall it. */
const MAX_CALLOUT_TESTS = 1_500_000;
/** And the most all the bubbles of a chart may spend together: 256 callouts over 4096 categories froze the pane for 17 s. */
const MAX_CHART_CALLOUT_TESTS = 3_000_000;

/** Whether the segment (x1,y1)-(x2,y2) passes through `b`. */
export const segmentHitsBox = (x1: number, y1: number, x2: number, y2: number, b: Box): boolean =>
  segmentEntry(x1, y1, x2, y2, b) !== null;

/** Where along the segment (0 at its start, 1 at its end) it first enters `b`, or null when it misses it (Liang-Barsky). */
function segmentEntry(x1: number, y1: number, x2: number, y2: number, b: Box): number | null {
  let t0 = 0;
  let t1 = 1;
  const dx = x2 - x1;
  const dy = y2 - y1;
  for (const [p, q] of [
    [-dx, x1 - b.x],
    [dx, b.x + b.w - x1],
    [-dy, y1 - b.y],
    [dy, b.y + b.h - y1],
  ]) {
    if (p === 0) {
      if (q < 0) return null;
    } else {
      const r = q / p;
      if (p < 0) t0 = Math.max(t0, r);
      else t1 = Math.min(t1, r);
      if (t0 > t1) return null;
    }
  }
  return t0;
}

/**
 * Where a bubble should move, nearest first: a spot whose box covers no label, whose tail runs through
 * none either, and which covers no more of the data marks than now; failing that one that gives up the
 * marks, then the tail, then both; failing all of those the one covering least text; else nothing.
 *
 * THE BUBBLE STAYS BESIDE ITS ANCHOR: the better kinds of spot are looked for only within the bubble's own width and height of where
 * it was. Without that bound a Marimekko at 960x540 sent "Peak" to the far corner, 915 pt of tail across every column, because each
 * nearer spot had its tail graze a total. Farther out, the first label-free spot is taken as it is.
 */
function nearestClearSpot(
  mine: Box,
  tail: { x1: number; x2: number; y2: number } | undefined,
  others: Box[],
  marks: Box[],
  text0: number,
  mark0: number,
  canvasW: number,
  canvasH: number,
  top: number,
  lines: Seg[],
  lineOnly: boolean,
  endsN: number,
  budget: { left: number },
): { dx: number; dy: number } | undefined {
  const cx = mine.x + mine.w / 2;
  const cy = mine.y + mine.h / 2;
  const edgy = others
    .map((o) => ({ o, d: Math.hypot(o.x + o.w / 2 - cx, o.y + o.h / 2 - cy) }))
    .sort((p, q) => p.d - q.d)
    .slice(0, MAX_CALLOUT_EDGES)
    .map((p) => p.o);
  const dxs = [0, ...edgy.flatMap((o) => [o.x - CALLOUT_GAP - mine.w - mine.x, o.x + o.w + CALLOUT_GAP - mine.x])];
  const dys = [0, ...edgy.flatMap((o) => [o.y - CALLOUT_GAP - mine.h - mine.y, o.y + o.h + CALLOUT_GAP - mine.y])];
  const cands: { dx: number; dy: number; d: number }[] = [];
  const onCanvas = (dx: number, dy: number) =>
    !(mine.x + dx < 0 || mine.x + dx + mine.w > canvasW || mine.y + dy < top || mine.y + dy + mine.h > canvasH);
  const dyUnique = new Set(dys.map((v) => Math.round(v * 100) / 100));
  for (const dx of new Set(dxs.map((v) => Math.round(v * 100) / 100))) {
    for (const dy of dyUnique) {
      if ((!dx && !dy) || !onCanvas(dx, dy)) continue;
      cands.push({ dx, dy, d: Math.hypot(dx, dy) });
    }
    // Flush above and below the stretch of an arrow's line that runs under the bubble's width at this dx.
    for (const l of lines) {
      const x0 = mine.x + dx;
      const lo = Math.max(x0, Math.min(l.x1, l.x2));
      const hi = Math.min(x0 + mine.w, Math.max(l.x1, l.x2));
      if (lo > hi) continue;
      const yAt = (x: number) => (l.x1 === l.x2 ? l.y1 : l.y1 + ((l.y2 - l.y1) * (x - l.x1)) / (l.x2 - l.x1));
      const ys = l.x1 === l.x2 ? [l.y1, l.y2] : [yAt(lo), yAt(hi)];
      for (const dy of [
        Math.min(ys[0], ys[1]) - CALLOUT_GAP - mine.h - mine.y,
        Math.max(ys[0], ys[1]) + CALLOUT_GAP - mine.y,
      ]) {
        if (onCanvas(dx, dy)) cands.push({ dx, dy: Math.round(dy * 100) / 100, d: Math.hypot(dx, dy) });
      }
    }
  }
  cands.sort((p, q) => p.d - q.d);
  const tailHits = (dx: number, dy: number): boolean => {
    if (!tail) return false;
    const x1 = tail.x1 + dx;
    const y1 = tailStartY(mine.y + dy, mine.h, tail.y2);
    const len = Math.hypot(tail.x2 - x1, tail.y2 - y1);
    if (len <= TAIL_TIP) return false;
    const k = (len - TAIL_TIP) / len;
    // An arrow's start stands right over its column, so a tail to that column cannot avoid it: only labels count.
    // A label standing on the anchor is the one `trimCalloutTails` stops the tail at, so it is not in the way either.
    const onAnchor = (o: Box) =>
      Math.abs(tail.x2 - Math.max(o.x, Math.min(tail.x2, o.x + o.w))) <= TAIL_ANCHOR_REACH &&
      Math.abs(tail.y2 - Math.max(o.y, Math.min(tail.y2, o.y + o.h))) <= TAIL_ANCHOR_REACH;
    return others
      .slice(0, others.length - endsN)
      .some((o) => !onAnchor(o) && segmentHitsBox(x1, y1, x1 + (tail.x2 - x1) * k, y1 + (tail.y2 - y1) * k, o));
  };
  const reach = mine.w + mine.h;
  const most = Math.max(0, budget.left - MAX_CALLOUT_TESTS);
  let clear: { dx: number; dy: number; tier: number } | undefined;
  let least: { dx: number; dy: number; text: number; mark: number } | undefined;
  for (const c of cands) {
    if ((clear && c.d > reach) || (budget.left -= others.length + marks.length) < most) break;
    const moved = { ...mine, x: mine.x + c.dx, y: mine.y + c.dy };
    const mark = overlapArea(moved, marks);
    const text = overlapArea(moved, others);
    if (text <= 0) {
      const onLine = lines.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, moved));
      const tier = (tailHits(c.dx, c.dy) ? 2 : 0) + (mark > mark0 + 0.5 ? 1 : 0) + (onLine ? 1 : 0);
      if (lineOnly) {
        if (tier === 0 && c.d <= reach) return c;
        continue;
      }
      if (tier === 0 || c.d > reach) return c;
      // Nearest first, so the earlier of two equal spots stays.
      if (!clear || tier < clear.tier) clear = { dx: c.dx, dy: c.dy, tier };
    } else if (
      !lineOnly &&
      mark <= mark0 + 0.5 &&
      text < text0 &&
      (!least || text + mark < least.text + least.mark - 0.5)
    ) {
      least = { ...c, text, mark };
    }
  }
  return clear ?? (lineOnly ? undefined : least);
}

interface Seg {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

/** The CAGR and difference arrows as a bubble sees them: a small box at each end (the head's full size) and the line itself. */
function arrowObstacles(nodes: SceneNode[]): { ends: Box[]; lines: Seg[] } {
  const ends: Box[] = [];
  const lines: Seg[] = [];
  for (const n of nodes) {
    if (n.kind === "line" && (n.name === "cagr-line" || n.name === "diff-line")) {
      lines.push({ x1: n.x1, y1: n.y1, x2: n.x2, y2: n.y2 });
      ends.push({ x: n.x1 - 3, y: n.y1 - 3, w: 6, h: 6 });
    } else if (n.kind === "arrowhead" && (n.name === "cagr-head" || n.name === "diff-head")) {
      ends.push({ x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size });
    }
  }
  return { ends, lines };
}

/** A filled mark the data is drawn with — not a band, a bubble or a legend chip. */
export function isDataMark(n: SceneNode): n is Extract<SceneNode, { kind: "rect" }> {
  return n.kind === "rect" && !/^(band|callout-box|legend|plot|bg|background)/.test(n.name ?? "") && n.w > 0 && n.h > 0;
}

/** The area `a` shares with `others`, summed. */
function overlapArea(a: Box, others: Box[]): number {
  let area = 0;
  for (const o of others) {
    const w = Math.min(a.x + a.w, o.x + o.w) - Math.max(a.x, o.x);
    const h = Math.min(a.y + a.h, o.y + o.h) - Math.max(a.y, o.y);
    if (w > 0 && h > 0) area += w * h;
  }
  return area;
}

/**
 * HOW MANY SETTLED BOXES MAY TOUCH A LABEL'S SEARCH AREA BEFORE `climbIntoGap` STOPS LOOKING FOR A GAP.
 *
 * The search tries a spot beside every one of them and tests each spot against the same neighbourhood, so a
 * label's work is the square of its neighbours and the pass over a crowd of them the cube: a 4096 x 16 line
 * chart whose values were +-1e300 piled tens of thousands of labels on one spot and took 274 s, where the same
 * chart with values that fit takes a second or two. A real chart puts a handful of labels in a neighbourhood;
 * a label with more than this ON ITS SEARCH AREA has no gap to find, and the search says so, which is the answer
 * it already gives when none is clear.
 *
 * What is counted is the boxes that INTERSECT the search area, each once. It used to be every box the spatial
 * hash handed back, which is every resident of the cells the area touches (a box spanning several cells once per
 * cell), and the cells are as wide as the widest box, usually the title: an ordinary 20 x 3 stacked chart tripped
 * the bound and lost the gap beside its title. Over 28,500 charts the most that touched one area was 50.
 */
const MAX_GAP_NEIGHBOURS = 64;

/**
 * HOW MANY BOXES `climbIntoGap` MAY BE HANDED BY THE HASH, touching the area or not, before it gives up.
 *
 * The bound above is on what the label could search among; this one is on what the hash returns on the way,
 * which is every resident of the cells the area touches, and a cell sized by one very wide box holds the whole
 * chart. No chart reaches it: the most any one search was handed over those 28,500 charts (up to 80 categories
 * x 10 series, 320 x 200 to 960 x 540) was 780.
 */
const MAX_GAP_VISITED = 4096;

/**
 * A free spot ABOVE a label's starting point that the fixed climb stepped over.
 *
 * The climb moves 0.55 em at a time, which is blind to a gap narrower than a
 * step plus the label: a small-multiples panel with a shared scale puts its
 * columns' totals at the top of the plot, and the panel's own title sits above
 * them with a gap 13 pt tall. The mean line's label (11.9 pt) fits it exactly,
 * but the steps land on the total, then across the title, then off the canvas,
 * and the label was left on the total in every panel (46.5 pt2).
 *
 * So after the stepped climb has failed, try the places a label could stop
 * against what is already settled — flush below each obstacle above it, flush
 * above each one beside it — nearest first, within `reach` of where it started.
 * Sets `node.y` and returns true when one is clear and on the canvas.
 */
function climbIntoGap(node: TextNode, startY: number, reach: number, settled: BoxHash<Box>): boolean {
  node.y = startY;
  const home = tightBox(node);
  const lift = home.y - node.y;
  const query = { x: home.x, y: Math.max(0, home.y - reach - home.h), w: home.w, h: reach + home.h * 2 };
  const near: Box[] = [];
  const seen = new Set<Box>();
  let touching = 0;
  let visited = 0;
  const crowded = settled.nearby(query, (s) => {
    if (++visited > MAX_GAP_VISITED) return true;
    if (seen.has(s)) return false;
    seen.add(s);
    near.push(s);
    if (overlaps(query, s)) touching++;
    return touching > MAX_GAP_NEIGHBOURS;
  });
  // Past either bound the label has piled onto a spot with no gap worth searching for: the same answer as finding none.
  if (crowded) return false;
  const tops = [0, ...near.flatMap((o) => [o.y - home.h - AIR, o.y + o.h + AIR])]
    .filter((t) => t >= 0 && t <= home.y && home.y - t <= reach)
    .sort((a, b) => b - a);
  for (const top of tops) {
    const cand = { ...home, y: top };
    if (settled.some(cand, (s) => overlaps(cand, s))) continue;
    node.y = top - lift;
    return true;
  }
  return false;
}

/**
 * A column total or a line's point label, moved off the error whisker or the Target tick it stands over.
 *
 * The whisker and the tick are drawn after the layout, at the value their column stands at, and a total or a point
 * label stands there too, so the stem ran through the number ("85" read struck out). The label goes ABOVE the
 * whisker's upper cap or the tick (beyond it, sideways), the place a reader looks for it; where that would leave the
 * canvas or meet the title (`top`), it stands BESIDE it instead. A tick belongs to no series, so every label it
 * strikes is lifted, not only the first line's. Before the collision pass, so a lifted label settles against the rest.
 */
export function clearWhiskers(
  nodes: SceneNode[],
  labelOwner: "first" | "last" | null,
  horizontal: boolean,
  canvasW: number,
  top: number,
): void {
  const { whiskers, ticks } = whiskerParts(nodes);
  if (!whiskers.size) return;
  // Only the labels that stand on their whisker move, and only they are counted: a long chart has thousands more.
  const struck = whiskerLabels(nodes, whiskers, labelOwner, horizontal)
    .filter(({ node, c }) => {
      const box = tightBox(node);
      return whiskers.get(c)?.some((p) => overlaps(box, p));
    })
    .map((e) => ({ ...e, owner: e.owner || !!ticks.get(e.c)?.some((p) => overlaps(tightBox(e.node), p)) }));
  if (!struck.length) return;
  placeStruck(struck, whiskers, ticks, horizontal, canvasW, top, new TextIndex(nodes, [...whiskers.values()].flat()));
}

/**
 * Each struck label moved: the whisker's own first, so what steps aside afterwards sees where they ended up. A free
 * spot is asked for before one that is not is taken.
 */
function placeStruck(
  struck: { node: TextNode; c: string; owner: boolean }[],
  whiskers: Map<string, Box[]>,
  ticks: Map<string, Box[]>,
  horizontal: boolean,
  canvasW: number,
  top: number,
  texts: TextIndex,
): void {
  for (const own of [true, false]) {
    for (const { node, c, owner } of struck) {
      if (owner !== own) continue;
      const w = whiskers.get(c);
      const box = tightBox(node);
      if (!w || !w.some((p) => overlaps(box, p))) continue;
      const bars = w.filter((p) => !ticks.get(c)?.includes(p));
      // Past the cap, and past a target's tick only where the tick would strike the number there.
      const pastCap = unionOf(bars.length ? bars : w);
      const there = horizontal
        ? { ...box, x: pastCap.x + pastCap.w + AIR_GAP + 2 }
        : { ...box, y: pastCap.y - AIR_GAP - box.h };
      const reach = w.some((p) => overlaps(there, p)) ? unionOf(w) : pastCap;
      // Beside only what stands at the label's own height: a wide tick further down would push it to the next point's number.
      const level = unionOf(
        w.filter((p) =>
          horizontal ? p.x < box.x + box.w && box.x < p.x + p.w : p.y < box.y + box.h && box.y < p.y + p.h,
        ),
      );
      if (owner && !horizontal) {
        const lifted = reach.y - AIR_GAP - box.h;
        const free = (y: number) => y >= top && y >= 0 && !texts.hitsAnother({ ...box, y }, node);
        // Right above the cap, else beside the whisker. Never higher: past another line's label the number would read as
        // that line's. With neither spot free it goes above the cap all the same.
        if (!free(lifted) && stepBeside(node, box, level, horizontal, canvasW, false, texts)) {
          texts.moved(node);
          continue;
        }
        if (lifted >= top && lifted >= 0) {
          node.y += lifted - box.y;
          texts.moved(node);
          continue;
        }
      }
      if (owner && horizontal) {
        // Beyond the upper cap, along the value axis, else beside the whisker, by the same rule; left alone off the canvas.
        const to = reach.x + reach.w + AIR_GAP + 2;
        const fits = to + box.w <= canvasW;
        if (fits && !texts.hitsAnother({ ...box, x: to }, node)) node.x += to - box.x;
        else if (!stepBeside(node, box, level, horizontal, canvasW, false, texts) && fits) node.x += to - box.x;
        texts.moved(node);
        continue;
      }
      // A label that only the whisker strikes stands beside the whisker, not out past the tick's far end.
      stepBeside(node, box, bars.length ? unionOf(bars) : level, horizontal, canvasW, owner, texts);
      texts.moved(node);
    }
  }
}

/** How far, in font sizes, a column total may be lifted off a combo's line and still read as its column's: further where the line runs through its digits. */
const MAX_LINE_LIFT = 3;
const MAX_LIFT_OFF_DIGITS = 4;
/** The same sideways: the total stays on its bar's own row, so it may go further, past the line's number too. */
const MAX_LINE_SHIFT = 6;

/** What a combo's total must not stand on: a segment of the line (`seg`), a marker, or the line's own number. */
interface LinePart {
  box: Box;
  seg?: { x1: number; y1: number; x2: number; y2: number };
}

/** The highest point of `p` over the strip `x0..x1`, in the coordinates the scene is drawn in. */
function topOver(p: LinePart, x0: number, x1: number): number {
  const s = p.seg;
  if (!s || s.x1 === s.x2) return p.box.y;
  const at = (x: number) => s.y1 + ((s.y2 - s.y1) * (x - s.x1)) / (s.x2 - s.x1);
  const lo = Math.max(x0, Math.min(s.x1, s.x2));
  const hi = Math.min(x1, Math.max(s.x1, s.x2));
  return Math.min(at(lo), at(hi));
}

/**
 * A combo's column total lifted over the line that runs through it.
 *
 * The line (usually on the secondary axis) is drawn at its own scale, so it crosses the band where a column's
 * total stands, and its stroke and markers ran through the number. The total goes ABOVE the line, and above the
 * line's own number at that category, so it still reads as the column's by its bold type and by standing near the
 * column. Where that is more than `MAX_LINE_LIFT` font sizes off the column, or would meet the title or the legend, it
 * stays: beside a short title it may stand as high as the title does. Before the collision pass, so what steps aside afterwards sees where it ended up.
 *
 * Sideways (`right`, the frame's right edge, is given) the totals stand beside their bars and the line crosses
 * them across the page, so "above" is "to the right of": every box is turned into the upright picture
 * (`x, y` -> `y, -x`, so that moving right is moving up), solved there, and the move turned back.
 */
export function clearComboLines(nodes: SceneNode[], right?: number): void {
  const side = right !== undefined;
  const turn = (b: Box): Box => (side ? { x: b.y, y: -(b.x + b.w), w: b.h, h: b.w } : b);
  const turnSeg = (g: { x1: number; y1: number; x2: number; y2: number }) =>
    side ? { x1: g.y1, y1: -g.x1, x2: g.y2, y2: -g.x2 } : g;
  const limit = side ? -right : 0;
  const totals: TextNode[] = [];
  const parts: LinePart[] = [];
  let drawn = false;
  for (const n of nodes) {
    if (n.kind === "text") {
      if (!n.text) continue;
      if (/^total-/.test(n.name ?? "")) totals.push(n);
      else if (/^combo-label-/.test(n.name ?? "") || (!side && /^(title|subtitle|legend)/.test(n.name ?? "")))
        parts.push({ box: turn(tightBox(n)) });
    } else if (n.kind === "line" && /^combo-line-/.test(n.name ?? "")) {
      const seg = turnSeg({ x1: n.x1, y1: n.y1, x2: n.x2, y2: n.y2 });
      parts.push({
        box: turn({
          x: Math.min(n.x1, n.x2),
          y: Math.min(n.y1, n.y2),
          w: Math.abs(n.x2 - n.x1),
          h: Math.abs(n.y2 - n.y1),
        }),
        seg,
      });
      drawn = true;
    } else if (n.kind === "rect" && /^combo-marker-/.test(n.name ?? "")) {
      parts.push({ box: turn({ x: n.x, y: n.y, w: n.w, h: n.h }) });
      drawn = true;
    }
  }
  if (!totals.length || !drawn) return;
  const hash = new BoxHash<LinePart>(
    gridCellRobust([...totals.map((t) => turn(tightBox(t))), ...parts.map((p) => p.box)]),
  );
  for (const p of parts) hash.insert(p.box, p);
  const hits = (b: Box, p: LinePart) =>
    p.seg ? segmentHitsBox(p.seg.x1, p.seg.y1, p.seg.x2, p.seg.y2, b) : overlaps(b, p.box);
  for (const node of totals) {
    const home = turn(tightBox(node));
    const digits = { ...home, y: home.y + home.h * 0.2, h: home.h * 0.6 };
    const lift = hash.some(digits, (p) => hits(digits, p)) ? MAX_LIFT_OFF_DIGITS : MAX_LINE_LIFT;
    const floor = Math.max(limit, side ? -Infinity : 0, home.y - (side ? MAX_LINE_SHIFT : lift) * node.fontSize);
    // Sideways the line's number stands in the total's row: a space between them where there is room for one, else `AIR_GAP`.
    for (const pad of side ? [node.fontSize * SPACE, AIR_GAP] : [0]) {
      // The foot of the box, which is the side of the line's number in the turned picture, reaches `pad` further: a hair
      // less, or a total that has just been moved `pad` away still counts as touching when the sum rounds up.
      const at = (y: number) => ({ ...home, y, h: home.h + Math.max(0, pad - 0.01) });
      let y = home.y;
      for (let step = 0; step < 16 && y >= floor; step++) {
        const cand = at(y);
        let over = Infinity;
        hash.some(cand, (p) => {
          if (hits(cand, p)) over = Math.min(over, topOver(p, cand.x, cand.x + cand.w));
          return false;
        });
        if (over === Infinity) break;
        y = over - (pad || AIR_GAP) - home.h;
      }
      // Struck at the start, and a clear spot inside the reach found.
      if (y < home.y && y >= floor) {
        const cand = at(y);
        if (!hash.some(cand, (p) => hits(cand, p))) {
          if (side) node.x -= y - home.y;
          else node.y += y - home.y;
          break;
        }
      }
    }
  }
}

/**
 * Where every text of the scene stands, and every whisker, asked by place: 40,000 point labels compared pair by pair
 * took minutes. A label that moves is entered again; its old entry stays in the grid and no longer counts.
 */
class TextIndex {
  private readonly grid: BoxHash<{ node: TextNode; box: Box }>;
  private readonly bars: BoxHash<Box>;
  private readonly strokes: BoxHash<LineNode>;
  private readonly now = new Map<TextNode, Box>();

  constructor(nodes: SceneNode[], whiskers: Box[]) {
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    this.grid = new BoxHash(gridCellRobust(texts.map(tightBox)));
    for (const t of texts) this.moved(t);
    this.bars = new BoxHash(gridCellRobust(whiskers));
    for (const w of whiskers) this.bars.insert(w, w);
    const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^line-/.test(n.name ?? ""));
    const boxOf = (l: LineNode) => ({
      x: Math.min(l.x1, l.x2),
      y: Math.min(l.y1, l.y2),
      w: Math.abs(l.x2 - l.x1),
      h: Math.abs(l.y2 - l.y1),
    });
    this.strokes = new BoxHash(gridCellRobust(lines.map(boxOf)));
    for (const l of lines) this.strokes.insert(boxOf(l), l);
  }

  /** Does a chart's line run through `b`? */
  struck(b: Box): boolean {
    return this.strokes.some(b, (l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, b));
  }

  moved(node: TextNode): void {
    const box = tightBox(node);
    this.now.set(node, box);
    this.grid.insert(box, { node, box });
  }

  /** Does another label stand so close to `b` along the line of text that the two read as one? */
  crowded(b: Box, self: TextNode): boolean {
    const air = { ...b, x: b.x - self.fontSize * SPACE, w: b.w + 2 * self.fontSize * SPACE };
    return this.grid.some(air, (e) => e.node !== self && this.now.get(e.node) === e.box && overlaps(air, e.box));
  }

  /** Does `b` meet another label, or any whisker? */
  hitsAnother(b: Box, self: TextNode): boolean {
    return (
      this.grid.some(b, (e) => e.node !== self && this.now.get(e.node) === e.box && overlaps(b, e.box)) ||
      this.bars.some(b, (w) => overlaps(b, w))
    );
  }
}

type LineNode = Extract<SceneNode, { kind: "line" }>;

/** Each whisker's stem and caps, and each Target tick, as thin boxes by category; `ticks` holds the ticks alone. */
function whiskerParts(nodes: SceneNode[]): { whiskers: Map<string, Box[]>; ticks: Map<string, Box[]> } {
  const parts = new Map<string, Box[]>();
  const ticks = new Map<string, Box[]>();
  for (const n of nodes) {
    const m = n.kind === "line" ? /^(?:error-(?:cap-(?:hi|lo)-)?|target-)(\d+)$/.exec(n.name ?? "") : null;
    if (!m || n.kind !== "line") continue;
    const l: LineNode = n;
    const x = Math.min(l.x1, l.x2);
    const y = Math.min(l.y1, l.y2);
    if (l.name?.startsWith("target-")) {
      const pad = (l.strokeWidth ?? 1) / 2;
      const tick = { x: x - pad, y: y - pad, w: Math.abs(l.x2 - l.x1) + 2 * pad, h: Math.abs(l.y2 - l.y1) + 2 * pad };
      parts.set(m[1], [...(parts.get(m[1]) ?? []), tick]);
      ticks.set(m[1], [tick]);
      continue;
    }
    const isStem = /^error-\d+$/.test(l.name ?? "");
    // The stem is padded across only; a cap is a line of no length one way, so it gets a point's worth.
    const pad = isStem ? 1 : 0.5;
    const box = isStem
      ? { x: x - pad, y, w: Math.abs(l.x2 - l.x1) + 2 * pad, h: Math.abs(l.y2 - l.y1) }
      : { x, y: y - pad, w: Math.abs(l.x2 - l.x1), h: Math.abs(l.y2 - l.y1) + 2 * pad };
    parts.set(m[1], [...(parts.get(m[1]) ?? []), box]);
  }
  return { whiskers: parts, ticks };
}

const unionOf = (boxes: Box[]): Box => {
  const x0 = minOf(boxes.map((b) => b.x));
  const y0 = minOf(boxes.map((b) => b.y));
  const x1 = maxOf(boxes.map((b) => b.x + b.w));
  const y1 = maxOf(boxes.map((b) => b.y + b.h));
  return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
};

/**
 * The totals and point labels a whisker may stand over, each marked with whether the whisker is its own: the
 * whisker stands on one series (a line's first, an area's top) and one stack's column, and only that label is lifted
 * above its cap. A clustered-stacked total belongs to the stack nearest the whisker across the category.
 */
function whiskerLabels(
  nodes: SceneNode[],
  whiskers: Map<string, Box[]>,
  labelOwner: "first" | "last" | null,
  horizontal: boolean,
): { node: TextNode; c: string; owner: boolean }[] {
  const out: { node: TextNode; c: string; owner: boolean }[] = [];
  const stackTotals = new Map<string, { node: TextNode; d: number }[]>();
  const topSeries = new Map<string, number>();
  for (const n of nodes) {
    if (n.kind !== "text" || !n.text) continue;
    const t = /^total-(\d+)(-s\d+)?$/.exec(n.name ?? "");
    const l = labelOwner ? /^label-(\d+)-(\d+)$/.exec(n.name ?? "") : null;
    if (t && whiskers.has(t[1])) {
      if (!t[2]) {
        out.push({ node: n, c: t[1], owner: true });
        continue;
      }
      const b = tightBox(n);
      const at = unionOf(whiskers.get(t[1])!);
      const d = horizontal ? Math.abs(b.y + b.h / 2 - (at.y + at.h / 2)) : Math.abs(b.x + b.w / 2 - (at.x + at.w / 2));
      stackTotals.set(t[1], [...(stackTotals.get(t[1]) ?? []), { node: n, d }]);
    } else if (l && whiskers.has(l[2])) {
      topSeries.set(l[2], Math.max(topSeries.get(l[2]) ?? 0, Number(l[1])));
      out.push({ node: n, c: l[2], owner: labelOwner === "first" ? l[1] === "0" : false });
    }
  }
  for (const [c, list] of stackTotals) {
    const nearest = minOf(list.map((e) => e.d));
    let taken = false;
    for (const e of list) {
      const own: boolean = !taken && e.d === nearest;
      if (own) taken = true;
      out.push({ node: e.node, c, owner: own });
    }
  }
  if (labelOwner === "last")
    for (const e of out) {
      const m = /^label-(\d+)-/.exec(e.node.name ?? "");
      if (m) e.owner = Number(m[1]) === topSeries.get(e.c);
    }
  return out;
}

/**
 * A label beside the whisker: right or left of it upright, above or below it sideways, whichever is on the canvas and
 * clear of every other label, off the chart's own lines first. The whisker's own label takes the first one on the canvas when none is clear, as it
 * always did; another's is left where it is.
 */
function stepBeside(
  n: TextNode,
  box: Box,
  reach: Box,
  horizontal: boolean,
  canvasW: number,
  owner: boolean,
  texts: TextIndex,
): boolean {
  // Close by first, then a little further out where the first spots touch a neighbour.
  const cands = [2, 8, 14].flatMap((gap) =>
    horizontal
      ? [reach.y - gap - box.h, reach.y + reach.h + gap].map((y) => ({ x: box.x, y, w: box.w, h: box.h }))
      : [reach.x + reach.w + gap, reach.x - gap - box.w].map((x) => ({ x, y: box.y, w: box.w, h: box.h })),
  );
  const onCanvas = cands.filter((b) => b.x >= 0 && b.y >= 0 && b.x + b.w <= canvasW);
  const clear = onCanvas.filter((b) => !texts.hitsAnother(b, n));
  const apart = clear.filter((b) => !texts.crowded(b, n));
  const free = [...apart, ...clear].find((b) => !texts.struck(b)) ?? apart[0] ?? clear[0];
  const to = free ?? (owner ? onCanvas[0] : undefined);
  if (!to) return false;
  n.x += to.x - box.x;
  n.y += to.y - box.y;
  return true;
}

/**
 * A column total a value line (the mean, a target) or a difference arrow's dotted level crosses is read through the line. It moves up to stand just over
 * the line when that place is clear of other text and on the canvas, and stays where it is when there is none. It never
 * lands on a line, arrowhead or box it does not already touch where it stands. A value's own number (in a segment, at a
 * waterfall's bar, at a line's point) steps over or under the line, whichever is nearer; one inside its bar stays inside it.
 * The grand total is no such text: it gives way after this (`liftGrandTotal`, `clearGrandTotal`).
 */
export function clearTotalsOfLevelLines(nodes: SceneNode[]): void {
  const lines = nodes.filter(
    (n): n is LineNode =>
      n.kind === "line" && /^(value-line-\d+|diff-level(-to)?)$/.test(n.name ?? "") && n.y1 === n.y2,
  );
  if (!lines.length) return;
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && n.name !== "grand-total");
  const boxes = texts.map(tightBox);
  const hash = new BoxHash<{ node: TextNode; box: Box }>(gridCellRobust(boxes));
  texts.forEach((t, i) => hash.insert(boxes[i], { node: t, box: boxes[i] }));
  const shapes = nodes.flatMap((n) => {
    if (n.kind === "line")
      return [
        {
          box: { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) },
          hits: (b: Box) => segmentHitsBox(n.x1, n.y1, n.x2, n.y2, b),
        },
      ];
    if (n.kind === "arrowhead")
      return [
        {
          box: { x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size },
          hits: (b: Box) => overlaps(b, { x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size }),
        },
      ];
    if (n.kind === "rect")
      return [
        { box: { x: n.x, y: n.y, w: n.w, h: n.h }, hits: (b: Box) => overlaps(b, { x: n.x, y: n.y, w: n.w, h: n.h }) },
      ];
    return [];
  });
  const shapeHash = new BoxHash<(typeof shapes)[number]>(gridCellRobust(shapes.map((x) => x.box)));
  for (const x of shapes) shapeHash.insert(x.box, x);
  const bars = new Map(
    nodes.flatMap((n) =>
      n.kind === "rect" && /^(seg|bar)-/.test(n.name ?? "") ? [[n.name!.slice(4), n] as const] : [],
    ),
  );
  for (const t of texts) {
    const own = /^label-(\d.*)$/.exec(t.name ?? "")?.[1];
    if (!own && !/^total-\d+$/.test(t.name ?? "")) continue;
    const box = tightBox(t);
    const bar = own ? bars.get(own) : undefined;
    const seg = bar && box.y >= bar.y && box.y + box.h <= bar.y + bar.h ? bar : undefined;
    const line = lines.find((l) => l.y1 > box.y && l.y1 < box.y + box.h && l.x1 < box.x + box.w && l.x2 > box.x);
    if (!line) continue;
    // Two points clear of the line, or one where a bar has no room for two.
    const steps = [2, 1].flatMap((gap) => {
      const over = line.y1 - gap - (box.y + box.h);
      const under = line.y1 + gap - box.y;
      return own ? [over, under].sort((p, q) => Math.abs(p) - Math.abs(q)) : [over];
    });
    const dy = steps.find((step) => {
      const moved = { ...box, y: box.y + step };
      if (seg ? moved.y < seg.y || moved.y + moved.h > seg.y + seg.h : moved.y < 0) return false;
      // Clear air of 0.6 em either side, so it never reads as one line with the text beside it ("Ø 92 74").
      const air = { ...moved, x: moved.x - t.fontSize * 0.6, w: moved.w + t.fontSize * 1.2 };
      if (hash.some(air, (o) => o.node !== t && overlaps(air, o.box))) return false;
      const padded = { x: moved.x - 2, y: moved.y - 2, w: moved.w + 4, h: moved.h + 4 };
      return !shapeHash.some(padded, (x) => x.hits(padded) && !x.hits(box));
    });
    if (dy === undefined) continue;
    t.y += dy;
    const at = { ...box, y: box.y + dy };
    hash.insert(at, { node: t, box: at });
  }
}
