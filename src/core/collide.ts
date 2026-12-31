import type { RectNode, SceneNode, TextNode } from "./scene";
import { extraLinesHeight, lineCount, textWidth } from "./scene";
import { maxOf, minOf } from "./agg";
import { BoxHash, gridCellFor, gridCellRobust, gridCellsRobust } from "./grid";
import { MIN_LABEL_FS } from "./layout/frame";

/**
 * Global label de-collision pass: after layout + decorations, outside labels (totals, difference/value-line labels, series
 * labels) are nudged upward (a point's number, or a difference caption, also downward) until they clear every other label's
 * tight box. Inside-segment and axis labels stay fixed: they own their space.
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
  // The column series' names and the combo LINE's name share one gutter, so they share one rank. In separate tiers the line's
  // name settles against names already fixed, can only move UP, and climbs past the others, so the gutter reads in the wrong
  // order. The order holds WITHIN a rank only: same rank, sorted bottom-up, each nudge moves a label away from the one beneath
  // it, so two of them can never cross.
  /^(?:combo-)?series-label-/,
  /^diff-label$/,
  // The combo line's point labels, LAST so they are the ones that move: the column's value label is anchored to the bar it
  // sits on, where the line's label is a floater above a point.
  /^combo-label-/,
];

/**
 * Labels that may be flipped BELOW their mark when there is no room above.
 *
 * The nudge only goes up because, of two labels naming different things, pushing one down crosses the one beneath it and
 * they end up naming each other's marks. That does not apply to a label anchored to a single POINT: below its point is as
 * true as above it. Restricted to this list rather than opened to every movable label, because a series label really can be
 * reordered by moving down.
 */
const FLIPPABLE = [/^combo-label-/];

/**
 * The furthest a label anchored to a single mark may be nudged, in multiples of
 * its own font size. Past this it is restored to where the layout put it, and
 * `unplaceableComboLabels` decides whether it survives at all.
 */
const MAX_ANCHORED_TRAVEL = 2;

/**
 * The farthest `resolveLabelCollisions` climbs a label that is not anchored to a single mark: ten upward steps of 0.55 em,
 * in multiples of its own size (a series name is first stacked over the one under it, `stackAbove`). A placer meant to do at least as well for series names must be allowed the same.
 */
export const MAX_NUDGE_TRAVEL = 5.5;

/**
 * Flippable labels whose bound BELOW is measured from their mark: a combo's point
 * labels, which hang just above a marker they name.
 */
const POINT_LABEL = /^combo-label-/;

/**
 * Labels that may step DOWN when the climb is blocked or spent, though they are not anchored to a single point: the
 * difference caption. It reads to the right of an arrow and says the same from a little lower, so `MAX_LOWER` font sizes of
 * travel is nothing the arrow cannot carry. It needs this where the arrow is not drawn at all (a mekko, a 100% stack: no value
 * axis) and the caption stands on the plot ceiling, in the row of the column totals, with the top of the canvas over its head.
 *
 * Not FLIPPABLE: that list also caps the CLIMB at two font sizes, and this caption is free to climb the full 5.5.
 */
const LOWERABLE = [/^diff-label$/];

/** The farthest a LOWERABLE label may step down from where the layout put it, in font sizes. */
const MAX_LOWER = 2;

const canFlip = (name: string | undefined) => !!name && FLIPPABLE.some((re) => re.test(name));
const canLower = (name: string | undefined) => !!name && LOWERABLE.some((re) => re.test(name));

/**
 * Text that finds its own place over a finished chart, a band's name and a callout: no number goes for it, and none
 * that names a mark moves for it, or it would have left its mark before the bubble was asked to step aside
 * (`clearCallouts`). A series name, a line's label and the difference caption do keep off a callout.
 */
const OVER_THE_DATA = /^(?:band-label|callout-text)-/;
const KEEPS_OFF_CALLOUTS = /^(?:series-label|combo-series-label|value-line-label|diff-label)/;

const movableRank = (name: string | undefined): number => {
  if (!name) return -1;
  return MOVABLE.findIndex((re) => re.test(name));
};

/** Actual painted extent of a text node, given its alignment: every line it draws, also past its box, as the renderers draw it, and its swatch. */
export function tightBox(n: TextNode): Box {
  const w = Math.min(n.w, textWidth(n.text, n.fontSize, n.bold));
  const h = Math.min(n.h, n.fontSize * 1.25) + extraLinesHeight(lineCount(n.text), n.fontSize);
  const x = n.align === "left" ? n.x : n.align === "right" ? n.x + n.w - w : n.x + (n.w - w) / 2;
  const y = n.valign === "top" ? n.y : n.valign === "bottom" ? n.y + n.h - h : n.y + (n.h - h) / 2;
  return n.swatch ? { x: x - n.fontSize, y, w: w + n.fontSize, h } : { x, y, w, h };
}

/** Boxes that only touch do not overlap, also where the sums that placed them are a rounding error apart. */
const TOUCH = 1e-6;

export const overlaps = (a: Box, b: Box) =>
  a.x < b.x + b.w - TOUCH && a.x + a.w > b.x + TOUCH && a.y < b.y + b.h - TOUCH && a.y + a.h > b.y + TOUCH;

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

/** The settled boxes as a name that can stand elsewhere sees them: with every callout's sentence among them. */
function withCallouts(nodes: SceneNode[], fixed: Box[], cellW: number, cellH: number): BoxHash<Box> {
  const hash = new BoxHash<Box>(cellW, cellH);
  const callouts = nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && /^callout-text-/.test(n.name ?? ""),
  );
  for (const b of [...fixed, ...callouts.map(tightBox)]) hash.insert(b, b);
  return hash;
}

/** Whether another line's point of the same category stands above the point a combo's number names. */
function underAPoint(label: string, points: ReadonlyMap<string, readonly RectNode[]>): boolean {
  const same = points.get(label.slice(label.lastIndexOf("-"))) ?? [];
  const own = same.find((n) => n.name === label.replace("label", "marker"));
  return !!own && same.some((n) => n.y < own.y - 0.5);
}

/** The combo lines' points by category, gathered once: asked for each number, over all nodes, it grew with their square. */
function pointsByCategory(nodes: readonly SceneNode[]): Map<string, RectNode[]> {
  const points = new Map<string, RectNode[]>();
  for (const n of nodes) {
    if (n.kind !== "rect" || !/^combo-marker-\d+-\d+$/.test(n.name ?? "")) continue;
    const category = n.name!.slice(n.name!.lastIndexOf("-"));
    const of = points.get(category);
    if (of) of.push(n);
    else points.set(category, [n]);
  }
  return points;
}

/** The series names of one gutter, which settle from the bottom up and keep that order. */
const NAMES = /^(?:combo-)?series-label-/;

/** Where the gutter's names begin: under the title, where the title reaches over them. */
function nameCeiling(names: readonly TextNode[], texts: readonly TextNode[]): number {
  const title = texts.find((t) => t.name === "title");
  if (!title) return 0;
  const box = tightBox(title);
  const under = names.some((n) => {
    const b = tightBox(n);
    return b.x < box.x + box.w && box.x < b.x + b.w;
  });
  return under ? box.y + box.h : 0;
}

/**
 * Gives a gutter's names their places BEFORE anything moves for anything else: none on another, none over the ceiling,
 * and in the order of the lines they name (they are matched by that order). Up from the lowest, then down again from the
 * ceiling where the upper ones ran out of room.
 */
function spreadNames(names: readonly TextNode[], ceiling: number): void {
  const lowestFirst = [...names].sort((a, b) => b.y - a.y);
  const share = (a: Box, b: Box) => a.x < b.x + b.w && b.x < a.x + a.w;
  lowestFirst.forEach((node, i) => {
    for (const below of lowestFirst.slice(0, i)) {
      const [box, under] = [tightBox(node), tightBox(below)];
      const up = box.y + box.h - under.y;
      if (share(box, under) && up > AIR) node.y -= up + AIR;
    }
  });
  const highestFirst = lowestFirst.reverse();
  highestFirst.forEach((node, i) => {
    const down = ceiling - tightBox(node).y;
    if (down > 0) node.y += down;
    for (const above of highestFirst.slice(0, i)) {
      const [box, over] = [tightBox(node), tightBox(above)];
      const push = over.y + over.h - box.y;
      if (share(box, over) && push > AIR) node.y += push + AIR;
    }
  });
}

/**
 * Keeps a name over the one settled under it, which may have climbed: names in a gutter are matched to their lines by
 * their order. Where there is no room over it (the ceiling), the name stays where it was.
 */
function stackAbove(node: TextNode, below: Box, ceiling: number): Box {
  const box = tightBox(node);
  const up = box.y + box.h - below.y;
  if (up < AIR || box.x >= below.x + below.w || below.x >= box.x + box.w) return box;
  if (box.y - up - AIR < ceiling) return box;
  node.y -= up + AIR;
  return tightBox(node);
}

export function resolveLabelCollisions(nodes: SceneNode[], canvasH?: number): void {
  // A band's name settles last (`settleBandLabels`) and finds its own place: nothing here moves for it.
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && !OVER_THE_DATA.test(n.name ?? ""));
  const fixed: Box[] = [];
  const movable: { node: TextNode; rank: number }[] = [];
  for (const t of texts) {
    const rank = movableRank(t.name);
    if (rank >= 0) movable.push({ node: t, rank });
    else fixed.push(tightBox(t));
  }
  // Lower rank settles first and becomes an obstacle for the rest; within a rank, the LOWEST label settles first. The nudge
  // only goes up, so settling bottom-up moves a label AWAY from the one below it, which can never cross; in layout order the
  // series labels of a dense chart ended up reordered, each naming the wrong line.
  const names = movable.flatMap((m) => (NAMES.test(m.node.name ?? "") ? [m.node] : []));
  const ceiling = nameCeiling(names, texts);
  spreadNames(names, ceiling);
  movable.sort((a, b) => a.rank - b.rank || b.node.y - a.node.y);

  // Spatial hash over the settled boxes so each movable label tests only its neighbourhood; the exact `overlaps` test still
  // decides. The cells are sized by a typical box so one wide title does not share a bucket with every label;
  // `climbIntoGap` looks at the cells of the widest box (`nearby`).
  const boxes = [...fixed, ...movable.map((m) => tightBox(m.node))];
  const settled = new BoxHash<Box>(gridCellRobust(boxes), gridCellFor(boxes));
  for (const b of fixed) settled.insert(b, b);
  const offCallouts = withCallouts(nodes, fixed, gridCellRobust(boxes), gridCellFor(boxes));
  // What the names still to settle need over them: a name never CLIMBS into it (stacking over the name below may), or the
  // top one has nowhere to stand.
  let overhead = names.reduce((h, n) => h + tightBox(n).h, ceiling);
  let nameBelow: Box | undefined;
  const points = pointsByCategory(nodes);
  for (const { node } of movable) {
    const taken = KEEPS_OFF_CALLOUTS.test(node.name ?? "") ? offCallouts : settled;
    const name = NAMES.test(node.name ?? "");
    let box = name && nameBelow ? stackAbove(node, nameBelow, ceiling) : tightBox(node);
    // From here: a climb that fails goes back above the name under it, not onto it.
    const startY = node.y;
    if (name) overhead -= box.h;
    let tries = 0;
    let clear = !taken.some(box, (s) => overlaps(box, s));
    // How far a label anchored to a SINGLE MARK may travel before it stops being that mark's label. The budget below is ten
    // steps of 0.55 em, which would let a combo point label climb 5.5 times its font size, into the title band, where the
    // reader cannot tell which point it came from. Restored rather than left where the climb ran out, as the flip below is: a
    // label that moved and did not clear collides somewhere its author did not choose. Only the anchored ones (`FLIPPABLE`);
    // a series label names a LINE and reads correctly anywhere along it (its own limit is `overhead`), and a total names the column beneath it however high
    // it sits.
    // A line's number hung UNDER its point, with another line's point over it, never climbs: up is that point, whose number
    // it would push out. It goes farther down, or stays.
    const hung = POINT_LABEL.test(node.name ?? "") && node.valign === "top" && underAPoint(node.name!, points);
    const anchored = canFlip(node.name) ? node.fontSize * MAX_ANCHORED_TRAVEL : Infinity;
    const cap = hung ? 0 : name ? Math.max(0, box.y - overhead) : anchored;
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
        // Nudging would push the label off the top of the canvas (y=0 for every chart). An overlapping label still reads; an
        // off-canvas one is lost, so give up and restore.
        node.y = startY;
        box = tightBox(node);
        break;
      }
      clear = !taken.some(box, (s) => overlaps(box, s));
    }
    // Not for a point label: its own flip decides it, and `tightLabelPriority` what is left.
    if (!clear && !canFlip(node.name)) {
      const climbed = node.y;
      if (climbIntoGap(node, startY, Math.min(cap, node.fontSize * 5.5), taken)) {
        box = tightBox(node);
        clear = true;
      } else node.y = climbed;
    }
    // Up was blocked or spent, so try BELOW the mark, from the label's own starting point, never from wherever the failed climb
    // left it. Only for a label anchored to a single point (see FLIPPABLE) or LOWERABLE, and only while the canvas height is
    // known: without it there is no bottom edge to refuse at.
    if (!clear && canvasH != null && (canFlip(node.name) || canLower(node.name))) {
      node.y = startY;
      /**
       * HOW FAR BELOW ITS MARK A POINT LABEL MAY LAND, which the climb above caps and this loop would otherwise not: another
       * label flipping into the space beneath the marker first can leave the only clear spot past it, inside the column
       * beneath.
       *
       * Measured from the MARK, not from where the label started: the label starts above its marker, so getting just under it
       * already costs 1.7-2.2 em, and the climb's own bound would refuse the ordinary flip. The mark is read off the label's
       * own box (`valign` says which edge faces it: a point label hangs above its marker, so its bottom). Refused, the label
       * stays home and `unplaceableComboLabels` decides whether it survives.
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
        if (!taken.some(cand, (s) => overlaps(cand, s))) {
          if (cand.y < past) onMark ??= node.y;
          else {
            clear = true;
            break;
          }
        }
      }
      // Neither direction cleared: leave it where the layout put it, since a label moved and still colliding collides somewhere
      // its author did not choose. A point's number that found a place only on its own mark is drawn a little smaller at home,
      // or else takes it.
      if (!clear) {
        node.y = startY;
        if (onMark !== undefined && !smallerAtHome(node, taken)) node.y = onMark;
      }
      box = tightBox(node);
    }
    if (name) nameBelow = box;
    settled.insert(box, box);
    offCallouts.insert(box, box);
  }
}

/**
 * WHAT A SLOT KEEPS OFF EVERY OBSTACLE, and it is not for looks: `overlaps` is a strict inequality over floats, and two boxes
 * that touch exactly (which is what "the nearest free centre" is) come out of the sums a hair either side of equal. Then
 * `resolveLabelCollisions` sees an overlap, nudges the label it settles second, and the slot is gone. It bites on the names
 * `seriesLabelNodes` shrinks to fit, whose pitch is EXACTLY their tight height.
 */
const AIR = 0.05;

/**
 * The vertical centre NEAREST `want` at which a label `h` tall, painting across `x0..x1`, keeps clear of `obstacles`, or null
 * when no centre within `maxTravel` of it does.
 *
 * ONE DIMENSION ON PURPOSE: a name in the right-hand gutter moves up or down its strip and nowhere else, since sideways is the
 * plot on one side and the canvas edge on the other. So the question is which stretches of y an obstacle shuts the label out
 * of, and every answer is `want` itself or one of those stretches' ends.
 *
 * `lo` and `hi` bound the label's own painted extent (the title's ink above, the canvas below), not its centre.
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
  // A centre c is shut out by an obstacle in this column when it lies strictly inside (top - half - AIR, bottom + half + AIR).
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
 * Whether a movable label has stopped moving by the time the losers are placed. A line's point labels settle last, so
 * a rank ahead of theirs is settled by then: the line's name, sideways at the last point, and the difference caption. The line's name is ahead of a total too.
 */
function settledAhead({ name }: TextNode, pointsLose: boolean): boolean {
  if (!pointsLose) return /^combo-series-label-/.test(name ?? "");
  const rank = movableRank(name);
  // Not the totals, and not a value line's label, which finds its place after the drop (`settleValueLineLabels`).
  return rank > 1 && rank < MOVABLE.length - 1;
}

/**
 * A combo chart's column totals and the line's point labels can both want the same band on a short frame, where neither can
 * move: the point label's flip below its point is off the bottom and refused, and shrinking does not help when the column
 * total and the line value coincide (a property of the DATA). So one of them goes, and `decor.tightLabelPriority` says which.
 * This runs AFTER de-collision on purpose: only labels still colliding once every legal move has been tried are dropped.
 *
 * Returns the nodes to drop rather than mutating, so the caller owns the scene array.
 */
export function unplaceableComboLabels(nodes: SceneNode[], priority: "columns" | "line" = "columns"): Set<SceneNode> {
  // `!!n.text`, never `n.text.trim()`: `text` is a number in a config someone pasted.
  // A band's name settles last and finds its own place, so no number goes for it.
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && !OVER_THE_DATA.test(n.name ?? ""));
  const totals = texts.filter((t) => /^total-/.test(t.name ?? ""));
  const points = texts.filter((t) => /^combo-label-/.test(t.name ?? ""));
  const drop = new Set<SceneNode>();
  dropPointLabelsOnEachOther(points, drop);
  // The loser is dropped, the winner is left exactly as de-collision settled it.
  const [losers, keepers] = priority === "line" ? [totals, points] : [points, totals];
  // Only "is there anything to drop": a HORIZONTAL combo draws no column totals and still needs a drop pass.
  if (!losers.length) return drop;
  // The keeper family, plus every label that will not move for anyone: the title, the category names, the segment labels. A
  // point label capped in travel cannot climb out from under those. Of the movable ones only what settles AHEAD of the loser
  // is in this list (`settledAhead`): dropping a label because of something that has not stopped moving eats the pass's own
  // output.
  const others = [...keepers, ...texts.filter((t) => movableRank(t.name) < 0 || settledAhead(t, losers === points))];
  // Measured once, not once per loser: nothing moves in this loop, and repeated measuring was most of the build on a wide combo.
  const otherBoxes = others.map(tightBox);
  for (const l of losers) {
    const lb = tightBox(l);
    if (otherBoxes.some((kb) => overlaps(lb, kb))) drop.add(l);
  }
  return drop;
}

/**
 * Axis tick numbers a point label has been drawn over: the tick numbers go.
 *
 * SCATTER AND BUBBLE ONLY, by the names involved: the point-label placer is given a band a line and a half TALLER than the
 * plot, and that extra strip is where the x tick numbers live. A point's label is DATA and a tick number is chrome, so the
 * chrome yields (drawing both leaves two unreadable numbers where one readable one was wanted).
 *
 * The tick numbers are dropped, never moved: a tick moved lands beside the wrong gridline. Not bounded by "keep at least N
 * ticks", which would keep a number the reader cannot see; the gridlines stay either way, so the axis keeps its structure.
 */
export function tickLabelsUnderPointLabels(nodes: SceneNode[]): Set<SceneNode> {
  const drop = new Set<SceneNode>();
  // `!!n.text`, as above.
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
 * It is a FIXED anchor above, so the movable column totals nudge around it, but the last column's total cannot move when that
 * column is the tallest: its row is at the very top of the canvas, the grand total hangs in the same row at the right edge,
 * and nudging up leaves the canvas. The grand total is one number for the whole chart and reads from anywhere along that row.
 * So after the pass above, one still covering text moves left to the nearest place that covers none. A grand total on nothing, and
 * with a space's width to the number beside it, is untouched. True when there is no such place (columns of one height fill the row).
 * The growth arrow, which is drawn last, counts too: a set axis maximum may leave it no way over the number.
 */
export function clearGrandTotal(nodes: SceneNode[]): boolean {
  const grand = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "grand-total");
  if (!grand) return false;
  // With a space on both sides, or two numbers side by side read as one (a Pareto's "100%" and "230").
  const others = nodes
    .filter((n): n is TextNode => n.kind === "text" && !!n.text && n !== grand)
    .map((n) => spacedBox(n, grand));
  const arrow = nodes.filter((n): n is LineNode => n.kind === "line" && n.name === "cagr-line");
  for (const n of nodes)
    if (n.kind === "arrowhead" && n.name === "cagr-head")
      others.push({ x: n.x - 2 * n.size, y: n.y - 2 * n.size, w: 4 * n.size, h: 4 * n.size });
  const own = tightBox(grand);
  const taken = (at: Box) =>
    others.some((o) => overlaps(at, o)) || arrow.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, at));
  if (!taken(own)) return false;
  // Just under the arrow first: past the arrow's far end it would stand beside the arrow's own caption.
  const marks = arrow.length ? nodes.filter(isDataMark) : [];
  for (let d = 2; arrow.length && d <= 3 * grand.fontSize; d += 2) {
    const at = { ...own, y: own.y + d };
    if (taken(at) || marks.some((m) => overlaps(at, m))) continue;
    grand.y += d;
    return false;
  }
  // Flush against the left edge of each label in the way, and of each label past it.
  const shifts = others.map((o) => own.x + own.w - o.x).filter((d) => d > 0 && own.x - d >= 0);
  if (arrow.length) for (let d = 4; own.x - d >= 0; d += 4) shifts.push(d);
  shifts.sort((a, b) => a - b);
  const clear = shifts.find((d) => !taken({ ...own, x: own.x - d }));
  if (clear !== undefined) grand.x -= clear;
  return clear === undefined;
}

/** The box of a text with a space on both sides, as wide as `beside` has. */
function spacedBox(n: TextNode, beside: TextNode): Box {
  const gap = Math.max(AIR_GAP, SPACE * beside.fontSize);
  const b = tightBox(n);
  return { ...b, x: b.x - gap, w: b.w + 2 * gap };
}

/**
 * The grand total over the column's total it would share a row with, where the title leaves room: otherwise the de-collision
 * nudges it past, the column's own total stands ABOVE it, and the grand total next to the column reads as its. Where there is no
 * such room it steps aside in its row (`clearGrandTotal`). True when it can do neither.
 */
export function liftGrandTotal(nodes: SceneNode[], top: number): boolean {
  const grand = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "grand-total");
  if (!grand) return false;
  const own = tightBox(grand);
  const under = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && /^total-/.test(n.name ?? ""));
  const hit = under.map((n) => spacedBox(n, grand)).filter((b) => overlaps(own, b));
  if (!hit.length) return false;
  const dy = own.y + own.h - minOf(hit.map((b) => b.y)) + AIR_GAP;
  if (own.y - dy < top) return clearGrandTotal(nodes);
  grand.y -= dy;
  return false;
}

/** Whether a text's centre stands within a mark. */
const holds = (m: Box, b: Box): boolean =>
  b.x + b.w / 2 >= m.x && b.x + b.w / 2 <= m.x + m.w && b.y + b.h / 2 >= m.y && b.y + b.h / 2 <= m.y + m.h;

/** The names of the numbers of one value: a column's, a point's or a slice's own. One list, for every rule that reads them. */
const ANCHOR_NUMBERS = "total|label|combo-label|target-gap-label|median-label";
const LIFTED = new RegExp(`^(?:${ANCHOR_NUMBERS})-`);

/**
 * What a bubble's tail may not run through even where the bubble covers nothing: the growth caption and the numbers that
 * stand in the open. A number inside a bar stays: a tail to a level within a stack has to pass it.
 */
const TAIL_KEEPS_OFF = new RegExp(`^(?:cagr-label$|grand-total$|variance-label-|(?:${ANCHOR_NUMBERS})-)`);

/** A bubble that another callout's tail all but touches steps the few points away from it, where that covers no text. */
function easeBubblesOffTails(
  nodes: SceneNode[],
  texts: TextNode[],
  obstacle: (t: TextNode) => Box,
  canvasW: number,
): void {
  const air = 3;
  const tails = nodes.filter((n): n is LineNode => n.kind === "line" && /^callout-tail-\d+$/.test(n.name ?? ""));
  if (tails.length < 2) return;
  for (const box of nodes) {
    if (box.kind !== "rect" || !/^callout-box-\d+$/.test(box.name ?? "")) continue;
    const i = box.name!.slice("callout-box-".length);
    for (const tail of tails) {
      if (tail.name === `callout-tail-${i}`) continue;
      const near = { x: box.x - air, y: box.y, w: box.w + 2 * air, h: box.h };
      if (!segmentHitsBox(tail.x1, tail.y1, tail.x2, tail.y2, near)) continue;
      // Where the tail passes the bubble's top and foot: it moves clear of the nearer of the two.
      const at = [box.y, box.y + box.h].map((y) => {
        const t = (y - tail.y1) / (tail.y2 - tail.y1 || 1);
        return tail.x1 + (tail.x2 - tail.x1) * Math.max(0, Math.min(1, t));
      });
      const right = (at[0] + at[1]) / 2 < box.x + box.w / 2;
      const dx = right ? Math.max(at[0], at[1]) + air - box.x : Math.min(at[0], at[1]) - air - (box.x + box.w);
      const moved = { x: box.x + dx, y: box.y, w: box.w, h: box.h };
      const mine = texts.find((n) => n.name === `callout-text-${i}`);
      const covers = () => texts.some((n) => n !== mine && overlaps(moved, obstacle(n)));
      if (Math.abs(dx) > 2 * air || moved.x < 0 || moved.x + moved.w > canvasW || covers()) continue;
      box.x += dx;
      if (mine) mine.x += dx;
      const own = tails.find((n) => n.name === `callout-tail-${i}`);
      if (own) own.x1 += dx;
    }
  }
}

/** The same once every value line's number has its place: a tail is kept off those too. */
export const TAIL_KEEPS_OFF_SETTLED = new RegExp(`${TAIL_KEEPS_OFF.source}|^value-line-label-`);

/** The callouts whose tail, as it will be drawn, runs through a value line's number, or whose box lies on one. */
export function bubblesInTheWay(nodes: SceneNode[]): ReadonlySet<string> {
  const out = new Set<string>();
  // The digits alone, not the line spacing over and under them.
  const numbers = nodes.flatMap((n) => {
    if (n.kind !== "text" || !/^value-line-label-\d+$/.test(n.name ?? "")) return [];
    const b = tightBox(n);
    return [{ ...b, y: b.y + n.fontSize * 0.265, h: b.h - n.fontSize * 0.53 }];
  });
  if (!numbers.length) return out;
  const copy = nodes.map((n) => (n.kind === "line" && /^callout-tail-/.test(n.name ?? "") ? { ...n } : n));
  const cut = trimCalloutTails(copy);
  for (const n of copy) {
    const tail = n.kind === "line" && !cut.has(n) ? /^callout-tail-(\d+)$/.exec(n.name ?? "") : null;
    if (n.kind === "line" && tail && numbers.some((b) => segmentHitsBox(n.x1, n.y1, n.x2, n.y2, b))) out.add(tail[1]);
    const box = n.kind === "rect" ? /^callout-box-(\d+)$/.exec(n.name ?? "") : null;
    if (n.kind === "rect" && box && numbers.some((b) => overlaps(n, b))) out.add(box[1]);
  }
  return out;
}

/**
 * A callout bubble, moved off the text it sits on.
 *
 * A bubble hovers 4.2 font sizes over its anchor, and the clamp that keeps it on the canvas (decor `calloutNodes`) pushes it
 * DOWN into whatever else is up there when the anchor is the tallest mark: column totals, a boxplot's median label, a treemap
 * tile's name, a value line's label, a neighbouring point's label. Every one of those is fixed by now, so the bubble is the
 * only thing left that can give way.
 *
 * The bubble has room all round: it is a comment ABOUT its anchor and its tail still points there from a little way off. The
 * BOX is opaque, so it is the box, not the sentence's ink, that must clear the text. One rule for every kind: the whole bubble
 * (box, text and the tail's start) takes the NEAREST spot, sideways or up or down, where the box covers no label, its tail
 * runs through none, it stays on the canvas under the title, and it covers no more of the data marks than it does now. A
 * bubble over plain marks is allowed, so where no such spot exists the nearest label-free one is taken, over marks or with its
 * tail through a label (a mekko's totals span the plot's ceiling, and below them is data); where there is none at all, the
 * spot covering least text, else the present one. A bubble that covers no label but whose tail runs through one of
 * `TAIL_KEEPS_OFF` moves only where a spot clear in every way is found.
 *
 * The CAGR and difference arrows count too: the head and the start are kept clear like a label, and the line between them is
 * kept off where a spot within `reach` allows.
 */
export function clearCallouts(
  nodes: SceneNode[],
  canvasW: number,
  canvasH: number,
  top = 0,
  keptOff: RegExp = TAIL_KEEPS_OFF,
  only?: ReadonlySet<string>,
): void {
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  // A number's own plate is no data.
  const marks = nodes
    .filter(isDataMark)
    .filter((n) => !/-plate-\d+$/.test(n.name ?? ""))
    .map((n) => ({ x: n.x, y: n.y, w: n.w, h: n.h }));
  // Another callout is an obstacle by its BOX, which is opaque and wider than its sentence.
  const boxes = new Map<string, Box>();
  for (const n of nodes) if (n.kind === "rect" && n.name?.startsWith("callout-box-")) boxes.set(n.name, n);
  // Every other text stands still here, and is measured once: once for each callout, some thousand long texts took a minute.
  const still = new Map(texts.filter((t) => !t.name?.startsWith("callout-text-")).map((t) => [t, tightBox(t)]));
  const obstacle = (t: TextNode): Box => {
    const box = boxes.get((t.name ?? "").replace("callout-text-", "callout-box-"));
    return box ? { x: box.x, y: box.y, w: box.w, h: box.h } : (still.get(t) ?? tightBox(t));
  };
  // The CAGR and difference arrows: both ends are opaque-bubble obstacles like a label, the line between is kept off where there is room.
  const arrows = arrowObstacles(nodes);
  const budget = { left: MAX_CHART_CALLOUT_TESTS };
  const numbers = texts
    .filter((t) => keptOff.test(t.name ?? ""))
    .map((t) => ({ ...obstacle(t), lifted: liftOf(t) }))
    .filter((b) => !marks.some((m) => holds(m, b)));
  for (const text of texts) {
    const at = /^callout-text-(\d+)$/.exec(text.name ?? "");
    if (!at) continue;
    // `i`, as in decor.ts where these names are built: the name grammar classifies
    // the hole by that spelling.
    const i = at[1];
    if (only && !only.has(i)) continue;
    const box = nodes.find((n) => n.kind === "rect" && n.name === `callout-box-${i}`);
    const tail = nodes.find((n) => n.kind === "line" && n.name === `callout-tail-${i}`);
    const mine: Box = box?.kind === "rect" ? { x: box.x, y: box.y, w: box.w, h: box.h } : { ...text };
    const others = [...texts.filter((t) => t !== text).map(obstacle), ...arrows.ends];
    const text0 = overlapArea(mine, others);
    // On the arrow's line alone, the bubble only moves to a spot that is clear in every way.
    // And a bubble named in `only` moves nowhere but to such a spot.
    const lineOnly = !!only || text0 <= 1;
    const line = tail?.kind === "line" ? tail : undefined;
    const struck = !!line && tailStrikes(line, mine, 0, 0, numbers);
    if (!only && lineOnly && !struck && !arrows.lines.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, mine)))
      continue;
    const mark0 = overlapArea(mine, marks);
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
  const bubbles = [...boxes.values()].map(({ x, y, w, h }) => ({ x, y, w, h }));
  namesOutOfBubbles(texts, bubbles, arrows.ends, canvasH, top);
  easeBubblesOffTails(nodes, texts, obstacle, canvasW);
}

/** Boxes compared, over all names of a chart, before the rest stay where they are: a crafted chart built for seconds. */
const MAX_NAME_TESTS = 1_000_000;

/** The middle of a text's box, where its letters are. */
const lettersOf = (b: Box): Box => ({ ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 });

/**
 * A series name the bubbles cover, where no bubble could move off it, moves to just over or just under one. Under it, the
 * names below in its gutter move down with it, so they stay in the order of their lines. Nothing moves where a name would
 * leave the chart, end up under a bubble, or land on other text or an arrow's end that it did not already meet.
 */
function namesOutOfBubbles(
  texts: readonly TextNode[],
  bubbles: readonly Box[],
  arrowEnds: readonly Box[],
  canvasH: number,
  top: number,
): void {
  const names = texts.filter((t) => NAMES.test(t.name ?? "")).sort((a, b) => a.y - b.y);
  const boxes = names.map(tightBox);
  if (!boxes.some((b) => bubbles.some((o) => overlaps(lettersOf(b), o)))) return;
  const others = texts
    .filter((t) => !NAMES.test(t.name ?? "") && !/^callout-text-/.test(t.name ?? ""))
    .map((t) => lettersOf(tightBox(t)))
    .concat(arrowEnds);
  let budget = MAX_NAME_TESTS;
  const hidden = (b: Box) => bubbles.some((o) => overlaps(lettersOf(b), o));
  /** Text or an arrow's end that `to` lands on and `was` did not meet. */
  const lands = (was: Box, to: Box) => others.find((o) => overlaps(lettersOf(to), o) && !overlaps(lettersOf(was), o));
  /** `was`, moved down to `y` or as far further as it takes to pass what it would land on there. */
  const under = (was: Box, y: number): number => {
    for (let at = y; budget > 0;) {
      budget -= others.length;
      const hit = lands(was, { ...was, y: at });
      if (!hit) return at;
      at = hit.y + hit.h - was.h * 0.2 + AIR;
    }
    return Infinity;
  };
  /** Whether a name may not go from `was` to `to`. */
  const barred = (was: Box, to: Box) => {
    budget -= bubbles.length + others.length;
    return budget < 0 || hidden(to) || !!lands(was, to);
  };
  names.forEach((name, i) => {
    const own = boxes[i];
    if (budget < 0 || !hidden(own)) return;
    const shares = (box: Box) => box.x < own.x + own.w && own.x < box.x + box.w;
    const ceiling = maxOf(
      boxes
        .slice(0, i)
        .filter(shares)
        .map((o) => o.y + o.h),
      top,
    );
    const below = names.map((_, k) => k).filter((k) => k > i && shares(boxes[k]));
    const spots = bubbles
      .flatMap((o) => [o.y - own.h - AIR, o.y + o.h + AIR])
      .filter((y) => y >= ceiling)
      .sort((p, q) => Math.abs(p - own.y) - Math.abs(q - own.y));
    for (const s0 of spots) {
      // Under a bubble, the name steps past what it would land on, as the names below it do.
      const at = { ...own, y: s0 };
      const spot = s0 > own.y && (hidden(at) || lands(own, at)) ? under(own, s0) : s0;
      // The names below, each as far down as the one over it needs.
      let floor = spot + own.h;
      const moves = below.map((k) => {
        const y = floor + AIR > boxes[k].y ? under(boxes[k], floor + AIR) : boxes[k].y;
        floor = y + boxes[k].h;
        return { k, y };
      });
      if (floor > canvasH || barred(own, { ...own, y: spot })) continue;
      if (moves.some((m) => m.y > boxes[m.k].y && barred(boxes[m.k], { ...boxes[m.k], y: m.y }))) continue;
      for (const m of [...moves, { k: i, y: spot }]) {
        names[m.k].y += m.y - boxes[m.k].y;
        boxes[m.k] = { ...boxes[m.k], y: m.y };
      }
      return;
    }
  });
}

/** The tail leaves the edge of the box that faces its anchor. */
const tailStartY = (boxY: number, boxH: number, anchorY: number) =>
  boxY + boxH / 2 > anchorY ? boxY + 1 : boxY + boxH - 1;

/** How far from its anchor a label may start and still be the one that sits over it, and the air left between a tail's end and that label. */
const TAIL_ANCHOR_REACH = 6;
const TAIL_END_GAP = 1.5;
/** A stretch of tail shorter than this points at nothing. */
const MIN_TAIL = 6;

/**
 * How far over its anchor a number may still be the anchor's own: a column's may stand a line higher, over a value line
 * (`clearTotalsOfLevelLines`), and a combo line's hangs over its point (`combo-overlay.ts`).
 */
const liftOf = (n: TextNode): number => (LIFTED.test(n.name ?? "") ? n.fontSize * 1.5 : 0);

/**
 * A callout's tail ends just short of the label that sits over its anchor.
 *
 * The tail runs to the top of its column, and on a stack, a cluster, a combo or a waterfall with totals the total stands over
 * that very point. `clearCallouts` lets the last `TAIL_TIP` of a tail touch such a label so the bubble can stay beside its
 * column, and the labels settle after the tail is made, so the tail is shortened here, last, to where it meets the label: it
 * still points at the column. Returns the tails that are left with no length. A label the tail crosses further from the anchor is not this one's business.
 */
export function trimCalloutTails(nodes: SceneNode[]): ReadonlySet<SceneNode> {
  let texts: { b: Box; lifted: number }[] | undefined;
  // A bubble that stands on the label over its anchor leaves no way in front of it, and says what it points at without a tail.
  const without = new Set<SceneNode>();
  for (const tail of nodes) {
    if (tail.kind !== "line" || !/^callout-tail-\d+$/.test(tail.name ?? "")) continue;
    texts ??= nodes
      .filter((n): n is TextNode => n.kind === "text" && !!n.text && !/^callout-/.test(n.name ?? ""))
      .map((n) => ({ b: tightBox(n), lifted: liftOf(n) }));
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
      if (t !== null) end = Math.min(end, t - TAIL_END_GAP / len);
    }
    if (end <= 0) {
      // Past the label there may be a way left: the bubble names a lower part of its column than the one whose number that is.
      const past = tailPast(tail, texts);
      if (past < 1) Object.assign(tail, { x1: x1 + (x2 - x1) * past, y1: y1 + (y2 - y1) * past });
      else without.add(tail);
    }
    if (end >= 1 || end <= 0) continue;
    tail.x2 = x1 + (x2 - x1) * end;
    tail.y2 = y1 + (y2 - y1) * end;
  }
  return without;
}

/** Where a tail comes out from under the labels at its start, as a part of its length; 1 where hardly any of it is left there. */
function tailPast({ x1, y1, x2, y2 }: LineNode, texts: readonly { b: Box }[]): number {
  const len = Math.hypot(x2 - x1, y2 - y1);
  let past = 0;
  for (const { b } of texts) {
    const back = segmentEntry(x2, y2, x1, y1, b);
    if (back !== null) past = Math.max(past, 1 - back + TAIL_END_GAP / len);
  }
  return (1 - past) * len < MIN_TAIL ? 1 : past;
}

/** The most obstacles whose edges are tried as places for a bubble, nearest first; the rest still count as in the way. */
const MAX_CALLOUT_EDGES = 48;
/** Air between a bubble's border and the label beside it: the text measure is an estimate, the box is opaque. */
const CALLOUT_GAP = 4;
/** The last stretch of a tail, at its anchor, which may touch the label that sits on the anchor. */
const TAIL_TIP = 3;
/** The most box-against-label tests one bubble's search may spend, so a crowded chart cannot stall it. */
const MAX_CALLOUT_TESTS = 1_500_000;
/** And the most all the bubbles of a chart may spend together. */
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

/** Whether the tail of the bubble `mine`, moved by (`dx`, `dy`), would run through one of `labels`. */
function tailStrikes(
  tail: { x1: number; x2: number; y2: number },
  mine: Box,
  dx: number,
  dy: number,
  labels: (Box & { lifted?: number })[],
): boolean {
  const x1 = tail.x1 + dx;
  const y1 = tailStartY(mine.y + dy, mine.h, tail.y2);
  const len = Math.hypot(tail.x2 - x1, tail.y2 - y1);
  if (len <= TAIL_TIP) return false;
  const k = (len - TAIL_TIP) / len;
  // An arrow's start stands right over its column, so a tail to that column cannot avoid it: only labels count.
  // A label standing on the anchor is the one `trimCalloutTails` stops the tail at, so it is not in the way either.
  const onAnchor = (o: Box & { lifted?: number }) =>
    Math.abs(tail.x2 - Math.max(o.x, Math.min(tail.x2, o.x + o.w))) <= TAIL_ANCHOR_REACH &&
    Math.abs(tail.y2 - Math.max(o.y, Math.min(tail.y2, o.y + o.h + (o.lifted ?? 0)))) <= TAIL_ANCHOR_REACH;
  return labels.some(
    (o) => !onAnchor(o) && segmentHitsBox(x1, y1, x1 + (tail.x2 - x1) * k, y1 + (tail.y2 - y1) * k, o),
  );
}

/**
 * Where a bubble should move, nearest first: a spot whose box covers no label, whose tail runs through none either, and which
 * covers no more of the data marks than now; failing that one that gives up the marks, then the tail, then both; failing all of
 * those the one covering least text; else nothing.
 *
 * THE BUBBLE STAYS BESIDE ITS ANCHOR: the better kinds of spot are looked for only within the bubble's own width and height of
 * where it was. Without that bound a bubble on a mekko went to the far corner with its tail across every column, because each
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
  // Spent: not even the list of spots is built, which costs as much as trying them.
  if (budget.left <= 0) return undefined;
  const cx = mine.x + mine.w / 2;
  const cy = mine.y + mine.h / 2;
  const edgy = others
    .map((o) => ({ o, d: Math.hypot(o.x + o.w / 2 - cx, o.y + o.h / 2 - cy) }))
    .sort((p, q) => p.d - q.d)
    .slice(0, MAX_CALLOUT_EDGES)
    .map((p) => p.o);
  const dxs = [0, ...edgy.flatMap((o) => [o.x - CALLOUT_GAP - mine.w - mine.x, o.x + o.w + CALLOUT_GAP - mine.x])];
  const dys = [0, ...edgy.flatMap((o) => [o.y - CALLOUT_GAP - mine.h - mine.y, o.y + o.h + CALLOUT_GAP - mine.y])];
  const nearLines = nearestLines(lines, cx, cy);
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
    for (const l of nearLines) {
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
  budget.left -= cands.length;
  cands.sort((p, q) => p.d - q.d);
  const labels = others.slice(0, others.length - endsN);
  const tailHits = (dx: number, dy: number) => !!tail && tailStrikes(tail, mine, dx, dy, labels);
  const reach = mine.w + mine.h;
  const most = Math.max(0, budget.left - MAX_CALLOUT_TESTS);
  let clear: { dx: number; dy: number; tier: number } | undefined;
  let least: { dx: number; dy: number; text: number; mark: number } | undefined;
  for (const c of cands) {
    if ((clear && c.d > reach) || (budget.left -= others.length + marks.length + lines.length) < most) break;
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

/** The lines whose edges are tried as places for a bubble: as many as the obstacles, nearest first. */
function nearestLines(lines: Seg[], x: number, y: number): Seg[] {
  if (lines.length <= MAX_CALLOUT_EDGES) return lines;
  const far = (l: Seg) => Math.hypot((l.x1 + l.x2) / 2 - x, (l.y1 + l.y2) / 2 - y);
  return lines
    .map((l) => ({ l, d: far(l) }))
    .sort((p, q) => p.d - q.d)
    .slice(0, MAX_CALLOUT_EDGES)
    .map((p) => p.l);
}

/**
 * The CAGR and difference arrows as a bubble sees them: a small box at each end (the head's full size) and the line itself. The
 * whiskers, the target ticks and the two lines of a cut axis are lines too, which a bubble would hide.
 */
function arrowObstacles(nodes: SceneNode[]): { ends: Box[]; lines: Seg[] } {
  const ends: Box[] = [];
  const lines: Seg[] = [];
  for (const n of nodes) {
    if (n.kind === "line" && (n.name === "cagr-line" || n.name === "diff-line")) {
      lines.push({ x1: n.x1, y1: n.y1, x2: n.x2, y2: n.y2 });
      ends.push({ x: n.x1 - 3, y: n.y1 - 3, w: 6, h: 6 });
    } else if (n.kind === "line" && /^(error|target|axis-break)-/.test(n.name ?? "")) {
      lines.push({ x1: n.x1, y1: n.y1, x2: n.x2, y2: n.y2 });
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
 * The search tries a spot beside every one of them and tests each spot against the same neighbourhood, so a label's work is
 * the square of its neighbours and the pass over a crowd of them the cube. A real chart puts a handful of labels in a
 * neighbourhood; a label with more than this ON ITS SEARCH AREA has no gap to find, and the search says so, which is the
 * answer it gives when none is clear.
 *
 * What is counted is the boxes that INTERSECT the search area, each once, not every box the spatial hash hands back (every
 * resident of the cells the area touches, and the cells are as wide as the widest box, usually the title).
 */
const MAX_GAP_NEIGHBOURS = 64;

/**
 * HOW MANY BOXES `climbIntoGap` MAY BE HANDED BY THE HASH, touching the area or not, before it gives up. The bound above is on
 * what the label could search among; this one is on what the hash returns on the way, and a cell sized by one very wide box
 * holds the whole chart.
 */
const MAX_GAP_VISITED = 4096;

/**
 * A free spot ABOVE a label's starting point that the fixed climb stepped over.
 *
 * The climb moves 0.55 em at a time, which is blind to a gap narrower than a step plus the label (a small-multiples panel with
 * a shared scale: totals at the top of the plot, the panel's title above them, and a gap between that the label fits exactly).
 * So after the stepped climb has failed, try the places a label could stop against what is already settled (flush below each
 * obstacle above it, flush above each one beside it), nearest first, within `reach` of where it started. Sets `node.y` and
 * returns true when one is clear and on the canvas.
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
 * The whisker and the tick are drawn after the layout, at the value their column stands at, and a total or a point label
 * stands there too, so the stem ran through the number. The label goes ABOVE the whisker's upper cap or the tick (beyond it,
 * sideways), the place a reader looks for it; where that would leave the canvas or meet the title (`top`), it stands BESIDE it
 * instead. A tick belongs to no series, so every label it strikes is lifted, not only the first line's. Before the collision
 * pass, so a lifted label settles against the rest.
 */
export function clearWhiskers(
  nodes: SceneNode[],
  labelOwner: "first" | "last" | "nearest" | null,
  horizontal: boolean,
  canvas: { width: number; height: number },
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
  // The zero line is in the way as a whisker is: a number lifted past a short bar's cap stood on it.
  const zero = nodes.flatMap((n) =>
    n.kind === "line" && n.name === "baseline"
      ? [
          {
            x: Math.min(n.x1, n.x2) - 0.5,
            y: Math.min(n.y1, n.y2) - 0.5,
            w: Math.abs(n.x2 - n.x1) + 1,
            h: Math.abs(n.y2 - n.y1) + 1,
          },
        ]
      : [],
  );
  const texts = new TextIndex(nodes, [...whiskers.values()].flat().concat(zero));
  placeStruck(struck, whiskers, ticks, horizontal, canvas, top, texts, zero);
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
  canvas: { width: number; height: number },
  top: number,
  texts: TextIndex,
  zero: Box[],
): void {
  for (const own of [true, false]) {
    for (const { node, c, owner } of struck) {
      if (owner !== own) continue;
      const w = whiskers.get(c);
      const box = tightBox(node);
      if (!w || !w.some((p) => overlaps(box, p))) continue;
      const bars = w.filter((p) => !ticks.get(c)?.includes(p));
      // Past the cap, and past a target's tick only where the tick would strike the number there. A number only the tick
      // strikes keeps clear of the tick alone: the whisker may stand at the bar's other end, as under a falling column.
      const tickOnly = bars.length > 0 && !bars.some((p) => overlaps(box, p));
      const near = tickOnly ? (ticks.get(c) ?? w) : w;
      const pastCap = unionOf(!tickOnly && bars.length ? bars : near);
      const there = horizontal
        ? { ...box, x: pastCap.x + pastCap.w + AIR_GAP + 2 }
        : { ...box, y: pastCap.y - AIR_GAP - box.h };
      const reach = near.some((p) => overlaps(there, p)) ? unionOf(near) : pastCap;
      // Beside only what stands at the label's own height: a wide tick further down would push it to the next point's number.
      const level = unionOf(
        near.filter((p) =>
          horizontal ? p.x < box.x + box.w && box.x < p.x + p.w : p.y < box.y + box.h && box.y < p.y + p.h,
        ),
      );
      if (owner && !horizontal) {
        // Over the zero line too, where past the cap alone would put the number on it.
        const capped = reach.y - AIR_GAP - box.h;
        const lifted = minOf([
          capped,
          ...zero.filter((z) => overlaps({ ...box, y: capped }, z)).map((z) => z.y - box.h - 1),
        ]);
        const free = (y: number) =>
          y >= top && y >= 0 && !texts.hitsAnother({ ...box, y }, node) && !texts.struck({ ...box, y });
        // Right above the cap, else beside the whisker. Never higher: past another line's label the number would read as
        // that line's. With neither spot free it goes above the cap all the same.
        if (!free(lifted) && stepBeside(node, box, level, horizontal, canvas, false, texts)) {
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
        const past = reach.x + reach.w + AIR_GAP + 2;
        const to = maxOf([past, ...zero.filter((z) => overlaps({ ...box, x: past }, z)).map((z) => z.x + z.w + 1)]);
        const fits = to + box.w <= canvas.width;
        if (fits && !texts.hitsAnother({ ...box, x: to }, node)) node.x += to - box.x;
        else if (!stepBeside(node, box, level, horizontal, canvas, false, texts) && fits)
          // Past the numbers already standing there, on its own row; over one only where no place is clear.
          node.x += (texts.clearRightOf({ ...box, x: to }, node, canvas.width) ?? to) - box.x;
        texts.moved(node);
        continue;
      }
      // A label that only the whisker strikes stands beside the whisker, not out past the tick's far end.
      stepBeside(node, box, bars.length ? unionOf(bars) : level, horizontal, canvas, owner, texts);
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
 * Where every text of the scene stands, and every whisker, asked by place (comparing 40,000 point labels pair by pair is too
 * slow). A label that moves is entered again; its old entry stays in the grid and no longer counts.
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
    this.strokes = new BoxHash(gridCellsRobust(lines.map(boxOf)));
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

  /** The first place from `b` rightwards, on its own row, that meets no other label and no whisker, up to `edge`. */
  clearRightOf(b: Box, self: TextNode, edge: number): number | null {
    let x = b.x;
    // Each step clears at least one thing in the way, and a row holds few of them.
    for (let step = 0; step < 8 && x + b.w <= edge; step++) {
      const at = { ...b, x };
      let past = x;
      const clears = (o: Box) => {
        if (overlaps(at, o)) past = Math.max(past, o.x + o.w + AIR_GAP + 2);
        return false;
      };
      this.grid.some(at, (e) => e.node !== self && this.now.get(e.node) === e.box && clears(e.box));
      this.bars.some(at, clears);
      if (past === x) return x;
      x = past;
    }
    return null;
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

/** Give each category's whisker to the point number nearest it along the value axis. */
function ownTheNearest(
  labels: { node: TextNode; c: string; owner: boolean }[],
  whiskers: Map<string, Box[]>,
  horizontal: boolean,
): void {
  const mid = (b: Box) => (horizontal ? b.x + b.w / 2 : b.y + b.h / 2);
  const best = new Map<string, { e: (typeof labels)[number]; d: number }>();
  for (const e of labels) {
    if (!e.node.name?.startsWith("label-")) continue;
    const d = Math.abs(mid(tightBox(e.node)) - mid(unionOf(whiskers.get(e.c)!)));
    if (d < (best.get(e.c)?.d ?? Infinity)) best.set(e.c, { e, d });
  }
  for (const { e } of best.values()) e.owner = true;
}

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
  labelOwner: "first" | "last" | "nearest" | null,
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
  if (labelOwner === "nearest") ownTheNearest(out, whiskers, horizontal);
  if (labelOwner === "last")
    for (const e of out) {
      const m = /^label-(\d+)-/.exec(e.node.name ?? "");
      if (m) e.owner = Number(m[1]) === topSeries.get(e.c);
    }
  return out;
}

/**
 * A label beside the whisker: right or left of it upright, above or below it sideways, whichever is on the canvas and clear of
 * every other label, off the chart's own lines first. The whisker's own label takes the first one on the canvas when none is
 * clear; another's is left where it is.
 */
function stepBeside(
  n: TextNode,
  box: Box,
  reach: Box,
  horizontal: boolean,
  canvas: { width: number; height: number },
  owner: boolean,
  texts: TextIndex,
): boolean {
  // Close by first, then a little further out where the first spots touch a neighbour.
  const cands = [2, 8, 14].flatMap((gap) =>
    horizontal
      ? [reach.y - gap - box.h, reach.y + reach.h + gap].map((y) => ({ x: box.x, y, w: box.w, h: box.h }))
      : [reach.x + reach.w + gap, reach.x - gap - box.w].map((x) => ({ x, y: box.y, w: box.w, h: box.h })),
  );
  const onCanvas = cands.filter((b) => b.x >= 0 && b.y >= 0 && b.x + b.w <= canvas.width && b.y + b.h <= canvas.height);
  const clear = onCanvas.filter((b) => !texts.hitsAnother(b, n));
  const apart = clear.filter((b) => !texts.crowded(b, n));
  const free = [...apart, ...clear].find((b) => !texts.struck(b)) ?? apart[0] ?? clear[0];
  const to = free ?? (owner ? onCanvas[0] : undefined);
  if (!to) return false;
  n.x += to.x - box.x;
  n.y += to.y - box.y;
  return true;
}

/** A line at a value, right across the numbers in its way: a value line, or a dotted level of the difference arrow. */
export const isLevelLine = (n: SceneNode): n is LineNode =>
  n.kind === "line" && /^(value-line-\d+|diff-level(-to)?)$/.test(n.name ?? "") && n.y1 === n.y2;

/** A column's total: `total-N`, and `total-N-sK` for one stack of a clustered-stacked chart. */
export const COLUMN_TOTAL = /^total-\d+(-s\d+)?$/;

/** The number of one value, by the name of its node, which every layout gives with the place it stands for. */
export const VALUE_NUMBER = new RegExp(`^(?:${ANCHOR_NUMBERS})-\\d`);

/**
 * The spot in its own bar, along it, up or down, or both at once, under the fewest strokes, and the nearest of those:
 * fewer than `was` and none of them new. The bar it stands in counts among the strokes, so it is not asked to be under
 * none. A bounded number of spots: a column as tall as a large canvas is stepped through coarsely, and `budget` is what
 * is left to try on the whole chart.
 */
function intoItsBar<T>(
  box: Box,
  fs: number,
  seg: Box,
  steps: readonly number[],
  was: ReadonlySet<T>,
  free: (step: number, along: number) => boolean,
  struck: (step: number, along: number) => ReadonlySet<T>,
  budget: { left: number },
  /** A number that moves only for its neighbour goes along its bar, not up or down, and asks for no more of them. */
  crowded = false,
): { step: number; along: number; strokes: number } | undefined {
  const pitch = Math.max(2, seg.h / 40);
  const heights = [0, ...steps];
  for (let d = pitch; d <= seg.h; d += pitch) heights.push(-d, d);
  const half = (box.w + fs) / 2;
  const alongs = [0, -half, half, -2 * half, 2 * half, seg.x - box.x, seg.x + seg.w - box.w - box.x];
  const spots = alongs
    .flatMap((along) => heights.map((step) => ({ step, along })))
    .sort((a, b) => Math.abs(a.step) + Math.abs(a.along) - Math.abs(b.step) - Math.abs(b.along));
  // The bar itself is always one of them, so one is as clear as it gets where the number stays in its bar.
  let best: { step: number; along: number; strokes: number } | undefined;
  for (const p of spots) {
    if (crowded && p.step) continue;
    if (budget.left-- <= 0 || (best && best.strokes <= 1)) break;
    if (!free(p.step, p.along)) continue;
    const now = [...struck(p.step, p.along)];
    if ((!crowded && now.length >= was.size) || !now.every((x) => was.has(x))) continue;
    if (!best || now.length < best.strokes) best = { ...p, strokes: now.length };
  }
  return best;
}

/** A stretch of a combo's line. */
const isComboLine = (n: SceneNode): boolean => n.kind === "line" && /^combo-line-/.test(n.name ?? "");

/** The drawn things a number is read through: every line, arrowhead and box, with what it takes to hit each. */
function strokesOf(nodes: readonly SceneNode[]) {
  return nodes.flatMap((n) => {
    if (n.kind === "line")
      return [
        {
          box: { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) },
          hits: (b: Box) => segmentHitsBox(n.x1, n.y1, n.x2, n.y2, b),
          level: isLevelLine(n) ? n.y1 : undefined,
          combo: isComboLine(n),
        },
      ];
    if (n.kind === "arrowhead")
      return [
        {
          box: { x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size },
          hits: (b: Box) => overlaps(b, { x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size }),
          level: undefined,
          combo: false,
        },
      ];
    if (n.kind === "rect")
      return [
        {
          box: { x: n.x, y: n.y, w: n.w, h: n.h },
          hits: (b: Box) => overlaps(b, { x: n.x, y: n.y, w: n.w, h: n.h }),
          level: undefined,
          combo: false,
        },
      ];
    return [];
  });
}

/**
 * A column total that a value line (the mean, a target) or a difference arrow's dotted level crosses is read through the line.
 * It moves up to stand just over the line when that place is clear of other text and on the canvas, and stays where it is when
 * there is none. It never lands on a line, arrowhead or box its digits do not already touch where it stands. A value's own number (in
 * a segment, at a waterfall's bar, at a line's point) steps over or under the line, whichever is nearer; one inside its bar
 * stays inside it. The grand total is no such text: it gives way after this (`liftGrandTotal`, `clearGrandTotal`).
 */
export function clearTotalsOfLevelLines(nodes: SceneNode[]): void {
  const lines = nodes.filter(isLevelLine);
  // A combo's line through a column's number is answered here too: every line is drawn by now.
  if (!lines.length && !nodes.some(isComboLine)) return;
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && n.name !== "grand-total");
  const boxes = texts.map(tightBox);
  const hash = new BoxHash<{ node: TextNode; box: Box }>(gridCellRobust(boxes));
  texts.forEach((t, i) => hash.insert(boxes[i], { node: t, box: boxes[i] }));
  const shapes = strokesOf(nodes);
  const shapeHash = new BoxHash<(typeof shapes)[number]>(gridCellRobust(shapes.map((x) => x.box)));
  for (const x of shapes) shapeHash.insert(x.box, x);
  const bars = new Map(
    nodes.flatMap((n) =>
      n.kind === "rect" && /^(seg|bar)-/.test(n.name ?? "") ? [[n.name!.slice(4), n] as const] : [],
    ),
  );
  // Spots tried on the whole chart: a config of hundreds of lines must not hold the pane for seconds.
  const budget = { left: 20000 };
  for (const t of texts) {
    if (!VALUE_NUMBER.test(t.name ?? "")) continue;
    const own = !t.name!.startsWith("total-");
    if (!own && !COLUMN_TOTAL.test(t.name!)) continue;
    const box = tightBox(t);
    // Of the numbers only these stand in a bar.
    const bar = t.name!.startsWith("label-") ? bars.get(t.name!.slice(6)) : undefined;
    // By its middle: a box may reach a little past its bar, and the number still stands in it, in the bar's ink.
    const mid = box.y + box.h / 2;
    const seg = bar && mid > bar.y && mid < bar.y + bar.h ? bar : undefined;
    const line = lines.find((l) => l.y1 > box.y && l.y1 < box.y + box.h && l.x1 < box.x + box.w && l.x2 > box.x);
    if (!line && !seg) continue;
    // Two points clear of the line, or one where a bar has no room for two.
    const steps = (line ? [2, 1] : []).flatMap((gap) => {
      const over = line!.y1 - gap - (box.y + box.h);
      const under = line!.y1 + gap - box.y;
      return own ? [over, under].sort((p, q) => Math.abs(p) - Math.abs(q)) : [over];
    });
    // What the digits themselves cover. The air over and under them may touch the zero line, which is no leave to put them on it.
    const inkAt = (step: number, along = 0) => ({
      ...box,
      x: box.x + along,
      y: box.y + step + t.fontSize * 0.265,
      h: box.h - t.fontSize * 0.53,
    });
    // Two lines at one height are one stroke.
    const struck = (step: number, along = 0) => {
      const found = new Set<(typeof shapes)[number] | number>();
      const ink = inkAt(step, along);
      // A combo's line slants and is thick: it is read through a number sooner than a level one grazing its edge.
      const wide = { ...ink, y: box.y + step + box.h * 0.15, h: box.h * 0.7 };
      shapeHash.some(wide, (x) => {
        if (x.hits(x.combo ? wide : ink)) found.add(x.level ?? x);
        return false;
      });
      return found;
    };
    const was = struck(0);
    // A number in a bar that a line's own number stands beside reads as one with it ("+9 95").
    const beside = { x: box.x - t.fontSize * 0.6, y: box.y + box.h / 4, w: box.w + t.fontSize * 1.2, h: box.h / 2 };
    const crowded =
      !!seg && hash.some(beside, (o) => /^combo-label-/.test(o.node.name ?? "") && overlaps(beside, o.box));
    const slashed = [...was].some((x) => typeof x !== "number" && x.combo);
    if (!line && !crowded && !slashed) continue;
    const free = (step: number, along = 0) => {
      const moved = { ...box, x: box.x + along, y: box.y + step };
      // In a bar it is the digits that must stay in it, not the air of their line.
      const spare = seg ? t.fontSize * 0.265 : 0;
      if (seg ? moved.y + spare < seg.y || moved.y + moved.h - spare > seg.y + seg.h : moved.y < 0) return false;
      if (seg && along && (moved.x < seg.x || moved.x + moved.w > seg.x + seg.w)) return false;
      // Clear air of 0.6 em either side, so it never reads as one line with the text beside it ("Ø 92 74").
      const air = { ...moved, x: moved.x - t.fontSize * 0.6, w: moved.w + t.fontSize * 1.2 };
      if (hash.some(air, (o) => o.node !== t && overlaps(air, o.box))) return false;
      const padded = { x: moved.x - 2, y: moved.y - 2, w: moved.w + 4, h: moved.h + 4 };
      // In a bar, the air beside the digits is the bar's: the next column over is no stroke on them.
      if (seg && moved.x >= seg.x && moved.x + moved.w <= seg.x + seg.w) {
        padded.x = Math.max(padded.x, seg.x);
        padded.w = Math.min(moved.x + moved.w + 2, seg.x + seg.w) - padded.x;
      }
      return !shapeHash.some(padded, (x) => x.hits(padded) && !x.hits(box));
    };
    const open = steps.filter((step) => free(step));
    // Nothing new on the digits, or else fewer strokes than they stand under now.
    const gained = (step: number) => [...struck(step)].filter((x) => !was.has(x)).length;
    const dy = open.find((step) => !gained(step)) ?? open.find((step) => struck(step).size < was.size);
    // With no room over or under, or a stroke left on it there, a number looks for a place in its bar with fewer.
    const left = dy === undefined ? was.size : struck(dy).size;
    const only = crowded && !line && !slashed;
    const into =
      seg && (dy === undefined || left > 1)
        ? intoItsBar(box, t.fontSize, seg, steps, was, free, struck, budget, only)
        : undefined;
    const to =
      into && (dy === undefined || into.strokes < left) ? into : dy === undefined ? undefined : { step: dy, along: 0 };
    if (!to) continue;
    t.x += to.along;
    t.y += to.step;
    const at = { ...box, x: box.x + to.along, y: box.y + to.step };
    hash.insert(at, { node: t, box: at });
  }
}

/**
 * A sparkline's end number is the only figure it prints, and a dashed level on its way to the arrow may run through it:
 * the level ends short of the digits. It is not picked up again past them: the few points left beside the arrow's caption
 * read as its minus sign.
 */
export function breakLevelsAtEndNumbers(nodes: SceneNode[]): void {
  const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && /^spark-end-/.test(n.name ?? "") && !!n.text);
  for (const t of numbers) {
    const box = tightBox(t);
    for (const line of nodes.filter(isLevelLine)) {
      if (!(line.y1 > box.y && line.y1 < box.y + box.h && line.x1 < box.x + box.w && line.x2 > box.x)) continue;
      line.x2 = Math.max(line.x1, box.x - 1);
    }
  }
}
