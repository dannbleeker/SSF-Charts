import { isDataMark, overlaps, tightBox } from "./collide";
import type { SceneNode } from "./scene";

/** The numbers a growth arrow keeps off: a column's total, a value, a gap. Not the names, the axis or the grand total. */
const NUMBER = /^(total|label|combo-label|median-label|target-gap-label)-/;
/** The strokes data is drawn with, error bars and targets included. */
const STROKE = /^(line|combo-line|error|target|whisker|cap|wick)-/;

export interface Point {
  x: number;
  y: number;
}

/** What a growth arrow from `x1` to `x2` has to pass over: `tops`, and both top corners of every mark and number, with their air. */
export function underArrow(
  drawn: readonly SceneNode[],
  tops: readonly Point[],
  x1: number,
  x2: number,
  fs: number,
): Point[] {
  const [lo, hi] = x1 < x2 ? [x1, x2] : [x2, x1];
  const out = tops.filter((p) => p.x >= lo && p.x <= hi);
  const add = (p: Point, q: Point, air: number) => {
    const [l, r] = p.x <= q.x ? [p, q] : [q, p];
    if (r.x < lo || l.x > hi) return;
    const at = (x: number) => (r.x > l.x ? l.y + ((r.y - l.y) * (x - l.x)) / (r.x - l.x) : Math.min(l.y, r.y));
    for (const x of [Math.max(l.x, lo), Math.min(r.x, hi)]) out.push({ x, y: at(x) - air });
  };
  for (const n of drawn) {
    if (n.kind === "text" && n.text && NUMBER.test(n.name ?? "")) {
      const b = tightBox(n);
      add(b, { x: b.x + b.w, y: b.y }, fs * 0.1);
    } else if (isDataMark(n)) add(n, { x: n.x + n.w, y: n.y }, fs * 0.4);
    else if (n.kind === "line" && STROKE.test(n.name ?? "")) add({ x: n.x1, y: n.y1 }, { x: n.x2, y: n.y2 }, fs * 0.4);
    else if (n.kind === "polygon" && /^violin-/.test(n.name ?? ""))
      n.points.forEach((p, i) => add(p, n.points[(i + 1) % n.points.length], fs * 0.4));
  }
  return out;
}

/**
 * Where the two ends of the growth arrow stand, and how much room over the plot it is `short` of.
 *
 * One rule: the arrow passes over everything drawn between its ends, its own two columns and their numbers included. The higher
 * end stands `want` over its anchor, or as close as the `ceiling` and its own number let it. A straight line down from there
 * would cut the corner of that column (`half` its width away) and the end of its number, so the lower end comes up as far as it
 * takes to miss them: the arrow still points the way the values go. Then both ends rise together over whatever stands between,
 * and where the chart has no more room for that the lower end alone comes up.
 */
export function arrowEnds(
  points: readonly Point[],
  from: Point,
  to: Point,
  half: number,
  want: number,
  ceiling: number,
): { ends: [Point, Point]; short: number } {
  const [high, low] = from.y <= to.y ? [from, to] : [to, from];
  const own = points.reduce((need, p) => (Math.abs(p.x - high.x) < 0.5 ? Math.max(need, high.y - p.y) : need), 0);
  // Twice the air over its own column where there is room for it: the arrowhead stands there.
  const base = Math.max(own, Math.min(Math.max(want, own + want / 4), high.y - ceiling));
  const top = { x: high.x, y: high.y - base };
  const end = { x: low.x, y: low.y - base };
  /** Brings the lower end up until the line misses every point within `reach` of the higher one. */
  const tilt = (reach: number) => {
    for (const p of points) {
      const away = Math.abs(p.x - top.x);
      if (away >= 0.5 && away <= reach + 0.5 && p.y > top.y)
        end.y = Math.min(end.y, top.y + ((p.y - top.y) * Math.abs(low.x - high.x)) / away);
    }
  };
  tilt(half);
  // Tilted like that it points better from its full height.
  const wish = end.y < low.y - base - 1 ? want - base : 0;
  const slope = (end.y - top.y) / (end.x - top.x);
  const rise = points.reduce((need, p) => Math.max(need, top.y + slope * (p.x - top.x) - p.y), 0);
  const lift = Math.min(rise, Math.max(0, top.y - ceiling));
  top.y -= lift;
  end.y -= lift;
  tilt(Infinity);
  return { ends: high === from ? [top, end] : [end, top], short: Math.max(wish, rise - lift, ceiling - top.y, 0) };
}

/** The growth caption where other text still stands on it after every legal move: a chart too small for both keeps its numbers. */
export function coveredGrowthCaption(nodes: readonly SceneNode[]): Set<SceneNode> {
  const cap = nodes.find((n) => n.kind === "text" && n.name === "cagr-label");
  if (cap?.kind !== "text") return new Set();
  const box = tightBox(cap);
  const covered = nodes.some((n) => n.kind === "text" && n.text && n !== cap && overlaps(box, tightBox(n)));
  return new Set(covered ? [cap] : []);
}
