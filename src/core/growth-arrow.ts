import { isDataMark, overlaps, segmentHitsBox, tightBox, type Box } from "./collide";
import { BoxHash, gridCellRobust } from "./grid";
import type { SceneNode } from "./scene";
import { dataMarks, paint } from "./band-labels";

/** The text a growth arrow keeps off: the numbers, and the unit over the plot. Not the names, or a callout, which finds its own place. */
const NUMBER =
  /^((total|label|combo-label|median-label|target-gap-label|value-line-label)-|grand-total$|diff-label$|value-axis-title$)/;
/** The strokes data is drawn with, error bars and targets included. */
const STROKE = /^(line|combo-line|error|target|whisker|cap|wick)-/;

export interface Point {
  x: number;
  y: number;
}

/**
 * What a growth arrow between two anchors has to pass over: `tops`, and both top corners of every mark and number, with their air.
 * The number the arrow points at gets `head`, the reach of the arrowhead to either side of the line; the one a falling arrow
 * starts over gets as much right under the start, so a steep fall has room to clear the number's end (a rising one would be flattened by it).
 */
export function underArrow(
  drawn: readonly SceneNode[],
  tops: readonly Point[],
  from: Point,
  to: Point,
  fs: number,
  head: number,
): Point[] {
  const [x1, x2] = [from.x, to.x];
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
      // Its corners as well, where the head reaches them.
      if (b.x <= x2 && b.x + b.w >= x2)
        for (const x of [b.x, x2, b.x + b.w])
          if (x >= lo && x <= hi && Math.abs(x - x2) <= head) out.push({ x, y: b.y - head });
      if (from.y <= to.y && b.x <= x1 && b.x + b.w >= x1) out.push({ x: x1, y: b.y - head });
    } else if (isDataMark(n)) add(n, { x: n.x + n.w, y: n.y }, fs * 0.4);
    else if (n.kind === "line" && STROKE.test(n.name ?? "")) add({ x: n.x1, y: n.y1 }, { x: n.x2, y: n.y2 }, fs * 0.4);
    else if (n.kind === "polygon" && /^violin-/.test(n.name ?? ""))
      n.points.forEach((p, i) => add(p, n.points[(i + 1) % n.points.length], fs * 0.4));
  }
  return out;
}

/**
 * Where the two ends of the growth arrow stand, how much room over the plot it is `short` of, and whether it is `clear` of all it passes.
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
): { ends: [Point, Point]; short: number; clear: boolean } {
  const [high, low] = from.y <= to.y ? [from, to] : [to, from];
  const own = points.reduce((need, p) => (Math.abs(p.x - high.x) < 0.5 ? Math.max(need, high.y - p.y) : need), 0);
  // Twice the air over its own column where there is room for it: the arrowhead stands there.
  const full = Math.max(want, own + want / 4);
  const base = Math.max(own, Math.min(full, high.y - ceiling));
  const top = { x: high.x, y: high.y - base };
  const end = { x: low.x, y: low.y - base };
  /** Brings the lower end up until the line misses every point within `reach` of the higher one. */
  const tilt = (reach: number) => {
    for (const p of points) {
      const away = Math.abs(p.x - top.x);
      if (away >= 0.5 && away <= reach + 0.5 && p.y >= top.y)
        end.y = Math.min(end.y, top.y + ((p.y - top.y) * Math.abs(low.x - high.x)) / away);
    }
  };
  tilt(half);
  // Tilted like that it points better from its full height.
  const wish = end.y < low.y - base - 1 ? full - base : 0;
  const slope = (end.y - top.y) / (end.x - top.x);
  const rise = points.reduce((need, p) => Math.max(need, top.y + slope * (p.x - top.x) - p.y), 0);
  const lift = Math.min(rise, Math.max(0, top.y - ceiling));
  top.y -= lift;
  end.y -= lift;
  tilt(Infinity);
  const at = (x: number) => top.y + ((end.y - top.y) * (x - top.x)) / (end.x - top.x);
  const clear = top.y >= ceiling - 0.5 && points.every((p) => at(p.x) <= p.y + 0.5);
  return {
    ends: high === from ? [top, end] : [end, top],
    short: Math.max(wish, rise - lift, ceiling - top.y, 0),
    clear,
  };
}

/**
 * The growth caption, drawn over the middle of its arrow, where that place is taken: the nearest one along the arrow, over it or
 * under it, that is clear of all other text and of the arrow, and of the data, the value lines and the difference levels where it can be. Where
 * there is none, a chart too small for both, it is the one to go (returned for `buildChart` to take out). A callout is not in its way: that moves off the caption.
 */
export function settleGrowthCaption(nodes: readonly SceneNode[], canvasW: number, canvasH: number): Set<SceneNode> {
  const cap = nodes.find((n) => n.kind === "text" && n.name === "cagr-label");
  if (cap?.kind !== "text") return new Set();
  const texts: Box[] = [];
  for (const n of nodes)
    if (n.kind === "text" && n.text && n !== cap && !/^(callout-text|band-label)-/.test(n.name ?? ""))
      texts.push(tightBox(n));
  const home = tightBox(cap);
  const levels = nodes.filter((n) => n.kind === "line" && /^diff-level(-to)?$/.test(n.name ?? ""));
  const marks = dataMarks(nodes.filter((n) => !n.name?.startsWith("callout-")));
  const drawn = new BoxHash<(typeof marks)[number]>(gridCellRobust(marks.map((m) => m.box)));
  for (const m of marks) drawn.insert(m.box, m);
  /** On the data or a level line (`dataMarks` counts the value lines). */
  const onInk = (b: Box) =>
    levels.some((l) => l.kind === "line" && segmentHitsBox(l.x1, l.y1, l.x2, l.y2, b)) ||
    drawn.some(paint(b), (m) => overlaps(paint(b), m.box) && m.hits(paint(b)));
  const arrow = nodes.find((n) => n.kind === "line" && n.name === "cagr-line");
  // An arrow lifted to the top of the canvas leaves its caption no room over it.
  const struck = arrow?.kind === "line" && segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, paint(home));
  const homeClear = !struck && !texts.some((b) => overlaps(home, b));
  if (homeClear && !onInk(home)) return new Set();
  if (arrow?.kind !== "line") return new Set(homeClear ? [] : [cap]);
  const taken = new BoxHash<Box>(gridCellRobust(texts));
  for (const b of texts) taken.insert(b, b);
  const [lo, hi] = arrow.x1 < arrow.x2 ? [arrow.x1, arrow.x2] : [arrow.x2, arrow.x1];
  const yAt = (x: number) =>
    arrow.y1 + ((arrow.y2 - arrow.y1) * (Math.max(lo, Math.min(hi, x)) - arrow.x1)) / (arrow.x2 - arrow.x1);
  const homeX = home.x + home.w / 2;
  const gap = Math.max(4, yAt(homeX) - (home.y + home.h));
  const reach = (hi - lo + home.w) / 2;
  /** The nearest place that is clear of all but the data and the levels: taken where no place is clear of those as well. */
  let second: Box | undefined = homeClear ? home : undefined;
  const put = (at: Box) => {
    cap.x += at.x - home.x;
    cap.y += at.y - home.y;
    return new Set<SceneNode>();
  };
  for (let off = 0; off <= reach; off += cap.fontSize / 4)
    for (const cx of off ? [homeX + off, homeX - off] : [homeX])
      for (const y of [home.y, yAt(cx) - gap - home.h, home.y - home.h, yAt(cx) + gap]) {
        const at = { x: cx - home.w / 2, y, w: home.w, h: home.h };
        if (at.x < 0 || at.y < 0 || at.x + at.w > canvasW || at.y + at.h > canvasH) continue;
        // Past the arrow's end it reads as a number of the column it stands at.
        if (at.x + at.w < lo || at.x > hi) continue;
        const pad = { x: at.x - 1, y: at.y - 1, w: at.w + 2, h: at.h + 2 };
        if (taken.some(at, (b) => overlaps(at, b)) || segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, pad))
          continue;
        if (onInk(at)) {
          second ??= at;
          continue;
        }
        return put(at);
      }
  return second ? put(second) : new Set([cap]);
}
