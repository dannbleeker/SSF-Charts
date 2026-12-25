import type { RectNode, SceneNode, TextNode } from "./scene";
import { maxOf, minOf } from "./agg";
import { alphaOf } from "./color";
import { BoxHash, gridCellRobust } from "./grid";
import { MIN_LABEL_FS } from "./layout/frame";
import { overlaps, segmentHitsBox, tightBox, type Box } from "./collide";

/** The air kept between a name and a shape or text it is placed beside, in points. */
const AIR = 2;

/** A quarter of a line at a time, at most twenty lines down a band. */
const MAX_ROWS = 80;

/** A filled shape drawn after the bands, which can hide a name: where it is in the draw order and its exact hit. */
interface Mark {
  box: Box;
  at: number;
  hits: (b: Box) => boolean;
}

const paints = (fill: string | undefined): fill is string =>
  !!fill && fill !== "none" && fill !== "transparent" && alphaOf(fill) >= 0.5;

/** Whether the point is inside the polygon (even-odd). */
function insidePolygon(pts: { x: number; y: number }[], x: number, y: number): boolean {
  let inside = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const a = pts[i];
    const b = pts[j];
    if (a.y > y !== b.y > y && x < ((b.x - a.x) * (y - a.y)) / (b.y - a.y) + a.x) inside = !inside;
  }
  return inside;
}

/** A polygon covers a box when an edge crosses it or the polygon holds it whole: a violin's box is wider than the violin. */
function polygonHitsBox(pts: { x: number; y: number }[], b: Box): boolean {
  for (let i = 0; i < pts.length; i++) {
    const p = pts[i];
    const q = pts[(i + 1) % pts.length];
    if (segmentHitsBox(p.x, p.y, q.x, q.y, b)) return true;
  }
  return insidePolygon(pts, b.x, b.y);
}

/**
 * What a name paints inside its text box: the box is a line and a quarter tall for the ascenders and descenders, and a
 * shape that only brushes its edge (a column's top against the line's foot) does not hide a letter.
 */
const paint = (b: Box): Box => ({
  x: b.x + 0.5,
  y: b.y + 0.16 * b.h + 0.5,
  w: Math.max(0, b.w - 1),
  h: Math.max(0, 0.81 * b.h - 1),
});

const boxMark = (box: Box, at: number): Mark => ({ box, at, hits: (b) => overlaps(b, box) });

/** The shapes of a scene that hide what is under them, in draw order. A band stripe and what is not painted are not. */
function dataMarks(nodes: SceneNode[]): Mark[] {
  const out: Mark[] = [];
  nodes.forEach((n, at) => {
    if (/^band-\d+$/.test(n.name ?? "")) return;
    if (n.kind === "rect" && paints(n.fill) && n.w > 0 && n.h > 0) out.push(boxMark(n, at));
    else if (n.kind === "chevron" && paints(n.fill)) out.push(boxMark(n, at));
    else if (n.kind === "ellipse" && paints(n.fill))
      out.push(boxMark({ x: n.cx - n.rx, y: n.cy - n.ry, w: 2 * n.rx, h: 2 * n.ry }, at));
    else if (n.kind === "symbol" && paints(n.fill))
      out.push(boxMark({ x: n.cx - n.size, y: n.cy - n.size, w: 2 * n.size, h: 2 * n.size }, at));
    else if (n.kind === "wedge" && paints(n.fill))
      out.push(boxMark({ x: n.cx - n.r, y: n.cy - n.r, w: 2 * n.r, h: 2 * n.r }, at));
    else if (n.kind === "polygon" && n.points.length > 2 && paints(n.fill) && (n.fillOpacity ?? 1) >= 0.5) {
      const xs = n.points.map((p) => p.x);
      const ys = n.points.map((p) => p.y);
      const x = minOf(xs);
      const y = minOf(ys);
      const pts = n.points;
      out.push({ box: { x, y, w: maxOf(xs) - x, h: maxOf(ys) - y }, at, hits: (b) => polygonHitsBox(pts, b) });
    }
  });
  return out;
}

/**
 * The first place a box of `own`'s size can stand in the stripe, the top row first and a quarter of a line lower
 * each time, that `struck` does not reach. Along a row it tries the stripe's left end, middle and right end, then the start
 * and the end of every run `spans` leaves free: the gap over a low column is such a run.
 */
function firstPlace(
  stripe: RectNode,
  own: Box,
  struck: (b: Box) => boolean,
  spans: (row: Box) => [number, number][],
): { x: number; y: number } | undefined {
  // A name wider than its band would leave it, and so would its plate: it stays where it is.
  if (own.w + 6 > stripe.w) return undefined;
  const lo = stripe.x + 3;
  const hi = stripe.x + stripe.w - 3;
  for (let row = 0; row < MAX_ROWS; row++) {
    const y = stripe.y + 1 + (row * own.h) / 4;
    if (y + own.h > stripe.y + stripe.h) break;
    const xs = [lo, (lo + hi - own.w) / 2, hi - own.w];
    let at = lo;
    const free = (from: number, to: number) => {
      if (to - from >= own.w) xs.push(from, to - own.w);
    };
    for (const [a, b] of spans({ x: lo, y, w: hi - lo, h: own.h })) {
      if (a > at) free(at, a);
      at = Math.max(at, b);
    }
    free(at, hi);
    const x = xs.find((cx) => !struck({ x: cx, y, w: own.w, h: own.h }));
    if (x !== undefined) return { x, y };
  }
  return undefined;
}

/**
 * A band's name is decoration: secondary text that labels a stripe of the
 * background, and it sits where the stripe STARTS, wherever the data is. A
 * stacked sample with a y band from 7 to 22 drew "Target zone" straight through
 * the first category's value label, and a clustered one with a band over the
 * middle values drew "Tar" and lost the rest under the first column: the bands
 * are drawn BEHIND the data.
 *
 * The data text, the arrows and their captions come first and nothing of theirs
 * moves for a name. A name that text, an arrow or a data mark (a column, an area
 * slice, a violin, a box, a marker) covers takes the first clear place in its own
 * stripe, along the top and then a quarter of a line lower, and so on down.
 * Where there is none and only text or an arrow is in the way it is made SMALLER
 * until it clears them, down to the label floor, and where it cannot it is left
 * out. Where data covers it everywhere (a 100% stack fills the whole stripe) it is
 * drawn in FRONT of the data instead, at the top left of its stripe clear of other
 * text, on a small plate in the stripe's own colour. A name that is clear stays
 * where it is, and of two names that meet, the one that settles later yields.
 *
 * Mutates the surviving names' position and font size in place (their box moves
 * with it, like the layout's own fit), puts a plated name and its plate last in
 * `nodes`, and returns the names to drop.
 */
export function settleBandLabels(nodes: SceneNode[]): Set<SceneNode> {
  const drop = new Set<SceneNode>();
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const bands = texts.filter((t) => /^band-label-/.test(t.name ?? ""));
  if (!bands.length) return drop;
  const boxes = texts.filter((t) => !/^band-label-/.test(t.name ?? "")).map(tightBox);
  const standing = new BoxHash<Box>(gridCellRobust(boxes));
  for (const b of boxes) standing.insert(b, b);
  const arrows = nodes.filter(
    (n) => n.kind === "line" && /^(?:cagr-line|diff-line|callout-tail-\d+)$/.test(n.name ?? ""),
  );
  const marks = dataMarks(nodes);
  const covering = new BoxHash<Mark>(gridCellRobust(marks.map((m) => m.box)));
  for (const m of marks) covering.insert(m.box, m);

  const textStruck = (b: Box) => standing.some(b, (o) => overlaps(b, o));
  const arrowStruck = (b: Box) => arrows.some((l) => l.kind === "line" && segmentHitsBox(l.x1, l.y1, l.x2, l.y2, b));
  const spans = (row: Box, after: number): [number, number][] => {
    const out: [number, number][] = [];
    const add = (o: Box) => {
      if (overlaps(row, o)) out.push([o.x - AIR, o.x + o.w + AIR]);
      return false;
    };
    standing.some(row, add);
    if (after >= 0) covering.some(paint(row), (m) => m.at > after && add(m.box));
    return out.sort((a, b) => a[0] - b[0]);
  };

  const plated: { label: TextNode; plate: RectNode }[] = [];
  for (const band of bands) {
    const stripeAt = nodes.findIndex((n) => n.kind === "rect" && n.name === band.name!.replace("band-label-", "band-"));
    const stripe = stripeAt >= 0 ? (nodes[stripeAt] as RectNode) : undefined;
    const markStruck = (b: Box) => {
      const ink = paint(b);
      return covering.some(ink, (m) => m.at > stripeAt && overlaps(ink, m.box) && m.hits(ink));
    };
    const settle = (b: Box) => standing.insert(b, b);
    const own = tightBox(band);
    const text = textStruck(own);
    const hidden = markStruck(own);
    if (!text && !hidden && !arrowStruck(own)) {
      settle(own);
      continue;
    }
    const put = (at: { x: number; y: number }, box: Box) => {
      band.x = at.x;
      band.y = at.y;
      if (stripe) band.w = Math.max(box.w + 4, stripe.x + stripe.w - 3 - at.x);
      settle({ ...at, w: box.w, h: box.h });
    };
    if (stripe) {
      const all = (b: Box) => textStruck(b) || arrowStruck(b) || markStruck(b);
      const spot = firstPlace(stripe, own, all, (row) => spans(row, stripeAt));
      if (spot) {
        put(spot, own);
        continue;
      }
      if (hidden) {
        const clearOfText = (b: Box) => textStruck(b) || arrowStruck(b);
        const front = fitSmaller(band, (b) => firstPlace(stripe, b, clearOfText, (row) => spans(row, -1)));
        if (front) {
          put(front.at, front.box);
          const { x, y } = front.at;
          const plate: RectNode = {
            kind: "rect",
            x: x - AIR,
            y: y - 1,
            w: front.box.w + 2 * AIR,
            h: front.box.h + 2,
            fill: stripe.fill,
            name: band.name!.replace("band-label-", "band-plate-"),
          };
          plated.push({ label: band, plate });
          continue;
        }
      }
    }
    // An arrow alone is not worth a smaller name; text in the way and no clear place is: smaller, clear of the arrows too.
    if (!text) {
      settle(own);
      continue;
    }
    const shrunk = fitSmaller(band, (b) => (textStruck(b) || arrowStruck(b) ? undefined : b));
    if (shrunk) settle(shrunk.box);
    else drop.add(band);
  }
  if (plated.length) bringToFront(nodes, plated);
  return drop;
}

/** The first font size from the name's own down to the label floor at which `find` has a place for it, or nothing. */
function fitSmaller<P extends { x: number; y: number }>(
  band: TextNode,
  find: (own: Box) => P | undefined,
): { at: P; box: Box } | undefined {
  const fs0 = band.fontSize;
  const h0 = band.h;
  for (let fs = fs0; ; fs -= 0.5) {
    band.fontSize = fs;
    band.h = h0 * (fs / fs0);
    const box = tightBox(band);
    const at = find(box);
    if (at) return { at, box };
    if (fs - 0.5 < MIN_LABEL_FS) break;
  }
  band.fontSize = fs0;
  band.h = h0;
  return undefined;
}

/** Each plate and its name last in `nodes`, the name over the plate, both over the data. */
function bringToFront(nodes: SceneNode[], plated: { label: TextNode; plate: RectNode }[]): void {
  const moved = new Set<SceneNode>(plated.map((p) => p.label));
  let kept = 0;
  for (const n of nodes) if (!moved.has(n)) nodes[kept++] = n;
  nodes.length = kept;
  for (const p of plated) nodes.push(p.plate, p.label);
}
