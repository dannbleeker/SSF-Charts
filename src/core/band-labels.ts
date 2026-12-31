import type { RectNode, SceneNode, TextNode } from "./scene";
import { maxOf, minOf } from "./agg";
import { alphaOf, flatOver } from "./color";
import { textWidth } from "./scene";
import { BoxHash, gridCellRobust } from "./grid";
import { MIN_LABEL_FS } from "./layout/frame";
import { overlaps, segmentHitsBox, tightBox, trimCalloutTails, type Box } from "./collide";

/** The air kept between a name and a shape or text it is placed beside, in points. */
const AIR = 2;

/** A quarter of a line at a time, at most twenty lines down a band. */
const MAX_ROWS = 80;

/** The rows (and every sixty-four marks read for one) a chart's names may try between them, so a config with hundreds of bands cannot freeze the pane. */
const MAX_TRIES = 1000;

/** The name as it is painted: its box is cut to the band's width, its ink is not. */
export const inkBox = (n: TextNode): Box => ({ ...tightBox(n), w: textWidth(n.text, n.fontSize, n.bold) });

/** A filled shape drawn after the bands, which can hide a name: where it is in the draw order and its exact hit. */
export interface Mark {
  box: Box;
  at: number;
  hits: (b: Box) => boolean;
}

const paints = (fill: string | undefined): fill is string =>
  !!fill && fill !== "none" && fill !== "transparent" && alphaOf(fill) >= 0.5;

/** Whether the point is inside the polygon (even-odd). */
export function insidePolygon(pts: { x: number; y: number }[], x: number, y: number): boolean {
  let inside = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const a = pts[i];
    const b = pts[j];
    if (a.y > y !== b.y > y && x < ((b.x - a.x) * (y - a.y)) / (b.y - a.y) + a.x) inside = !inside;
  }
  return inside;
}

/** A polygon covers a box when an edge crosses it or the polygon holds it whole (a violin's bounding box is wider than the violin). */
function polygonHitsBox(pts: { x: number; y: number }[], b: Box): boolean {
  for (let i = 0; i < pts.length; i++) {
    const p = pts[i];
    const q = pts[(i + 1) % pts.length];
    if (segmentHitsBox(p.x, p.y, q.x, q.y, b)) return true;
  }
  return insidePolygon(pts, b.x, b.y);
}

/** What a name paints inside its text box: the box is a line and a quarter tall, so a shape that only brushes its edge hides no letter. */
export const paint = (b: Box): Box => ({
  x: b.x + 0.5,
  y: b.y + 0.16 * b.h + 0.5,
  w: Math.max(0, b.w - 1),
  h: Math.max(0, 0.81 * b.h - 1),
});

/** Lines that are not the data's: the axes and gridlines, the guides, the arrows (settled apart) and the spokes. */
const NOT_DATA_LINE =
  /^(?:gridline|baseline|tick|spoke|x-line|y-line|diff-level|cagr-line|diff-line|callout-tail)|axis/;

const boxMark = (box: Box, at: number): Mark => ({ box, at, hits: (b) => overlaps(b, box) });

/** The shapes and lines of a scene that hide what is under them, in draw order. A band stripe and what is not painted are not. */
export function dataMarks(nodes: SceneNode[]): Mark[] {
  const out: Mark[] = [];
  nodes.forEach((n, at) => {
    if (/^band-\d+$/.test(n.name ?? "")) return;
    if (n.kind === "line") {
      if (NOT_DATA_LINE.test(n.name ?? "")) return;
      const half = (n.strokeWidth ?? 1) / 2;
      const box = {
        x: Math.min(n.x1, n.x2) - half,
        y: Math.min(n.y1, n.y2) - half,
        w: Math.abs(n.x2 - n.x1) + 2 * half,
        h: Math.abs(n.y2 - n.y1) + 2 * half,
      };
      out.push({
        box,
        at,
        hits: (b) =>
          segmentHitsBox(n.x1, n.y1, n.x2, n.y2, {
            x: b.x - half,
            y: b.y - half,
            w: b.w + 2 * half,
            h: b.h + 2 * half,
          }),
      });
      return;
    }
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
  room: { width: number; tries: number },
): { x: number; y: number } | undefined {
  const lo = stripe.x + 3;
  const hi = stripe.x + stripe.w - 3;
  // A name wider than its band spills over its edge: from the left edge if it fits the canvas, else to the right edge.
  const wide = own.w + 6 > stripe.w;
  for (let row = 0; row < MAX_ROWS; row++) {
    const y = stripe.y + 1 + (row * own.h) / 4;
    if (y + own.h > stripe.y + stripe.h || room.tries-- <= 0) break;
    const xs = wide
      ? [lo, hi - own.w].filter((x) => x >= 0 && x + own.w <= room.width)
      : [lo, (lo + hi - own.w) / 2, hi - own.w];
    let at = lo;
    const free = (from: number, to: number) => {
      if (to - from >= own.w) xs.push(from, to - own.w);
    };
    if (!wide) {
      for (const [a, b] of spans({ x: lo, y, w: hi - lo, h: own.h })) {
        if (a > at) free(at, a);
        at = Math.max(at, b);
      }
      free(at, hi);
    }
    const x = xs.find((cx) => !struck({ x: cx, y, w: own.w, h: own.h }));
    if (x !== undefined) return { x, y };
  }
  return undefined;
}

/** The box a plate paints round a name: what has to be clear of other text, and no less than what is drawn. */
const platedBox = (b: Box): Box => ({ x: b.x - AIR, y: b.y - 1, w: b.w + 2 * AIR, h: b.h + 2 });

/** The plate under a name drawn in front of the data: as wide as the name, inside the canvas and the stripe. */
function plateOf(band: TextNode, name: Box, stripe: RectNode, width: number, background: unknown): RectNode {
  const p = platedBox(name);
  const [x0, x1] = [Math.max(0, p.x), Math.min(width, p.x + p.w)];
  const [y0, y1] = [Math.max(stripe.y, p.y), Math.min(stripe.y + stripe.h, p.y + p.h)];
  return {
    kind: "rect",
    x: x0,
    y: y0,
    w: x1 - x0,
    h: y1 - y0,
    fill: flatOver(stripe.fill, background),
    name: band.name!.replace("band-label-", "band-plate-"),
  };
}

/** What a plate may not paint over besides the settled names: the digits of every other text, and the callouts' boxes. */
function plateKeepsOff(nodes: SceneNode[], others: TextNode[]): BoxHash<Box> {
  // The digits alone: a text's box holds its line spacing over and under them.
  const inks = others.map((t) => {
    const b = tightBox(t);
    return { ...b, y: b.y + t.fontSize * 0.265, h: b.h - t.fontSize * 0.53 };
  });
  const inked = new BoxHash<Box>(gridCellRobust(inks));
  for (const b of inks) inked.insert(b, b);
  // A callout's box is opaque: a plate may not cut into it.
  for (const n of nodes) if (n.kind === "rect" && /^callout-box-/.test(n.name ?? "")) inked.insert(n, n);
  return inked;
}

/** The arrows, a broken axis and the callouts' tails as these will be drawn: `trimCalloutTails` shortens them after the names settle. */
function strokesAsDrawn(nodes: SceneNode[]): SceneNode[] {
  // Without the band names, which have no place yet for a tail to stop at.
  const copy = nodes
    .filter((n) => !/^band-label-/.test(n.name ?? ""))
    .map((n) => (n.kind === "line" && /^callout-tail-/.test(n.name ?? "") ? { ...n } : n));
  const cut = trimCalloutTails(copy);
  return copy.filter(
    (n) => !cut.has(n) && /^(?:cagr-line|diff-line|callout-tail-\d+|axis-break-(?:lo|hi))$/.test(n.name ?? ""),
  );
}

/**
 * A band's name is secondary text that sits where its stripe STARTS, and the bands are drawn BEHIND
 * the data, so data can hide it. The data text, the arrows and their captions come first and
 * nothing of theirs moves for a name. A name that text, an arrow or a data mark covers takes the
 * first clear place in its own stripe, along the top and then a quarter of a line lower, and so on
 * down. Where there is none and only text or an arrow is in the way it is made SMALLER until it
 * clears them, down to the label floor, and where it cannot it is left out. Where data covers it
 * everywhere (a 100% stack fills the whole stripe) it is drawn in FRONT of the data instead, at the
 * top left of its stripe clear of other text, on a small plate in the stripe's own colour. A name that
 * is clear stays where it is, and of two names that meet, the one that settles later yields.
 *
 * Mutates the surviving names' position and font size in place (their box moves
 * with it, like the layout's own fit), puts a plated name and its plate last in
 * `nodes`, and returns the names to drop.
 */
export function settleBandLabels(nodes: SceneNode[], width: number, background: unknown): Set<SceneNode> {
  const drop = new Set<SceneNode>();
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const bands = texts.filter((t) => /^band-label-/.test(t.name ?? ""));
  if (!bands.length) return drop;
  const others = texts.filter((t) => !/^band-label-/.test(t.name ?? ""));
  const boxes = others.map(tightBox);
  const inked = plateKeepsOff(nodes, others);
  const inkUnder = (b: Box) => inked.some(b, (o) => overlaps(b, o));
  const standing = new BoxHash<Box>(gridCellRobust(boxes));
  for (const b of boxes) standing.insert(b, b);
  const arrows = strokesAsDrawn(nodes);
  const marks = dataMarks(nodes);
  const covering = new BoxHash<Mark>(gridCellRobust(marks.map((m) => m.box)));
  for (const m of marks) covering.insert(m.box, m);

  const room = { width, tries: MAX_TRIES };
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
    // Reading thousands of marks for one row is charged against the try budget.
    room.tries -= Math.floor(out.length / 64);
    return out.sort((a, b) => a[0] - b[0]);
  };

  const plated: { label: TextNode; plate: RectNode }[] = [];
  const stripes = new Map<string, number>();
  nodes.forEach((n, at) => {
    if (n.kind === "rect" && /^band-\d+$/.test(n.name ?? "")) stripes.set(n.name!, at);
  });
  for (const band of bands) {
    const stripeAt = stripes.get(band.name!.replace("band-label-", "band-")) ?? -1;
    const stripe = stripeAt >= 0 ? (nodes[stripeAt] as RectNode) : undefined;
    const markStruck = (b: Box) => {
      const ink = paint(b);
      return covering.some(ink, (m) => m.at > stripeAt && overlaps(ink, m.box) && m.hits(ink));
    };
    // A settled name, or its plate, is kept off by every later name and plate.
    const settle = (b: Box) => {
      standing.insert(b, b);
      inked.insert(b, b);
    };
    const own = inkBox(band);
    const text = textStruck(own);
    const hidden = markStruck(own);
    if (!text && !hidden && !arrowStruck(own)) {
      settle(own);
      continue;
    }
    const put = (at: { x: number; y: number }, box: Box) => {
      band.x = at.x;
      band.y = at.y;
      if (stripe) band.w = Math.min(Math.max(box.w + 4, stripe.x + stripe.w - 3 - at.x), Math.max(box.w, width - at.x));
      settle({ ...at, w: box.w, h: box.h });
    };
    if (stripe) {
      const all = (b: Box) => textStruck(b) || arrowStruck(b) || markStruck(b);
      const spot = firstPlace(stripe, own, all, (row) => spans(row, stripeAt), room);
      if (spot) {
        put(spot, own);
        continue;
      }
      if (hidden) {
        // The plate is wider and taller than the name: it may lie over another text's line spacing, never over its ink.
        const clearOfText = (b: Box) => textStruck(b) || inkUnder(platedBox(b)) || arrowStruck(platedBox(b));
        const front = fitSmaller(band, (b) => firstPlace(stripe, b, clearOfText, (row) => spans(row, -1), room));
        if (front) {
          put(front.at, front.box);
          const plate = plateOf(band, { ...front.at, w: front.box.w, h: front.box.h }, stripe, width, background);
          settle(plate);
          plated.push({ label: band, plate });
          continue;
        }
        // Hidden and nowhere to go: left out rather than left unreadable (unless the tries ran out, and it stays).
        if (room.tries > 0) {
          drop.add(band);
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
    const box = inkBox(band);
    const at = find(box);
    if (at) return { at, box };
    if (fs - 0.5 < MIN_LABEL_FS) break;
  }
  band.fontSize = fs0;
  band.h = h0;
  return undefined;
}

/** Each plate and its name last in `nodes`, the name over the plate, both over the data. */
export function bringToFront(nodes: SceneNode[], plated: { label: TextNode; plate: RectNode }[]): void {
  const moved = new Set<SceneNode>(plated.map((p) => p.label));
  let kept = 0;
  for (const n of nodes) if (!moved.has(n)) nodes[kept++] = n;
  nodes.length = kept;
  for (const p of plated) nodes.push(p.plate, p.label);
}
