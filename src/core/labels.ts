/**
 * Greedy point-label placement (the flavor of problem think-cell's scatter
 * labeling algorithm solves): try candidate positions around each anchor,
 * keep the first that collides with nothing already placed; hide otherwise.
 * Points are processed as given (callers can pre-sort by importance).
 */

import { BoxHash, gridCellRobust } from "./grid";

export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Something a label keeps clear of. `round`: only the circle in the box is there, so its corners are free. */
export interface Obstacle extends Box {
  round?: boolean;
}

export interface LabelRequest {
  /** Anchor point the label belongs to. */
  cx: number;
  cy: number;
  /** Keep-out radius around the anchor (marker size). */
  r: number;
  w: number;
  h: number;
}

export interface PlacedLabel {
  index: number;
  box: Box;
  /** Which candidate slot won (for debugging/tests). */
  slot: number;
}

const overlaps = (a: Box, b: Box) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;

/** Whether a label's box meets an obstacle; `lenient` leaves the corners round a round one free. */
function meets(box: Box, o: Obstacle, lenient: boolean): boolean {
  if (!overlaps(box, o) || !o.round || !lenient) return overlaps(box, o);
  const [cx, cy] = [o.x + o.w / 2, o.y + o.h / 2];
  const [x, y] = [Math.max(box.x, Math.min(cx, box.x + box.w)), Math.max(box.y, Math.min(cy, box.y + box.h))];
  return Math.hypot(x - cx, y - cy) < o.w / 2;
}

/**
 * The most box-against-box tests the placements that share one of these may spend together: 4096 points on one spot took 8 s. The
 * labels not reached are hidden. A chart that places its labels in several passes hands all of them the same one.
 */
export const placeBudget = (tests = 15_000_000): { left: number } => ({ left: tests });

/** The gap of the last four candidates: a label's box is a line and a half tall, so its ink stands clear of a mark with less. */
const SNUG = 0.5;

/**
 * Candidate offsets: E, W, N, S, NE, NW, SE, SW of the anchor, with `snug` E, W, N, S again closer in. With `flush` all of
 * these again, `lenient`, and then flush with the anchor on each side of the mark, half a label to one way or the other: beside a
 * neighbour that takes the middle.
 */
function candidates(req: LabelRequest, pad: number, snug: boolean, flush: boolean): { box: Box; lenient: boolean }[] {
  const { cx, cy, r, w, h } = req;
  const d = r + pad;
  const s = r + Math.min(pad, SNUG);
  const places = [
    { x: cx + d, y: cy - h / 2, w, h },
    { x: cx - d - w, y: cy - h / 2, w, h },
    { x: cx - w / 2, y: cy - d - h, w, h },
    { x: cx - w / 2, y: cy + d, w, h },
    { x: cx + d * 0.8, y: cy - d * 0.8 - h, w, h },
    { x: cx - d * 0.8 - w, y: cy - d * 0.8 - h, w, h },
    { x: cx + d * 0.8, y: cy + d * 0.8, w, h },
    { x: cx - d * 0.8 - w, y: cy + d * 0.8, w, h },
    { x: cx + s, y: cy - h / 2, w, h },
    { x: cx - s - w, y: cy - h / 2, w, h },
    { x: cx - w / 2, y: cy - s - h, w, h },
    { x: cx - w / 2, y: cy + s, w, h },
  ];
  const usual = (snug ? places : places.slice(0, 8)).map((box) => ({ box, lenient: false }));
  if (!flush) return usual;
  const beside = [cy - d - h, cy + d]
    .flatMap((y) => [cx - w, cx].map((x) => ({ x, y, w, h })))
    .concat([cx + d, cx - d - w].flatMap((x) => [cy - h, cy].map((y) => ({ x, y, w, h }))));
  return [...usual, ...[...usual.map((u) => u.box), ...beside].map((box) => ({ box, lenient: true }))];
}

/**
 * Place labels greedily. `bounds` clips candidates to the plot; `obstacles`
 * are boxes that must stay clear (e.g. all markers). Returns only the labels
 * that found a spot — the rest are hidden, as think-cell does when a chart
 * gets too dense. `snug` also tries places closer to the mark, to keep a label off what it should not cover, and
 * `flush` the places half beside it and in the free corners round a round mark, for one that has no other clear of the obstacles.
 */
export function placeLabels(
  requests: LabelRequest[],
  bounds: Box,
  obstacles: Obstacle[] = [],
  pad = 2,
  snug = false,
  flush = false,
  tests = placeBudget(),
): PlacedLabel[] {
  const placed: PlacedLabel[] = [];
  // Spatial hash over the taken boxes so a dense scatter's candidate test stays
  // near-linear instead of scanning every placed label/marker (the old
  // `taken.some(...)` was 8·n² across all points). The exact `meets` test
  // still decides, so placement is byte-identical to the full scan.
  const cell = gridCellRobust([...obstacles, ...requests.map((r) => ({ w: r.w, h: r.h }))]);
  const taken = new BoxHash<Obstacle>(cell);
  for (const o of obstacles) taken.insert(o, o);
  requests.forEach((req, index) => {
    if (tests.left < 0) return;
    const options = candidates(req, pad, snug, flush);
    for (let slot = 0; slot < options.length; slot++) {
      const { box, lenient } = options[slot];
      if (
        box.x < bounds.x ||
        box.y < bounds.y ||
        box.x + box.w > bounds.x + bounds.w ||
        box.y + box.h > bounds.y + bounds.h
      ) {
        continue;
      }
      if (taken.some(box, (t) => (tests.left--, meets(box, t, lenient)))) continue;
      placed.push({ index, box, slot });
      taken.insert(box, box);
      return;
    }
  });
  return placed;
}
