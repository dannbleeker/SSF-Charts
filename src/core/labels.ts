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

/** The most box-against-box tests one placement may spend: 4096 points on one spot took 8 s. The labels not reached are hidden. */
const MAX_PLACE_TESTS = 15_000_000;

/** The gap of the last four candidates: a label's box is a line and a half tall, so its ink stands clear of a mark with less. */
const SNUG = 0.5;

/** Candidate offsets: E, W, N, S, NE, NW, SE, SW of the anchor, and with `snug` E, W, N, S again closer in. */
function candidates(req: LabelRequest, pad: number, snug: boolean): Box[] {
  const { cx, cy, r, w, h } = req;
  const d = r + pad;
  const s = r + Math.min(pad, SNUG);
  const all = [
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
  return snug ? all : all.slice(0, 8);
}

/**
 * Place labels greedily. `bounds` clips candidates to the plot; `obstacles`
 * are boxes that must stay clear (e.g. all markers). Returns only the labels
 * that found a spot — the rest are hidden, as think-cell does when a chart
 * gets too dense. `snug` also tries places closer to the mark, to keep a label off what it should not cover.
 */
export function placeLabels(
  requests: LabelRequest[],
  bounds: Box,
  obstacles: Box[] = [],
  pad = 2,
  snug = false,
): PlacedLabel[] {
  const placed: PlacedLabel[] = [];
  // Spatial hash over the taken boxes so a dense scatter's candidate test stays
  // near-linear instead of scanning every placed label/marker (the old
  // `taken.some(...)` was 8·n² across all points). The exact `overlaps` test
  // still decides, so placement is byte-identical to the full scan.
  const cell = gridCellRobust([...obstacles, ...requests.map((r) => ({ w: r.w, h: r.h }))]);
  const taken = new BoxHash<Box>(cell);
  for (const o of obstacles) taken.insert(o, o);
  let left = MAX_PLACE_TESTS;
  requests.forEach((req, index) => {
    if (left < 0) return;
    const options = candidates(req, pad, snug);
    for (let slot = 0; slot < options.length; slot++) {
      const box = options[slot];
      if (
        box.x < bounds.x ||
        box.y < bounds.y ||
        box.x + box.w > bounds.x + bounds.w ||
        box.y + box.h > bounds.y + bounds.h
      ) {
        continue;
      }
      if (taken.some(box, (t) => (left--, overlaps(box, t)))) continue;
      placed.push({ index, box, slot });
      taken.insert(box, box);
      return;
    }
  });
  return placed;
}
