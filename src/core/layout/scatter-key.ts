import type { SceneNode } from "../scene";
import { tightBox } from "../collide";
import type { Box } from "../labels";

/** A circle on the chart: a bubble, or one of the size key's reference rings. */
export interface KeyCircle {
  cx: number;
  cy: number;
  r: number;
}

/** What the bubble size key would draw at one corner: its rings and the boxes their numbers sit in. */
export interface KeyFootprint {
  circles: KeyCircle[];
  numbers: Box[];
}

/** What the key must keep off: the bubbles, the trendline's segments, and any other boxed ink (the trend's R², the group legend). */
export interface KeyObstacles {
  circles: KeyCircle[];
  segments: { x1: number; y1: number; x2: number; y2: number }[];
  boxes: Box[];
}

/**
 * Overlap smaller than this is two strokes touching, not the key lying over
 * something: a bubble's outline and a ring's are a point wide each.
 */
const TOUCH = 0.75;

/** How deep circle `a` lies into circle `b`; negative when clear. */
const circleDepth = (a: KeyCircle, b: KeyCircle): number => a.r + b.r - Math.hypot(a.cx - b.cx, a.cy - b.cy);

/** How deep a circle lies into a box; negative when clear. */
function rectDepth(c: KeyCircle, b: Box): number {
  const nx = Math.min(Math.max(c.cx, b.x), b.x + b.w);
  const ny = Math.min(Math.max(c.cy, b.y), b.y + b.h);
  return c.r - Math.hypot(c.cx - nx, c.cy - ny);
}

/** How deep a circle lies across a segment; negative when clear. */
function segmentDepth(c: KeyCircle, s: KeyObstacles["segments"][number]): number {
  const dx = s.x2 - s.x1;
  const dy = s.y2 - s.y1;
  const len2 = dx * dx + dy * dy;
  const t = len2 ? Math.min(Math.max(((c.cx - s.x1) * dx + (c.cy - s.y1) * dy) / len2, 0), 1) : 0;
  return c.r - Math.hypot(c.cx - (s.x1 + t * dx), c.cy - (s.y1 + t * dy));
}

/** Whether a box meets a box. */
const boxesMeet = (a: Box, b: Box): boolean => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;

/** Whether any of 16 points along a segment lies in a box: a number a trendline runs through. */
function segmentInBox(s: KeyObstacles["segments"][number], b: Box): boolean {
  for (let k = 0; k <= 16; k++) {
    const x = s.x1 + ((s.x2 - s.x1) * k) / 16;
    const y = s.y1 + ((s.y2 - s.y1) * k) / 16;
    if (x > b.x && x < b.x + b.w && y > b.y && y < b.y + b.h) return true;
  }
  return false;
}

/**
 * How much of the chart's own ink a key drawn here would lie over, in points of
 * depth summed over everything it touches: 0 when it is clear of all of it.
 */
export function keyOverlap(key: KeyFootprint, ob: KeyObstacles): number {
  let sum = 0;
  const add = (depth: number) => {
    if (depth > TOUCH) sum += depth;
  };
  for (const ring of key.circles) {
    for (const c of ob.circles) add(circleDepth(ring, c));
    for (const s of ob.segments) add(segmentDepth(ring, s));
    for (const b of ob.boxes) add(rectDepth(ring, b));
  }
  for (const n of key.numbers) {
    for (const c of ob.circles) add(rectDepth(c, n));
    for (const s of ob.segments) if (segmentInBox(s, n)) sum += 1;
    for (const b of ob.boxes) if (boxesMeet(n, b)) sum += 1;
  }
  return sum;
}

/**
 * The corner the key goes in: the first of `keys`, in the order given, that lies
 * over nothing, and where every one lies over something the one that lies over
 * the least (the earliest of those on a tie). Moving the key costs the plot
 * nothing, where reserving a strip of headroom for it would shrink every bubble
 * chart's plot to make room for the few whose bubbles reach the corner.
 */
export function pickKeyCorner(keys: KeyFootprint[], ob: KeyObstacles): number {
  let best = 0;
  let bestSum = Infinity;
  for (let i = 0; i < keys.length; i++) {
    const sum = keyOverlap(keys[i], ob);
    if (sum === 0) return i;
    if (sum < bestSum) {
      best = i;
      bestSum = sum;
    }
  }
  return best;
}

/** The nodes that are obstacles to the key, as segments and boxes: a trendline's lines and its text. */
export function nodeObstacles(nodes: readonly SceneNode[]): Pick<KeyObstacles, "segments" | "boxes"> {
  const segments: KeyObstacles["segments"] = [];
  const boxes: Box[] = [];
  for (const n of nodes) {
    if (n.kind === "line") segments.push({ x1: n.x1, y1: n.y1, x2: n.x2, y2: n.y2 });
    else if (n.kind === "text" && n.text) boxes.push(tightBox(n));
  }
  return { segments, boxes };
}
