import { maxOf } from "./agg";
/**
 * Where the next chart goes on a slide that already has things on it.
 *
 * Pure on purpose: no Office import, so the host layer only supplies rectangles
 * (`getSlideShapeBounds`) and the slide's size (`slideSize`).
 */

export interface Rect {
  left: number;
  top: number;
  width: number;
  height: number;
  /**
   * An EMPTY body or content placeholder: space a chart is meant to fill, not something to avoid.
   * Set by the host read (`getSlideShapeBounds`) and acted on by the caller, which keeps these
   * out of `occupied`; `placeChart` itself treats every rect it is given as an obstacle.
   */
  fillable?: boolean;
  /** For a `fillable` rect: a content slot (made for a chart) or a text body. */
  fillKind?: "content" | "body";
}

/** Default slide height in points, for callers that cannot supply the real one: every standard slide is 540 tall. */
export const SLIDE_HEIGHT_PT = 540;

/** Default slide width in points: 16:9, which is a guess (a 4:3 deck is 720). Only used when the caller passes no measured size. */
export const SLIDE_WIDTH_PT = 960;

/** Points of clear space left between a chart and whatever it sits under. */
const GAP = 12;

/** Bottom and right margin — a chart flush to the slide edge reads as a mistake. */
const MARGIN = 18;

/**
 * The shortest a chart may be shrunk to. Two default charts do not both fit at
 * full size, so the new one is scaled into the band left rather than drawn on
 * top of the other. Applied to the resulting HEIGHT whichever axis the squeeze
 * came from; the aspect ratio is kept.
 */
export const MIN_HEIGHT = 110;

export interface Placement {
  left: number;
  top: number;
  width: number;
  height: number;
  /** The chart was scaled down to fit the space left on the slide. */
  shrunk: boolean;
  /**
   * Which way the chart had to move to find room, so the pane can say so. `"none"`:
   * it landed on the requested origin, or clear of everything at the fallback;
   * `"cascade"`: it is over something.
   */
  moved: "none" | "beside" | "below" | "elsewhere" | "cascade";
}

export const overlaps = (a: Rect, b: Rect): boolean =>
  a.left < b.left + b.width && b.left < a.left + a.width && a.top < b.top + b.height && b.top < a.top + a.height;

/** Slide the chart along one axis until it clears everything, or give up. */
function slidePast(
  occupied: Rect[],
  size: { width: number; height: number },
  origin: { left: number; top: number },
  axis: "x" | "y",
): number {
  let at = axis === "x" ? origin.left : origin.top;
  // Re-check after every move: clearing one shape can land you on the next.
  for (let pass = 0; pass <= occupied.length; pass++) {
    const here: Rect = axis === "x" ? { left: at, top: origin.top, ...size } : { left: origin.left, top: at, ...size };
    const hits = occupied.filter((r) => overlaps(here, r));
    if (!hits.length) break;
    const past = maxOf(hits.map((r) => (axis === "x" ? r.left + r.width : r.top + r.height)));
    if (past + GAP <= at) break; // not making progress — stop rather than spin
    at = past + GAP;
  }
  return at;
}

/**
 * Fit `size` into `room` along one axis, keeping the aspect ratio.
 *
 * Returns the scaled size, or null when the result would be too short to read.
 */
function fitInto(
  size: { width: number; height: number },
  room: number,
  axis: "x" | "y",
): { width: number; height: number; shrunk: boolean } | null {
  const along = axis === "x" ? size.width : size.height;
  if (along <= room) return { ...size, shrunk: false };
  const scale = room / along;
  const height = axis === "x" ? size.height * scale : room;
  if (height < MIN_HEIGHT) return null;
  return {
    width: axis === "x" ? Math.round(room) : Math.round(size.width * scale),
    height: Math.round(height),
    shrunk: true,
  };
}

/** The best placement to the RIGHT of what is already there, or null. */
function placeBeside(
  occupied: Rect[],
  size: { width: number; height: number },
  origin: { left: number; top: number },
  slide: { width: number; height: number },
): Placement | null {
  const left = slidePast(occupied, size, origin, "x");
  const fitted = fitInto(size, slide.width - MARGIN - left, "x");
  if (!fitted) return null;
  // Sliding right keeps the top, so the chart must still fit downwards from the origin.
  if (origin.top + fitted.height > slide.height - MARGIN) return null;
  return { left, top: origin.top, ...fitted, moved: left === origin.left ? "none" : "beside" };
}

/** The best placement BELOW what is already there, or null. */
function placeBelow(
  occupied: Rect[],
  size: { width: number; height: number },
  origin: { left: number; top: number },
  slide: { width: number; height: number },
): Placement | null {
  const top = slidePast(occupied, size, origin, "y");
  const fitted = fitInto(size, slide.height - MARGIN - top, "y");
  if (!fitted) return null;
  // Same guard on the other axis: a chart pushed down is no narrower.
  if (origin.left + fitted.width > slide.width - MARGIN) return null;
  return { left: origin.left, top, ...fitted, moved: top === origin.top ? "none" : "below" };
}

/** Where a thing of `size` starts on one side of the slide so that it does not hang off: up or left to the margin, past it only where that keeps it on. */
export const startOnSlide = (start: number, size: number, side: number): number =>
  Math.min(start, Math.max(0, Math.min(MARGIN, side - size), side - MARGIN - size));

const area = (p: Placement) => p.width * p.height;

/** The most edge positions tried on one axis by `placeAtFreeSpot`: the nearest to the origin, so the scan is bounded on any slide. */
const MAX_SCAN_EDGES = 64;

/**
 * A free spot of exactly `size` anywhere on the slide, within the margins, or null: the spot nearest the origin among the positions
 * whose left is a margin, the origin or just right of a shape's right edge, and whose top is a margin, the origin or just below a
 * shape's bottom edge. An element that cannot be shrunk goes here when nothing is free beside or below the origin. Deterministic:
 * distance to the origin, then top, then left.
 */
function placeAtFreeSpot(
  occupied: Rect[],
  size: { width: number; height: number },
  origin: { left: number; top: number },
  slide: { width: number; height: number },
): Placement | null {
  const edges = (from: number[], at: number) =>
    [...new Set([MARGIN, at, ...from])]
      .sort((a, b) => Math.abs(a - at) - Math.abs(b - at) || a - b)
      .slice(0, MAX_SCAN_EDGES);
  const lefts = edges(
    occupied.map((r) => r.left + r.width + GAP),
    origin.left,
  );
  const tops = edges(
    occupied.map((r) => r.top + r.height + GAP),
    origin.top,
  );
  let best: { left: number; top: number; away: number } | null = null;
  for (const top of tops)
    for (const left of lefts) {
      if (left + size.width > slide.width - MARGIN || top + size.height > slide.height - MARGIN) continue;
      const here: Rect = { left, top, ...size };
      if (occupied.some((r) => overlaps(here, r))) continue;
      const away = Math.abs(left - origin.left) + Math.abs(top - origin.top);
      if (
        !best ||
        away < best.away ||
        (away === best.away && (top < best.top || (top === best.top && left < best.left)))
      )
        best = { left, top, away };
    }
  return best ? { left: best.left, top: best.top, ...size, shrunk: false, moved: "elsewhere" } : null;
}

/**
 * The top-left for a chart of `size`, given what is already on the slide.
 *
 * Tries BESIDE and BELOW, and keeps the larger area. A placement that needs no
 * shrinking always beats one that does; between two that fit whole, beside wins.
 *
 * Falls back to `fallback` (the caller's cascade) when neither direction has room,
 * scaled down where it would hang off the slide: a visible overlap the user can
 * drag beats a chart parked off the slide.
 */
export function placeChart(
  occupied: Rect[],
  size: { width: number; height: number },
  origin: { left: number; top: number },
  fallback: { left: number; top: number },
  slide: { width: number; height: number } = { width: SLIDE_WIDTH_PT, height: SLIDE_HEIGHT_PT },
  /**
   * `fullSize`: the thing cannot be shrunk (an element). A placement that fits only scaled down is no placement then; when neither
   * beside nor below has room at full size, any free spot of that size on the slide is taken before the cascade. A chart (the
   * default) is placed exactly as it always was.
   */
  opts: { fullSize?: boolean } = {},
): Placement {
  const whole = (p: Placement | null) => (opts.fullSize && p?.shrunk ? null : p);
  const beside = whole(placeBeside(occupied, size, origin, slide));
  const below = whole(placeBelow(occupied, size, origin, slide));
  const best = (() => {
    if (!beside) return below;
    if (!below) return beside;
    // Area alone decides it: both start from the SAME requested size, so an unshrunk one has
    // more area than any shrunk one. A tie means both fit whole, and goes to beside.
    return area(below) > area(beside) ? below : beside;
  })();
  if (best) return best;
  const free = opts.fullSize ? placeAtFreeSpot(occupied, size, origin, slide) : null;
  if (free) return free;
  // Never wider or taller than the slide has room for there, however flat that leaves it: what hangs off the slide cannot be read at all.
  const scale = Math.min(
    1,
    (slide.width - MARGIN - fallback.left) / size.width,
    (slide.height - MARGIN - fallback.top) / size.height,
  );
  const shrunk = !opts.fullSize && scale > 0 && scale < 1;
  const [width, height] = shrunk
    ? [Math.round(size.width * scale), Math.round(size.height * scale)]
    : [size.width, size.height];
  // What cannot be scaled is pulled onto the slide instead, and judged where it then stands.
  const at = opts.fullSize
    ? {
        left: startOnSlide(fallback.left, width, slide.width),
        top: startOnSlide(fallback.top, height, slide.height),
      }
    : fallback;
  const over = occupied.some((r) => overlaps({ ...at, width, height }, r));
  return { ...at, width, height, shrunk, moved: over ? "cascade" : "none" };
}
