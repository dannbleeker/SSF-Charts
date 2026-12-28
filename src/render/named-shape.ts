/**
 * The one shape the pane last drew and remembered by name.
 */
import { trace } from "../core/trace";
import { VISIBLE_SLIDE_KEY } from "./run-state";
import { listChartsInDeck, scanGap, scanIsComplete } from "./deck-scan";

/**
 * A shape this host has demonstrably consented to name, for the one probe (`shape-resolve-held-slide-proxy`) that cannot
 * manufacture one: the host refuses to name a shape in the batch that made it, and reading the proxy back a sync later is
 * `unreadable`. One id, from a chart whose config tag actually WROTE (the write is the proof the host honours the id).
 *
 * NOT A CACHE: a single sample handed to a diagnostic; nothing in the drawing or update paths reads it. It is
 * deliberately not cleared between rounds: a stale id makes the probe answer `unreadable` or throw, a real answer about
 * an aged handle, where nothing makes it answer nothing.
 */
let lastNamedShape: { slideId: string; shapeId: string } | null = null;

export function rememberNamedShape(slideId: string, shapeId: string): void {
  // Not "(visible)": `slideKeyFor` returns it when the host would not name the slide, and it resolves to a null object,
  // which the probe would misreport as a slide that never resolved.
  if (!slideId || !shapeId || slideId === VISIBLE_SLIDE_KEY) return;
  lastNamedShape = { slideId, shapeId };
}

/**
 * Forget a shape that has just been deleted: its id is no longer one the host agreed to name, and the host's answer "no
 * such shape on that slide" is indistinguishable from a refused lookup (it made the probe read `unreadable` and look
 * like office-js #2903). Silent when the id is not the one held.
 */
export function forgetNamedShape(ids: readonly string[]): void {
  if (lastNamedShape && ids.includes(lastNamedShape.shapeId)) lastNamedShape = null;
}

/** The last shape this host named, or null before any chart has been tagged. */
export function namedShape(): { slideId: string; shapeId: string } | null {
  return lastNamedShape;
}

/**
 * Take the named id from a chart the deck HAS, right now.
 *
 * A remembered id is only as good as the minutes after it, and a round spends them redrawing, replacing and sweeping
 * (measured: a recorded id was not among the eleven shapes its slide held, and the probe's `unreadable` looked like
 * office-js #2903). A scan is an observation: every pair it returns was just enumerated off a slide.
 *
 * Clears the record when the deck holds no charts at all (one honest deferral beats a confident wrong answer from a
 * stale id). A failed scan leaves the record alone, and "failed" includes a scan that returned: `listChartsInDeck` does
 * not throw when pages will not read, it counts them into `unread` and returns the charts it found, which can be none,
 * the same empty array as a deck with no charts. Only a COMPLETE scan (`scanIsComplete`) may conclude the deck holds no
 * chart.
 */
export async function refreshNamedShapeFromDeck(): Promise<{ slideId: string; shapeId: string } | null> {
  const scan = await listChartsInDeck();
  const found = scan.charts.find((c) => c.target.slideId && c.target.shapeId && c.target.slideId !== VISIBLE_SLIDE_KEY);
  if (found) rememberNamedShape(found.target.slideId, found.target.shapeId);
  else if (scanIsComplete(scan)) lastNamedShape = null;
  else
    trace("probe", "the deck scan could not see the whole deck — keeping the recorded chart", {
      gap: scanGap(scan),
      kept: lastNamedShape !== null,
    });
  return lastNamedShape;
}

/** Test seam — a suite must not inherit an id from the test before it. */
export function _resetNamedShapeForTest(): void {
  lastNamedShape = null;
}

/**
 * Test seam for the empty-id guard, which the fake cannot reach: it always supplies proper ids. This host has been seen
 * to decline to name a shape, and an empty id handed to the probe makes it report `threw` or `unreadable`, a real-looking
 * answer about a bogus input.
 */
export function _rememberNamedShapeForTest(slideId: string, shapeId: string): void {
  rememberNamedShape(slideId, shapeId);
}
