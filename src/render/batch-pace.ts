/**
 * How many shapes the next sync is given: the rule behind every draw and in-place write that goes in batches.
 *
 * Real PowerPoint for the web, 2026-12-23: ten shapes take 3 to 7 s on an empty slide and 15 to 30 s on a slide of 60 to 120 shapes, and
 * on a crowded one the FIRST batch of ten several times never answered within the 45 s limit (a table of 23 shapes, twice; a 40-shape
 * chart, twice), so the draw failed before any rule that reacts to a slow batch could act. A shape costs 0.3 s on an empty slide and
 * 2 to 4.5 s on a crowded one, and the cost grows with what is already there.
 *
 * So the first batch is small (`FIRST_BATCH`), and the size follows the time per shape the last batch measured: as many shapes as fit
 * in `TARGET_SYNC_MS` with `RATE_MARGIN` to spare for the cost rising as the batch lands, never more than three times the batch
 * before (one measurement of a small batch is not a reason to jump to the ceiling), never under `MIN_BATCH`, never over the ceiling
 * (ten for a draw, six for an in-place write). A slow host shrinks the size at once; a quick one grows it in two steps.
 */
import { trace } from "../core/trace";
import { VISIBLE_SLIDE_KEY, slideDrawRate } from "./run-state";

/** Shapes in the first sync of a draw whose slide this run has not measured. Three shapes at 4.5 s each is 14 s, a third of the limit. */
export const FIRST_BATCH = 3;
/** Never fewer than this a sync: one shape a sync is the same cost again in round trips, and nothing measured needed it. */
export const MIN_BATCH = 2;
/** What a sync should take, so a host that is twice as slow as measured is still far from the 45 s limit. */
export const TARGET_SYNC_MS = 10_000;
/** The measured time per shape is for the shapes already there; the batch adds its own (0.3 s to 1 s a shape over 40 shapes). */
export const RATE_MARGIN = 1.3;
/** The most a size may grow in one step. */
export const GROWTH_STEP = 3;
/** A measured rate older than this is not used to start a draw: the person or a co-author may have filled the slide since. */
export const RATE_TTL_MS = 5 * 60_000;
/** The first sync of a draw never starts above this on a measurement alone: a slow one is believed at once, a fast one may be stale. */
export const KNOWN_START_MAX = 2 * FIRST_BATCH;

/** The size that takes `TARGET_SYNC_MS` at `perShapeMs`, between the smallest batch and `ceiling`. */
export function sizeForRate(perShapeMs: number, ceiling: number): number {
  const floor = Math.min(MIN_BATCH, ceiling);
  if (!(perShapeMs > 0)) return ceiling;
  return Math.max(floor, Math.min(ceiling, Math.floor(TARGET_SYNC_MS / (perShapeMs * RATE_MARGIN))));
}

/** The size of the sync after one that took `ms` for `drew` shapes, itself of `size`. Shrinks at once, grows by at most `GROWTH_STEP`. */
export function nextBatchSize(size: number, drew: number, ms: number, ceiling: number): number {
  const fit = sizeForRate(ms / Math.max(1, drew), ceiling);
  const next = Math.max(Math.min(MIN_BATCH, ceiling), Math.min(fit, size * GROWTH_STEP, ceiling));
  if (next < size) trace("draw", "a batch was slow — sending fewer shapes a sync", { ms, drew, from: size, to: next });
  return next;
}

/** The measured milliseconds per shape on a slide, when this run measured it lately. Never for the "(visible)" sentinel. */
export function knownShapeMs(slideKey: string | undefined): number | undefined {
  if (!slideKey || slideKey === VISIBLE_SLIDE_KEY) return undefined;
  const seen = slideDrawRate.get(slideKey);
  if (!seen) return undefined;
  if (Date.now() - seen.at > RATE_TTL_MS) {
    slideDrawRate.delete(slideKey);
    return undefined;
  }
  return seen.perShapeMs;
}

/** The size of a draw's first sync: what the slide was last measured to take (up to `KNOWN_START_MAX`), else `FIRST_BATCH`; never over `ceiling`. */
export function startBatchSize(slideKey: string | undefined, ceiling: number): number {
  const known = knownShapeMs(slideKey);
  return known === undefined
    ? Math.min(FIRST_BATCH, ceiling)
    : Math.min(sizeForRate(known, ceiling), Math.max(KNOWN_START_MAX, MIN_BATCH));
}

/** Remember how long a shape took on this slide (a sync of `drew` shapes that answered in `ms`). */
export function noteShapeMs(slideKey: string | undefined, drew: number, ms: number): void {
  if (!slideKey || slideKey === VISIBLE_SLIDE_KEY || drew <= 0 || !(ms >= 0)) return;
  slideDrawRate.set(slideKey, { perShapeMs: ms / drew, at: Date.now() });
}
