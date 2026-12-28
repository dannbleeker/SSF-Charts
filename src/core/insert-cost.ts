/**
 * How long an insert onto a given slide is likely to take. A single insert draws shape by shape on the host, so the
 * cost grows with how many shapes the target slide already holds (the deck path, which hands the host a generated
 * file, is far faster and is not priced here).
 *
 * THE CURVE IS MEASURED MEDIANS, NOT A MODEL: per ten-shape batch, bucketed by shapes already on the slide (0:
 * 3886ms, 1-20: 5490, 21-50: 13995, 51-100: 18074). Interpolating between them is more honest than a fitted formula,
 * since the curve saturates.
 *
 * TREAT THE OUTPUT AS A FLOOR, NOT A FORECAST, and do not tighten anything against it. The buckets are also chart-mix
 * buckets and were never validated on rounds they were not fitted to: held out, bucket 0 read ~2x higher and bucket
 * 51-100 ~2.5x lower. What does hold is that occupancy costs: batch 2 of a draw is slower than batch 1 in 95% of
 * paired draws. Nothing here prices what the chart IS (a 16-shape chart's first batch cost ~3x a 24-shape one's), and
 * every draw's last batch is untimed.
 *
 * `present` means different things either side: the curve is indexed by the shapes THIS RUN drew on the slide, but
 * the pane passes `occupied.length`, every shape on it. Shapes the user put there were never measured.
 */

/** Measured medians: [shapes already present, ms for one ten-shape batch]. */
const CURVE: readonly (readonly [number, number])[] = [
  [0, 3886],
  [10, 5490],
  [35, 13995],
  [75, 18074],
];

/** Shapes per batch, matching the renderer's own batching. */
const SHAPES_PER_BATCH = 10;

/**
 * Milliseconds for one batch onto a slide holding `present` shapes. Linear between measured points; flat outside them,
 * since past 100 shapes there are no readings to extrapolate from.
 */
export function batchMs(present: number): number {
  const n = Math.max(0, present);
  const first = CURVE[0];
  const last = CURVE[CURVE.length - 1];
  if (n <= first[0]) return first[1];
  if (n >= last[0]) return last[1];
  for (let i = 1; i < CURVE.length; i++) {
    const [x0, y0] = CURVE[i - 1];
    const [x1, y1] = CURVE[i];
    if (n <= x1) return y0 + ((y1 - y0) * (n - x0)) / (x1 - x0);
  }
  return last[1];
}

/**
 * Estimated milliseconds to draw `shapes` onto a slide holding `present`. Uses the STARTING occupancy for every
 * batch, which understates (the slide fills as we draw); understating is deliberate, a warning that fires late beats
 * one that cries wolf.
 */
export function estimateInsertMs(shapes: number, present: number): number {
  if (shapes <= 0) return 0;
  return Math.ceil(shapes / SHAPES_PER_BATCH) * batchMs(present);
}

/**
 * Above this, the pane offers to put the chart on its own slide. Set by the owner, between the 1-20 and 21-50
 * buckets.
 */
export const SLOW_INSERT_MS = 14_000;

/** Whether this insert is slow enough to be worth telling the user about. */
export function isSlowInsert(shapes: number, present: number): boolean {
  return estimateInsertMs(shapes, present) > SLOW_INSERT_MS;
}

/**
 * Whether moving this chart to its own slide would actually help. A big chart is slow even on an EMPTY slide, so
 * `isSlowInsert` alone would offer a new slide that is no faster. The slowness must be the slide's fault: moving must
 * at least halve the wait.
 */
export function worthOwnSlide(shapes: number, present: number): boolean {
  if (!isSlowInsert(shapes, present)) return false;
  return estimateInsertMs(shapes, 0) <= estimateInsertMs(shapes, present) / 2;
}

/**
 * The sentence the offer puts in front of the user. Deliberately no durations: the curve was never validated out of
 * sample, so the sentence claims only what is measured (a crowded slide is what makes it slow). A pure function so a
 * test can read it.
 */
export function offerSentence(present: number): string {
  const shapes = `${present} shape${present === 1 ? "" : "s"}`;
  return `This slide already holds ${shapes}, which is what makes adding here slow. A new slide would be quicker.`;
}

/**
 * What went wrong on the way, then what happened: one sentence for the pane's single text channel (`note()` replaces
 * it). Setbacks come first, so the user learns their choice did not happen before what happened instead. Callers pass
 * text that has already been through `t()`; only the join happens here, because the join has no catalogue key. The
 * separator is a space because these are whole sentences, where the repo's "; " is for problems and " · " for
 * tallies.
 */
export function insertOutcomeSentence(setbacks: string[], outcome: string): string {
  return [...setbacks, outcome].filter(Boolean).join(" ");
}
