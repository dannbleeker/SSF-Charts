/**
 * Bookkeeping the renderer keeps for the length of a run: host-friction counters, the shape count per slide, and what an update left behind.
 */
import { loadedValue } from "./office-proxy-read";
import { traceSubject } from "../core/trace";
import { errorText } from "./office-error-text";
import type { InsertOptions, SlideThunk, UpdateLeft } from "./render-types";

/**
 * How many shapes THIS RUN has already put on each slide.
 *
 * Drawing cost grows with the shapes already on the slide (measured), so a stalled draw needs n to be read. It is free: the draw
 * loop already knows how many shapes it queued and onto which slide.
 *
 * Counts this run's NET contribution to a slide: a slide that arrived with fifty shapes reads as zero here, and a redraw that
 * deletes twenty-four shapes and adds twenty-four leaves it unchanged. `forgetShapesDrawnOn` is the other half; flooring at zero
 * makes a chart that predates the run net out to zero rather than going negative.
 */
export const shapesDrawnOnSlide = new Map<string, number>();

/**
 * Take shapes back off a slide's count when the run deletes them.
 *
 * Floored at zero: the deleted shapes are not necessarily ones this run drew, and a negative count is worse than an under-report.
 */
export function forgetShapesDrawnOn(slideId: string | undefined, n: number): void {
  if (n <= 0) return;
  const key = slideId ?? "(visible)";
  shapesDrawnOnSlide.set(key, Math.max(0, (shapesDrawnOnSlide.get(key) ?? 0) - n));
}

/**
 * How many shapes a redraw's delete took off the slide, which is NOT the number of `delete()` calls it made: deleting a GROUP takes
 * its children with it in a single call, and a grouped chart's parts tag does not list them.
 *
 * - More than one delete went out: the parts tag enumerated the chart, so the calls ARE the shapes.
 * - Exactly one did: either a group went (children unknown) or the chart really was one shape. Both are a chart being replaced by
 *   a chart, so the least-wrong answer is the size of the one going back: a same-size redraw nets to zero.
 *
 * `forgetShapesDrawnOn` floors at zero, so the second case cannot drive the count negative when it overshoots.
 */
export function replacedShapeCount(deleteCalls: number, redrawnShapes: number): number {
  return deleteCalls > 1 ? deleteCalls : redrawnShapes;
}

/** What `slideKeyFor` says when the host would not name the slide. */
export const VISIBLE_SLIDE_KEY = "(visible)";

/**
 * Which slide a draw's shapes should be counted against.
 *
 * The slide the caller named, under the name it has now (`slideName`). Otherwise the slide's OWN id, if the host has answered it (the first batch of an unnamed
 * draw has none yet). `(visible)` only when neither is available.
 *
 * Read through `loadedValue` because an unloaded property THROWS `PropertyNotLoaded` on access, and a counter must never be able
 * to take a draw down with it. An empty-string id is rejected like a null one: it is not a slide.
 */
export function slideKeyFor(opts: InsertOptions, getSlide: SlideThunk): string {
  const named = getSlide.slideName?.() ?? opts.slideId;
  if (named) return named;
  const id = loadedValue(() => (getSlide() as unknown as { id?: string }).id);
  return typeof id === "string" && id ? id : VISIBLE_SLIDE_KEY;
}

/**
 * How many shapes THIS RUN has already drawn on a slide.
 *
 * Exported so a caller can avoid the slide it has been filling: drawing cost on this host grows with what is already on the target
 * (about +0.44 s per shape present, measured), so a long run that keeps picking the same slide makes each later draw slower,
 * quadratically.
 *
 * A count this run kept itself, with no host call. It cannot see what the user's deck already held: it steers away from slides
 * this run has loaded, not from slides that were busy to begin with.
 */
export function shapesDrawnOn(slideId: string | undefined): number {
  return shapesDrawnOnSlide.get(slideId ?? "(visible)") ?? 0;
}

/**
 * Running counts of the ways this host refuses, since the run began, so a self-test verdict says how the host had been behaving.
 *
 * Cumulative on purpose: a scenario records the delta across itself, which makes the number comparable between a scenario that
 * passed and one that did not.
 */
export const hostFriction = {
  errors: 0,
  idRefusals: 0,
  generalExceptions: 0,
  emptyReReads: 0,
  /** Re-reads that named SOME of a chart's shapes and not all, after the settled retry. They drive a different branch from `emptyReReads`. */
  shortReReads: 0,
  /** Re-reads that listed shapes but named NONE of ours, after the retry: the host listed the slide, and the join to our own ids failed. */
  unmatchedReReads: 0,
  /**
   * Charts whose re-read was short or empty FIRST and complete after a pause: says whether `REREAD_RETRY_MS` is buying anything on
   * the real host. Only a chart whose re-read came back whole on a retry counts. `scenarioBlame` offsets `idRefusals` by this, so
   * it moves verdicts and not only totals.
   */
  reReadsRepaired: 0,
};

/** A snapshot a caller can difference against a later one. */
export function hostFrictionCounts(): Readonly<typeof hostFriction> {
  return { ...hostFriction };
}

/**
 * Reset alongside the stall context. A loop, not a list, so a counter added later cannot be forgotten.
 */
export function resetHostFriction(): void {
  for (const key of Object.keys(hostFriction) as (keyof typeof hostFriction)[]) hostFriction[key] = 0;
}

/**
 * A per-draw key for the trace, minted only when the caller has not named one.
 *
 * Minted at the RENDERER so every draw's trace readings (`onSlide`) can be attributed to a chart, whichever scenario drew it; a
 * label left to the call sites gets forgotten.
 *
 * ONLY WHEN ABSENT. `traceAbout` merges inner over outer, so minting unconditionally would clobber a caller's readable name
 * (a deck run's `1/8`) with an opaque ordinal.
 */
let drawSeq = 0;
export function drawKey(): Record<string, unknown> {
  const named = traceSubject()?.chart;
  return named === undefined ? { chart: `draw-${++drawSeq}` } : {};
}

/**
 * Whether the last Insert drew a chart it could neither NAME nor TAG.
 *
 * `insertSceneIntoSlide` answers `null` when the host will not say where the new shape landed (no id to hand back), and that one
 * answer covers two charts the pane has to tell apart: if the config tag landed, the chart can be selected and edited; if not, it is
 * on the slide but is not an SSF chart. A target carries `lost` for that and `null` cannot, so it is said here, like the module
 * state around it: one operation at a time, read once by the caller straight after the insert returns, reset by the next insert.
 */
let unnamedVerdict: UnnamedInsertVerdict = "tagged";

/**
 * What the slide said about a chart an Insert returned no target for.
 * - `untagged`: the slide was read and none of the new shapes carries the config.
 * - `unknown`: the slide was asked and would not answer (a tag read that threw); nothing is known either way.
 * - `tagged`: nothing to report (the config landed, or there was no config to land).
 */
export type UnnamedInsertVerdict = "untagged" | "unknown" | "tagged";

/** Record what the Insert now ending could say about a chart it returned no target for. */
export function noteUnnamedInsert(verdict: UnnamedInsertVerdict): void {
  unnamedVerdict = verdict;
}

/**
 * The verdict on the Insert that just returned `null`, read once. The name is older than the third
 * value: callers compare it with `=== "untagged"` and say `"unknown"` apart.
 */
export function takeUnnamedUntaggedInsert(): UnnamedInsertVerdict {
  const was = unnamedVerdict;
  unnamedVerdict = "tagged";
  return was;
}

/**
 * What the Insert that returned `null` (no id, so no target to carry the fields of `UpdateLeft`) left on the slide: the host's
 * refused picture, whose rectangle a target would have said as `pictureLeft`. Same lifetime as `unnamedVerdict`: set by the
 * insert, read once by the caller straight after it returns, reset by the next insert.
 */
let unnamedLeft: Partial<UpdateLeft> = {};

/** Record what the Insert now ending left on the slide, for the caller that gets no target back. */
export function noteUnnamedInsertLeft(left: Partial<UpdateLeft>): void {
  unnamedLeft = left;
}

let pictureRefused = false;

/** Record that the draw now running was handed a picture and drew shapes instead (the host refused it, or this host takes none). */
export function notePictureRefused(refused: boolean): void {
  pictureRefused = refused;
}

/** Whether the Insert that just returned drew shapes where it was handed a picture, read once. */
export function takePictureRefused(): boolean {
  const was = pictureRefused;
  pictureRefused = false;
  return was;
}

/** What the Insert that just returned `null` left on the slide, read once. */
export function takeUnnamedInsertLeft(): Partial<UpdateLeft> {
  const was = unnamedLeft;
  unnamedLeft = {};
  return was;
}

/**
 * A redraw that FAILED BEFORE IT TOUCHED THE OLD CHART: the new chart is drawn first and the old one is taken away only once the new
 * one is whole, so a stall, a lost batch, a refused group or a Stop leaves the old chart exactly as it was. The error carries that,
 * and how many shapes of the failed draw may still be on the slide (`mayRemain`), for the note: "Nothing was changed".
 */
const UNTOUCHED_KEY = "__powerchartUntouched";

/** What a failure that left the old chart alone says of what the failed draw left. */
export interface UntouchedInfo {
  slideId: string;
  /** Shapes of the failed draw that may still be on the slide (not confirmed swept, or never named). */
  mayRemain: number;
  /** Shapes of the failed draw the host was PROVEN to have kept (the slide still lists them after the delete): they are there, not "may". */
  stayed?: number;
}

/** Mark `err` as a failure that changed nothing; returns the error to throw (a fresh one when `err` cannot carry the mark). */
export function markUntouched(err: unknown, info: UntouchedInfo): unknown {
  if (err && typeof err === "object") {
    try {
      delete (err as Record<string, unknown>)[MAY_NOT_MATCH_KEY];
      (err as Record<string, unknown>)[UNTOUCHED_KEY] = info;
      return err;
    } catch {
      /* frozen error: carry it on a fresh one */
    }
  }
  const carrier = new Error(errorText(err)) as Error & Record<string, unknown>;
  carrier[UNTOUCHED_KEY] = info;
  return carrier;
}

/** What a failure said of the old chart being untouched, if it did. */
export function untouchedOf(err: unknown): UntouchedInfo | undefined {
  if (!err || typeof err !== "object" || !Object.prototype.hasOwnProperty.call(err, UNTOUCHED_KEY)) return undefined;
  const v = (err as Record<string, unknown>)[UNTOUCHED_KEY];
  return v && typeof v === "object" ? (v as UntouchedInfo) : undefined;
}

/** What an agenda insert that ended in an error did with the slides it had added, by the error (see `takeBackAgendaSlides`). */
export interface AgendaSlidesInfo {
  /** Slides this run's add created. */
  added: number;
  /** Of those, the ones whose removal was not confirmed: they may still be in the deck. */
  stuck: number;
  /** New slides the run could not tell from the user's own: left in place, neither drawn on nor taken back. */
  unattributed: number;
}
const agendaOnError = new WeakMap<object, AgendaSlidesInfo>();

/** Record on `err` what became of the agenda slides the run had added, for the Stop note. */
export function noteAgendaSlides(err: unknown, info: AgendaSlidesInfo): void {
  if (err && typeof err === "object") agendaOnError.set(err, info);
}

/** What an agenda insert's error says became of its slides, if it was one. */
export function agendaSlidesOf(err: unknown): AgendaSlidesInfo | undefined {
  return err && typeof err === "object" ? agendaOnError.get(err) : undefined;
}

/**
 * A failure after an in-place write STARTED, with the chart on the slide not proven to be either scene.
 *
 * The opposite of `markUntouched`, and the two never travel together on one error: once a write has started, "untouched" is only
 * said when a fresh read of the shapes proved it. This one says the shapes may no longer match the chart's data: some are the old
 * scene's, some the new one's, or the host would not say. The note tells the person not to use the chart as it is.
 */
const MAY_NOT_MATCH_KEY = "__powerchartMayNotMatch";

/** What a failure that left the chart possibly half written says about it. */
export interface MayNotMatchInfo {
  slideId: string;
  /** Some shapes were read at the old scene and some at the new one (`"mixed"`), or the host would not say which (`"unreadable"`). */
  state: "mixed" | "unreadable";
  /** Shapes of a failed redraw that may still be on the slide beside the chart (see `UntouchedInfo.mayRemain`). */
  mayRemain: number;
}

/** Mark `err` as a failure that may have left the chart half written; returns the error to throw (a fresh one when `err` cannot carry the mark). */
export function markMayNotMatch(err: unknown, info: MayNotMatchInfo): unknown {
  if (err && typeof err === "object") {
    try {
      delete (err as Record<string, unknown>)[UNTOUCHED_KEY];
      (err as Record<string, unknown>)[MAY_NOT_MATCH_KEY] = info;
      return err;
    } catch {
      /* frozen error: carry it on a fresh one */
    }
  }
  const carrier = new Error(errorText(err)) as Error & Record<string, unknown>;
  carrier[MAY_NOT_MATCH_KEY] = info;
  return carrier;
}

/** What a failure said of the chart possibly not matching its data, if it did. */
export function mayNotMatchOf(err: unknown): MayNotMatchInfo | undefined {
  if (!err || typeof err !== "object" || !Object.prototype.hasOwnProperty.call(err, MAY_NOT_MATCH_KEY))
    return undefined;
  const v = (err as Record<string, unknown>)[MAY_NOT_MATCH_KEY];
  return v && typeof v === "object" ? (v as MayNotMatchInfo) : undefined;
}

/**
 * How long one shape took on a slide, as last measured by a batch of this run: milliseconds per shape, and when.
 *
 * Read by `startBatchSize` so a draw (or an in-place write) onto a slide this run has already drawn on starts from what that slide
 * was seen to cost instead of from the small first batch. Per slide id, never under the "(visible)" sentinel (that is any slide), and
 * dropped after `RATE_TTL_MS` (a co-author, or the person, may have changed the slide since). Cleared with the rest of the run.
 */
export const slideDrawRate = new Map<string, { perShapeMs: number; at: number }>();
