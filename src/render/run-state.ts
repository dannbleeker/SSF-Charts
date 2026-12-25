/**
 * Bookkeeping the renderer keeps for the length of a run: host-friction counters, the shape count per slide, and what an update left behind.
 */
import { loadedValue } from "./office-proxy-read";
import { traceSubject } from "../core/trace";
import { errorText } from "./office-error-text";
import type { EditTarget, InsertOptions, SlideThunk, UpdateLeft } from "./render-types";

/**
 * How many shapes THIS RUN has already put on each slide.
 *
 * The input to this project's main performance claim and the one number it has
 * never recorded. `what makes a long run slow down` measured that drawing cost
 * grows with the shapes already on the slide — a round costs about
 * `2339 + 630(n-1)` ms for the nth twelve — and every reading of a stalled draw
 * since has had to guess at n. It is free: the draw loop already knows how many
 * shapes it queued and onto which slide.
 *
 * Counts this run's NET contribution to a slide, which is the honest limit and
 * is stated on the trace line: a slide that arrived with fifty shapes reads as
 * zero here.
 *
 * Net, not cumulative, and that took a round to notice. The line used to say
 * "a chart redrawn in place accumulates exactly as the host sees it", which is
 * the opposite of true — a redraw deletes twenty-four shapes and adds
 * twenty-four, the slide does not change size, and the counter went up by
 * twenty-four anyway. Round `957aca0` drove slide 257's counter to **92** while
 * the deck inventory taken at the end of the same run shows that slide holding
 * **3** shapes, so every reading of "shapes already on the slide" taken from an
 * update path was inflated — including the flip in `same scale across the
 * deck`, which is the one measurement that turns on it.
 *
 * `forgetShapesDrawnOn` is the other half. Flooring at zero is what makes the
 * arithmetic right in both directions: a chart this run drew nets out to what
 * it drew, and a chart that predates the run nets out to zero rather than
 * going negative, which is the correct answer for a slide whose size the run
 * has not changed.
 */
export const shapesDrawnOnSlide = new Map<string, number>();

/**
 * Take shapes back off a slide's count when the run deletes them.
 *
 * Floored at zero: the deleted shapes are not necessarily ones this run drew,
 * and a count that can go negative is worse than one that under-reports.
 */
export function forgetShapesDrawnOn(slideId: string | undefined, n: number): void {
  if (n <= 0) return;
  const key = slideId ?? "(visible)";
  shapesDrawnOnSlide.set(key, Math.max(0, (shapesDrawnOnSlide.get(key) ?? 0) - n));
}

/**
 * How many shapes a redraw's delete took off the slide — which is NOT the
 * number of `delete()` calls it made.
 *
 * Deleting a GROUP takes its children with it in a single call, and a grouped
 * chart's parts tag does not list those children (that is the same absence
 * `tryInPlaceUpdate` refuses on), so the call count says 1 for a chart that
 * occupied twenty-four shapes. Left at 1 the counter keeps 23 shapes that are
 * no longer there, which is the inflation round `957aca0` recorded — slide
 * 257's counter at 92 against 3 shapes in the deck.
 *
 * Two ways of knowing, and the caller cannot pick between them:
 *
 * - **More than one delete went out.** The parts tag enumerated the chart, so
 *   the calls ARE the shapes and the count is exact.
 * - **Exactly one did.** Either a group went (children unknown) or the chart
 *   really was one shape. Both are a chart being replaced by a chart, so the
 *   least-wrong answer is the size of the one going back — a same-size redraw
 *   then nets to zero, which is the truth about the slide, and a chart that
 *   grew nets the growth.
 *
 * `forgetShapesDrawnOn` floors at zero, so the second case cannot drive the
 * count negative when it overshoots (a one-shape picture exploded into
 * twenty-four is the case that does).
 */
export function replacedShapeCount(deleteCalls: number, redrawnShapes: number): number {
  return deleteCalls > 1 ? deleteCalls : redrawnShapes;
}

/** What `slideKeyFor` says when the host would not name the slide. */
export const VISIBLE_SLIDE_KEY = "(visible)";

/**
 * Which slide a draw's shapes should be counted against.
 *
 * `opts.slideId` when the caller named one. Otherwise the slide's OWN id, if
 * the host has answered it — `insertSceneIntoSlide` queues `slide.load("id")`
 * before the first batch, so every batch after the first can have it for free.
 * `(visible)` only when neither is available, which is the first batch of an
 * unnamed draw and any caller that never queued the load.
 *
 * Read through `loadedValue` because an unloaded property THROWS
 * `PropertyNotLoaded` on access rather than answering undefined, and a counter
 * must never be able to take a draw down with it. An empty-string id is
 * rejected for the same reason a null one is: it is not a slide.
 */
export function slideKeyFor(opts: InsertOptions, getSlide: SlideThunk): string {
  if (opts.slideId) return opts.slideId;
  const id = loadedValue(() => (getSlide() as unknown as { id?: string }).id);
  return typeof id === "string" && id ? id : VISIBLE_SLIDE_KEY;
}

/**
 * How many shapes THIS RUN has already drawn on a slide.
 *
 * Exported so a caller can avoid the slide it has been filling. Drawing cost on
 * this host grows with what is already on the target — about +0.44s per shape
 * present, measured — so a long run that keeps picking the same slide makes
 * each of its own later draws slower than the last, quadratically.
 *
 * The self-test was doing exactly that: eight of its ten scenarios take the
 * FIRST chart the deck scan returns, which is the same chart on the same slide
 * every time. Round `275a76a` recorded that slide going 20 → 68 → 92 → 116 →
 * 140 → 144 → 165 shapes while nothing else in the deck passed 34, and the
 * draw at 144 stalled — a nine-shape chart, timed out at 45 seconds, which
 * ~63 seconds of per-slide overhead entirely accounts for.
 *
 * A count this run kept itself, with no host call to make. It cannot see what
 * the user's deck already held, which is the honest limit: it steers away from
 * slides this run has loaded, not from slides that were busy to begin with.
 */
export function shapesDrawnOn(slideId: string | undefined): number {
  return shapesDrawnOnSlide.get(slideId ?? "(visible)") ?? 0;
}

/**
 * Running counts of the ways this host refuses, since the run began.
 *
 * The self-test's scenarios are the things that actually fail, and they carry
 * no host-state context at all — the probe's `regime` is stamped on probe
 * answers, and no probe answer happens while the battery runs. So a verdict
 * says "the host stopped answering" with nothing beside it saying how the host
 * had been behaving in the seconds before.
 *
 * These are cumulative on purpose. A scenario records the delta across itself,
 * which makes the number comparable between a scenario that passed and one that
 * did not — the property four fields in this project have been built without.
 */
export const hostFriction = {
  errors: 0,
  idRefusals: 0,
  generalExceptions: 0,
  emptyReReads: 0,
  /**
   * Re-reads that named SOME of a chart's shapes and not all, after the settled
   * retry had its go. The sibling of `emptyReReads`: the two are the only ways
   * the pre-grouping re-read fails, they drive different branches, and a round
   * that reports one total cannot say which it hit.
   */
  shortReReads: 0,
  /**
   * Re-reads that listed shapes but named NONE of ours, after the retry.
   *
   * The third way the pre-grouping re-read fails, and the one that hid behind
   * the other two: it produced only `not grouping … refreshed: 0`, which reads
   * exactly like an empty read. Rounds 066/067 could distinguish them only by
   * the ABSENCE of a settle-delay line beside the decline.
   *
   * It is a different fault with a different fix — the host listed the slide
   * quite happily, and the join to our own ids is what failed.
   */
  unmatchedReReads: 0,
  /**
   * Charts whose re-read was short or empty FIRST and complete after a pause.
   *
   * The number that says whether `REREAD_RETRY_MS` is buying anything on the
   * real host — measured in production, on every round, rather than argued from
   * the fake. A round where this stays 0 while the two above climb is the round
   * that says the settling-slide theory is wrong.
   *
   * REDEFINED 2026-12-15, so it is not one series across the archive. Before,
   * every chart still pending on the LAST attempt was counted, because nothing
   * goes round again then: a chart whose re-read named none of its shapes was
   * booked as repaired (round 541: `unmatchedReReads 1, reReadsRepaired 1`, one
   * chart, which failed). Now only a chart whose re-read came back whole on a
   * retry counts. A pooled drop across that build is the definition changing,
   * not the host. One edge still counts: a positional guess on the last attempt
   * is whole by construction, and is booked as repaired.
   *
   * IT ALSO MOVES VERDICTS, not only pooled totals. `scenarioBlame` offsets
   * `idRefusals` by this. A failing scenario whose friction is one id refusal
   * and one chart left SHORT on the last read was "ours" before (that chart was
   * booked as repaired) and is "host" from this build. Neither the host nor our
   * code changed there, only this count.
   */
  reReadsRepaired: 0,
};

/** A snapshot a caller can difference against a later one. */
export function hostFrictionCounts(): Readonly<typeof hostFriction> {
  return { ...hostFriction };
}

/**
 * Reset alongside the stall context — same lifetime, same reason.
 *
 * WRITTEN AS A LOOP BECAUSE THE HAND-MAINTAINED LIST WENT STALE. It named only
 * the first few counters: `shortReReads`, `unmatchedReReads` and `reReadsRepaired`
 * were each added later, each with a docstring about what it
 * measures, and none was added here. Only `_resetStallContextForTest` calls this,
 * so the cost was test isolation rather than production — one test's re-read
 * failures leaking into the next one's counts, which is the kind of pollution
 * that makes a suite pass in one order and fail in another.
 *
 * A list you must remember to extend is a list that will be short. This one
 * cannot be.
 */
export function resetHostFriction(): void {
  for (const key of Object.keys(hostFriction) as (keyof typeof hostFriction)[]) hostFriction[key] = 0;
}

/**
 * A per-draw key for the trace, minted only when the caller has not named one.
 *
 * WHY IT IS HERE AND NOT AT THE CALL SITES. `traceAbout({ item: "i/n" })` wraps
 * `runDemoDeck`, and `.item` has appeared in **0 of 203 archived rounds** — the
 * self-test never calls `insertDemoDeck`, so the label lives on a path no round
 * exercises. Every draw a round makes comes through `insertSceneIntoSlide`
 * unlabelled, which means the `onSlide` readings those draws emit cannot be
 * attributed to a chart.
 *
 * That blinded `WHICH SLIDE THE CHART LANDED ON`. Its pooling keys on `chart`,
 * so it only ever saw the rescale's redraw fallback; when in-place updates
 * started succeeding the redraws stopped, the window fell to 0/0, and the report
 * printed "freshly added, empty — 5 chart(s), 5 grouped = 100%" against a
 * documented 1% baseline. A flagship finding looked reversed on five samples
 * from one unrepresentative path.
 *
 * At the RENDERER, because a label at the call sites is how this happened: it
 * has to be remembered by every scenario, and the scenario added on 2026-08-24
 * would have forgotten it exactly as the others did. A renderer cannot forget.
 *
 * ONLY WHEN ABSENT. `traceAbout` merges inner over outer, so minting
 * unconditionally would clobber the rescale's readable `1/8` with an opaque
 * ordinal — losing the label that makes a deck run's trace readable in order to
 * fix a different one. The caller's name wins; this only guarantees there is a
 * name at all.
 */
let drawSeq = 0;
export function drawKey(): Record<string, unknown> {
  const named = traceSubject()?.chart;
  return named === undefined ? { chart: `draw-${++drawSeq}` } : {};
}

/**
 * What a failed in-place update left on the slide.
 *
 * An update deletes before it draws, and the delete COMMITS. So a redraw that
 * dies half way is not a no-op that can be retried — it is a hole in the deck
 * with some of a chart in it. Every recovery above this layer needs to know
 * that, and none of it could: the call reported the same empty result for "the
 * user deleted this chart, nothing to do" as for "I deleted it and could not
 * put it back", so the pane told the user their chart was gone while half of it
 * sat on the slide, and the picture fallback re-resolved a shape id that this
 * very call had destroyed.
 */
export interface UpdateWreckage {
  /** The slide the chart was on — where a replacement has to go back. */
  slideId: string;
  /**
   * The FRAME ORIGIN the chart was being redrawn at, so the replacement lands in
   * the same place — pass it as `left`/`top` to `insertSceneIntoSlide`.
   *
   * Not the position of the tagged shape, which is the group's bounding box or
   * `created[0]` and sits off the origin by the scene's ink margin; see
   * `frameOriginAt`.
   */
  at: { left: number; top: number };
  /** The partial chart the failed redraw committed, by shape id. */
  strayIds: string[];
  /**
   * An upper bound on the shapes the failed redraw may have committed that could be neither named
   * nor ruled out (see `draw-debris.ts`). Absent or 0 when every shape is accounted for.
   */
  unidentified?: number;
  /**
   * How many OTHER shapes of the old chart the failed redraw left on the slide, when it was an ungrouped chart
   * with no list of parts: only its anchor was deleted, and nothing else was ever listed to take (the estimate of
   * `unlistedOldShapes`, `parts-list-kept.ts`). The pane says them beside "the chart was removed": the chart is
   * not gone, only its anchor is. Absent when nothing is known to remain.
   */
  leftBehind?: number;
  /** `leftBehind` when shapes remain and the count would cost too much to build or cannot be believed. */
  leftBehindUnknown?: true;
  /**
   * How many of the shapes the failed redraw's delete was queued for the slide's own listing still showed afterwards.
   * A host that ignores `delete()` throws nothing, so the old chart (or part of it) is still there and "the chart was
   * removed" would be false. Absent when every one went, or when the host would not answer for the listing.
   */
  oldNotRemoved?: number;
  /** Set with `oldNotRemoved` when it is every shape the delete was queued for: nothing of the old chart was taken. */
  oldNoneRemoved?: true;
  /**
   * Whether the old chart was removed was NOT confirmed: the listing read behind the delete was short (it cannot be the
   * whole slide) or never answered, so "none of its shapes are listed" proves nothing. The old chart may still be on the
   * slide under whatever replaces it. Set WITH `oldNotRemoved` when the listing named some of the old shapes but is not proven whole:
   * that count is then a minimum, and of the rest nothing is known. When it is set the
   * numbers that assume the delete worked (`leftBehind`, `leftBehindUnknown`) are not: the one sentence says the old
   * chart may be there, which covers its other shapes. Nothing is swept or deleted on the strength of it: `strayIds` is
   * only what the failed redraw drew.
   */
  oldUnconfirmed?: true;
  /**
   * The failure was PowerPoint not answering (`isTimeout`). A host that stops answering can lose changes it had already
   * acknowledged (seen on the real host, 2026-12-22: a delete that answered was undone when PowerPoint crashed in the draw that
   * followed), so what was read before the silence proves nothing after it, Undo is not promised, and the note tells the user to
   * refresh the page and check the slide. `oldNotRemoved` / `oldUnconfirmed` are then read off a listing taken AFTER the silence.
   */
  hostTimedOut?: true;
}

const WRECKAGE_KEY = "__powerchartWreckage";

/**
 * Slides on which this run has deleted a chart's shapes and not yet drawn it
 * back — the one thing the slide-swap gate cannot read off the slide.
 *
 * `slideHoldsOnlyChart` is asked AFTER a failed redraw, and by then the chart
 * being updated is gone and its litter swept. A lone `PowerChart` still on the
 * slide is therefore a DIFFERENT chart — a second group, or a picture chart,
 * which is one shape of that name — and the gate used to take it for the one
 * being updated, so the swap replaced a slide that held a chart the user never
 * touched with a generated one holding only the first. The slide cannot say
 * which chart is which: nothing on a shape names the chart an update was for.
 * Only the update knows, so it records the fact here.
 *
 * Module state rather than a parameter, for the reason `stopRequested` is: one
 * pane, one host, one operation at a time, and the gate's caller already holds
 * everything it is allowed to ask. Set where `wreck()` tags a failure that
 * destroyed a chart; cleared when the next update on the slide starts, so a
 * wreck that was dealt with (or a Ctrl-Z that undid it) cannot leave the slide
 * refusing swaps for ever.
 */
export const slidesWithALostChart = new Set<string>();

/**
 * Tag the host's own error with what the failure destroyed, rather than
 * replacing it. The message, `code` and `debugInfo` of a RichApi.Error are the
 * only evidence anyone gets about a host that stopped answering — wrapping it
 * in an error of our own would throw exactly that away.
 */
export function wreck(
  err: unknown,
  destroyed: boolean,
  target: EditTarget,
  at: { left: number; top: number },
  drawn: PowerPoint.Shape[],
  /** What the slide's own listing showed the draw to have added; see `identifyDrawDebris`. */
  found?: { ids: string[]; unidentified: number },
  /** What `unlistedOldShapes` said of the chart that was deleted: how many of its other shapes stay, or "unknown". */
  unlisted?: number | "unknown",
  /** How many of the shapes the delete was queued for the slide still listed after it, out of how many it asked for. */
  notRemoved?: { still: number; of: number },
  /** The listing behind the delete was short or unanswered: whether the old chart went is not known (`UpdateWreckage.oldUnconfirmed`). */
  unconfirmed?: boolean,
  /** The failure was the host not answering: see `UpdateWreckage.hostTimedOut`. */
  timedOut?: boolean,
): unknown {
  if (!destroyed) return err;
  slidesWithALostChart.add(target.slideId);
  const strayIds: string[] = [...(found?.ids ?? [])];
  const named = new Set(strayIds);
  for (const s of drawn) {
    // Only the batches that COMMITTED have ids: `load("id")` resolves on the
    // batch's own sync, and the batch that stalled never got one. Those shapes
    // are unaddressable, so they are not sweepable either — read past them
    // rather than letting a PropertyNotLoaded lose the ids we do have.
    try {
      if (typeof s.id === "string" && s.id && !named.has(s.id)) strayIds.push(s.id);
    } catch {
      /* never came back from the host — nothing to sweep by */
    }
  }
  const wreckage: UpdateWreckage = {
    slideId: target.slideId,
    at,
    strayIds,
    ...(found?.unidentified ? { unidentified: found.unidentified } : {}),
    ...(!unconfirmed && typeof unlisted === "number" ? { leftBehind: unlisted } : {}),
    ...(!unconfirmed && unlisted === "unknown" ? { leftBehindUnknown: true as const } : {}),
    ...(unconfirmed ? { oldUnconfirmed: true as const } : {}),
    ...(timedOut ? { hostTimedOut: true as const } : {}),
    // What the listing NAMES stayed, whether or not it is the whole slide; with `oldUnconfirmed` too it is a minimum.
    ...(notRemoved && notRemoved.still > 0 ? { oldNotRemoved: notRemoved.still } : {}),
    ...(notRemoved && notRemoved.still > 0 && notRemoved.still >= notRemoved.of
      ? { oldNoneRemoved: true as const }
      : {}),
  };
  if (err && typeof err === "object") {
    try {
      (err as Record<string, unknown>)[WRECKAGE_KEY] = wreckage;
      return err;
    } catch {
      /* frozen error — fall through and carry the wreckage on a fresh one */
    }
  }
  const carrier = new Error(errorText(err)) as Error & Record<string, unknown>;
  carrier[WRECKAGE_KEY] = wreckage;
  return carrier;
}

/** What an update destroyed before it failed, if it destroyed anything. */
export function wreckageOf(err: unknown): UpdateWreckage | undefined {
  if (!err || typeof err !== "object") return undefined;
  // hasOwnProperty, not `in` or a bare read: an error whose prototype chain
  // happens to carry this name would otherwise hand back something that is not
  // a wreckage at all, and the recovery path would act on it.
  if (!Object.prototype.hasOwnProperty.call(err, WRECKAGE_KEY)) return undefined;
  const w = (err as Record<string, unknown>)[WRECKAGE_KEY];
  return w && typeof w === "object" ? (w as UpdateWreckage) : undefined;
}

/**
 * Whether the last Insert drew a chart it could neither NAME nor TAG.
 *
 * `insertSceneIntoSlide` answers `null` when the host will not say where the new shape landed (no id
 * to hand back), and that one answer covers two charts the pane has to tell apart. If the config tag
 * landed, the chart is on the slide and can be selected and edited; "Done." is true. If it did not,
 * the chart is on the slide and is not an SSF chart, and with no id the settle has nothing to write
 * the tag onto. A target carries `lost` for that; `null` cannot, so the renderer says it here, the
 * way `slidesWithALostChart` says its fact: one pane, one host, one operation at a time, read once
 * by the caller straight after the insert returns and reset by the next insert.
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
 * The opposite of `markUntouched`, and the two never travel together on one error: "untouched" says the old chart is as it was, and
 * once a write has started that is only said when a fresh read of the shapes proved it (`half-write.ts`). This one says the shapes may
 * no longer match the chart's data: some are the old scene's, some the new one's, or the host would not say. The note names it and
 * tells the person not to use the chart as it is. Read by every consumer of `untouchedOf` (update, Same scale, Stop, Explode).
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
