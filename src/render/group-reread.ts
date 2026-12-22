/**
 * The pause, retry and trace around re-reading shapes before they are grouped.
 */
import { trace } from "../core/trace";
import { loadedValue } from "./office-proxy-read";
import { boundedSync } from "./host-deadline";

/**
 * TWICE, AND ONLY WHERE THE TWO AGREE — because one read of this host is not a
 * measurement.
 *
 * Round 084 is the whole reason. Four slides reported growing by 23 shapes; the
 * deck inventory taken at the end of that same round showed each of them holding
 * ONE shape named `PowerChart`, which is what a group is called. Every one of
 * them had logged `grouped the chart's shapes {partial:0, by:"ids"}` 1.3 seconds
 * BEFORE the count was taken, in a sync that had already resolved, from a
 * context that had already closed.
 *
 * The count was 24 — exactly `drewInner`, and 24 rather than 25. That single
 * digit is the diagnosis: the host had caught up with the delete of the old
 * group and with all three draw batches, and not with the `addGroup`. So
 * `getCount()` can lag a commit this code has already awaited, and a single read
 * inside that window invents a chart-sized leak that never happened.
 *
 * A phantom is worse than a gap here. The reading exists to answer whether an
 * update strands shapes, and a false positive sends someone hunting a bug that
 * is not there — which is what this instrument did on its first outing, in the
 * one round it has ever produced a non-zero number.
 *
 * Two reads a settle-delay apart. A slide whose reads disagree used to be
 * dropped entirely — and that threw away the only half that is ever right.
 *
 * MEASURED ACROSS THE ARCHIVE: 76 readings were discarded this way, the deck can
 * adjudicate ALL 76, and
 *
 *     the SECOND read matched the deck's final count   48 times
 *     the FIRST read matched it                         0 times, never once
 *
 * (the other 28 are slides whose count changed again afterwards, where neither
 * read can be checked — not cases where the first was right). The first read is
 * the known-stale one: it is taken before the host has caught up with an
 * `addGroup` it has already committed, which is why it reads 24 where the slide
 * holds 1.
 *
 * So the second read is kept and MARKED as unsettled, rather than thrown away.
 * The pool decides what an unsettled reading is worth; discarding a fifth of the
 * instrument's output — concentrated on exactly the freshly-added slides it
 * exists to measure — was deciding that for it.
 */
/**
 * What the COLD re-read said, before the settled retry got its turn.
 *
 * THE HOLE THIS FILLS MADE A SENTENCE UNREADABLE. Every claim of the form "no
 * re-read has come back short since the retry shipped" compares a POST-SETTLE
 * read against the 42 archived short reads, which were all COLD — different
 * units, and the archive cannot tell you whether the cold read still comes back
 * short, because attempt 0 pushed to `retry` and returned in silence.
 *
 * So #586's subset branch being unexercised may mean the fault has gone, or may
 * mean the retry hides it. Those want opposite responses and nothing could
 * separate them.
 *
 * TRACED, NOT COUNTED. `hostFriction` deliberately ignores a first answer that a
 * settled re-read then fills in — reporting the host as failing on a chart that
 * came out fine would be the opposite error. Recording what happened is a
 * different thing from blaming the host for it.
 */
export function traceColdReRead(
  kind: "empty" | "zero-match" | "short",
  index: number,
  created: readonly PowerPoint.Shape[],
  items: readonly PowerPoint.Shape[] | undefined,
  facts: ReReadFacts,
  matched?: number,
): void {
  trace("group", "the cold re-read fell short — asking again after the settle", {
    kind,
    index,
    drew: created.length,
    ...(matched === undefined ? {} : { matched }),
    listed: items?.length ?? 0,
    ...facts,
    // WHICH shapes, where that is the question: a listing that named none of
    // ours. A short read names most of ours, and its ids would only be noise.
    ...(kind === "short" ? {} : listingFacts(created, items)),
  });
}

/** When and how fast one pre-grouping re-read answered. See `timedReReadSync`. */
export interface ReReadFacts {
  attempt: number;
  syncMs: number;
  sinceFirstMs: number;
  /**
   * How many charts' slides that ONE sync listed. `syncMs` is the sync's, not
   * one listing's: in a pass of several charts every line carries the same time,
   * and a fresh listing's slow answer lands on a stale one's line too. Read
   * `syncMs` as a per-listing signal only where this is 1.
   */
  charts: number;
}

/**
 * The facts for a line only the LAST ask writes (`came back empty`, `matched
 * only some`, `named none`). `attempt` is left off: it is `REREAD_ATTEMPTS` on
 * every one of them by construction, and a field that cannot vary is what the
 * flat-field report exists to flag. The settle-delay line before it says which
 * ask it was.
 */
export function lastAskFacts(f: ReReadFacts): Omit<ReReadFacts, "attempt"> {
  return { syncMs: f.syncMs, sinceFirstMs: f.sinceFirstMs, charts: f.charts };
}

/**
 * A retry that found the WHOLE chart. Said, because nothing else is: a whole
 * match wrote no line, so a round could not tell which chart an ask rescued in
 * a pass of several, and the fresh listing's timing (the other half of the
 * fast-means-stale contrast) was never recorded. Not on the first read, where
 * a whole match is the ordinary case and a line per chart would be noise.
 */
export function traceWholeOnRetry(index: number, drew: number, facts: ReReadFacts): void {
  trace("group", "the re-read came back whole on a retry", { index, drew, ...facts });
}

/**
 * The pause before a retry of the pre-grouping re-read, and the line that says
 * it happened. Out of `groupAndTagAll` so that function does not grow.
 */
export async function pauseBeforeReRead(attempt: number, charts: number, slides: string): Promise<void> {
  // THE WAIT THIS ATTEMPT ACTUALLY TAKES, named once and used for both the line
  // and the pause. The line used to print `REREAD_RETRY_MS` whatever the pause
  // was, which was true only while every pause was the same.
  const waitMs = reReadWaitMs(attempt);
  trace("group", "re-reading the slide's shapes again after a settle delay", {
    // WHICH ASK THIS IS, without which the second one is invisible.
    //
    // `REREAD_ATTEMPTS` went 1 -> 2 in #709 to rescue the 97 charts whose
    // re-read survives the first pause. Round 187 then recorded five retry passes
    // and no survivors — and NOTHING IN THE TRACE COULD SAY whether any of those
    // five was a second ask or whether all five were first asks from five
    // separate update calls. The change would have read as working, or as inert,
    // on identical evidence.
    //
    // That is the house defect aimed at a change made to cure it: a counter that
    // cannot distinguish the thing it was raised to measure.
    attempt,
    charts,
    waitedMs: waitMs,
    slides,
  });
  if (waitMs > 0) await new Promise((r) => setTimeout(r, waitMs));
}

/**
 * One sync of the pre-grouping re-read, TIMED.
 *
 * HOW LONG THE HOST TOOK, AND WHEN. Across rounds 500-542 every stale answer
 * came back fast (median 24-29ms) and every answer that saw the new shapes took
 * 223ms or more. A fast reply that looks like a local one is the cheapest sign
 * of a stale view there is, and it was never recorded. `sinceFirstMs` counts
 * from the start of the re-read, which places each ask on the clock the
 * 2026-12-15 investigation used.
 */
export async function timedReReadSync(
  context: PowerPoint.RequestContext,
  attempt: number,
  startedAt: number,
  charts: number,
): Promise<ReReadFacts> {
  const issuedAt = Date.now();
  await boundedSync(
    context,
    attempt === 0
      ? "re-reading the slide's shapes before grouping"
      : "re-reading the slide's shapes after a settle delay",
  );
  const now = Date.now();
  return { attempt, syncMs: now - issuedAt, sinceFirstMs: now - startedAt, charts };
}

/** What a listing named, against what the chart drew. See `listedIdsForTrace`. */
export function listingFacts(
  created: readonly PowerPoint.Shape[],
  items: readonly PowerPoint.Shape[] | undefined,
): ReturnType<typeof listedIdsForTrace> & ReturnType<typeof ourIdsForTrace> {
  return { ...listedIdsForTrace(items), ...ourIdsForTrace(created) };
}

/** How many listed ids a re-read line carries. A slide can hold hundreds. */
const LISTED_IDS_CAP = 40;

/**
 * The ids a re-read LISTED, for its trace line, which kept only counts until
 * 2026-12-15.
 *
 * A count cannot say what a stale listing is stale ABOUT. Round 540's slide 257
 * listed 3 shapes where the chart had just drawn 9, and whether those 3 were the
 * shapes the slide held before the draw (ids 26, 43 and 60) could only be
 * inferred from the end-of-round inventory. With the ids on the line it is read
 * off. The ids are already loaded, so this costs no host call.
 *
 * The TAIL when there are more than the cap: the newest shapes sit at the end of
 * the listing, and they are the ones a stale view leaves out.
 */
function listedIdsForTrace(items: readonly PowerPoint.Shape[] | undefined): {
  listedIds: (string | null)[];
  listedIdsCut?: number;
} {
  const all = items ?? [];
  const tail = all.slice(-LISTED_IDS_CAP).map((sh) => loadedValue(() => sh.id) ?? null);
  return all.length > LISTED_IDS_CAP
    ? { listedIds: tail, listedIdsCut: all.length - LISTED_IDS_CAP }
    : { listedIds: tail };
}

/** The first and last id this chart drew, so a listing can be placed against them. */
function ourIdsForTrace(created: readonly PowerPoint.Shape[]): { ourFirstId: string | null; ourLastId: string | null } {
  const first = created[0];
  const last = created[created.length - 1];
  return {
    ourFirstId: first ? (loadedValue(() => first.id) ?? null) : null,
    ourLastId: last ? (loadedValue(() => last.id) ?? null) : null,
  };
}

/**
 * How long to wait before asking a slide for its shapes a SECOND time, when the
 * first answer was short or empty.
 *
 * This is the same remedy as `SETTLE_MS` and `BLANK_REREAD_DELAY_MS` applied to
 * the one read that had never had it — and it is the first thing here that came
 * out of the office-js tracker rather than out of a round.
 *
 * **What the tracker says.** PowerPoint Online does not populate a slide's
 * shapes collection immediately after the slide is added; the workaround
 * everyone converges on is to wait a second or two before reading it
 * (office-js#2903, echoed in #5022 — the same issue `SETTLE_MS` above already
 * quotes for a different symptom).
 *
 * **Why it was not applied here sooner.** This repo had read #2903 and filed it
 * as "upstream has nothing, `sleep(2000)` only". That was a fair reading while
 * the failure looked like a TAG problem. It is the wrong reading now: the
 * failure has been isolated to exactly the state the workaround addresses.
 * **SUPERSEDED 2026-08-25: that 1% is now 36 of 36.** The measurement below is
 * — see `scripts/claims.mjs`, claim `fresh-slides-group`, re-checked every round.
 * kept because it is why the code exists, not because it describes the host
 * today — see `docs/WHAT-WE-KNOW.md`, checked every round by `scripts/claims.mjs`.
 *
 * Measured over the whole round archive on 2026-08-15:
 *
 *     slide already had shapes   82 chart(s), 81 grouped = 99%
 *     freshly added, empty       74 chart(s),  1 grouped =  1%
 *
 * A chart drawn onto a slide this run has just added gets a pre-grouping re-read
 * that comes back short or empty, so it is not grouped, so its tag falls back to
 * a `created` handle — which this host refuses about seven times in ten.
 *
 * **1500ms, and the cost is bounded and rare.** It is paid per PASS and not per
 * chart, because the whole batch re-reads in one sync — so a deck-wide update
 * that loses five charts waits once, not five times. It is paid ONLY when the
 * first read came back short or empty; a complete read costs nothing at all. And
 * when the second read is short too, everything falls through to the behaviour
 * that was there before, so the worst case is today plus a second and a half.
 */
let REREAD_RETRY_MS = 1_500;

/**
 * The pause before the LAST re-read: 2.5s, where every earlier one is 1.5s.
 *
 * ADDED 2026-12-15 WITH THE FOURTH ASK, on the owner's go. A chart whose re-read
 * is still stale after the third ask was, until then, left ungrouped about 3.05s
 * after its draw settled. In every such case on record the drawing context then
 * reached the chart's anchor BY ID a quarter of a second later, in the tag
 * batch. Whether a LISTING would have seen the shapes by then has never been
 * observed, because no listing was ever taken that late. This pause puts one
 * there, at about +5.5s.
 *
 * Longer than the others rather than a fourth 1.5s, because a fourth 1.5s lands
 * at about +4.5s, and the point of the ask is to land well clear of the window
 * the archive has already sampled. It is paid only on charts still stale after
 * three asks: about 0.4 of a pass per round across rounds 500-542.
 */
let REREAD_LAST_RETRY_MS = 2_500;

/**
 * Test-only: a suite cannot spend a real 1.5s per short re-read.
 *
 * The last pause follows the others unless a test names it, so every existing
 * `_setReReadRetryDelayForTest(0)` keeps meaning "no waiting at all".
 */
export function _setReReadRetryDelayForTest(ms: number, lastMs = ms): void {
  REREAD_RETRY_MS = ms;
  REREAD_LAST_RETRY_MS = lastMs;
}

/** The pause before re-read `attempt` (1 to `REREAD_ATTEMPTS`). The last waits longer. */
export function reReadWaitMs(attempt: number): number {
  return attempt >= REREAD_ATTEMPTS ? REREAD_LAST_RETRY_MS : REREAD_RETRY_MS;
}

/**
 * How many EXTRA attempts the pre-grouping re-read gets. Three.
 *
 * RAISED FROM 2 TO 3 ON 2026-12-15, the owner's call, AS AN EXPERIMENT THAT
 * NAMES ITS OWN REFUTATION.
 *
 * What it reaches: the charts whose re-read is still stale after the third ask.
 * Rounds 500-542 declined 23 charts out of about 895 this way. 13 were one
 * self-test draw, which ended ungrouped 13 times in 33. What the host did on all
 * 13 is now known from the archive. The re-read listed slide 257 as it was
 * BEFORE the draw: 3 shapes, while a fresh read after the skip listed 12,
 * anchor included. The chart then kept its config tag and its parts list and
 * lost its group and its alt text.
 *
 * The bet is that elapsed time alone clears that stale view by about +5.5s. The
 * pause before this ask is longer, for the reason `REREAD_LAST_RETRY_MS` gives.
 * The other candidate is something in the tag batch that follows (it opens with
 * `bindings.add(created[0])`). The observation listing after the tags, at the
 * end of `groupAndTagAll`, is there to separate the two in the same rounds.
 *
 * HOW TO READ IT, decided before any round ran:
 *
 *     `re-reading … after a settle delay` {attempt: 3}, then, per chart,
 *       `the re-read came back whole on a retry`   time cleared it; keep this
 *       `the re-read named none …`                 time alone did not, by +5.5s
 *       `the re-read matched only some …`          partly; neither of the above
 *
 * This read `grouped the chart's shapes` as the success line until the whole
 * line existed (the same day). That line is one per call, for every chart that
 * grouped on any read, so in a pass of several it cannot say which chart the
 * fourth ask cleared, and it also follows a subset group. A whole read whose
 * group the host then REFUSES is a rescue of the listing and a different fault
 * in the grouping: the listing question is answered either way.
 *
 * Judge it by those lines, not by the resize scenario's skip rate. At 13 in 33,
 * one or no skip in six rounds happens by chance about a quarter of the time.
 * And not by `reReadsRepaired` before this build: it counted every chart on
 * the last attempt as repaired, failures included, and was corrected in the same
 * change.
 *
 * Revert if the fourth ask never groups a chart in rounds where it fired, or if
 * a round gets materially slower. If the chart is still loose after it, it ends
 * exactly as it did before, 2.5s later.
 *
 * RAISED FROM 1 TO 2 ON 2026-08-23, and the argument it replaces was wrong on
 * both halves.
 *
 * It read: "a third would only be waiting on a host that has already answered
 * the same way twice, at a second and a half a go, on the path a deck-wide
 * update runs for every chart."
 *
 * THE HOST DOES NOT ANSWER THE SAME WAY TWICE. Pooled over 161 archived rounds:
 *
 *     settle retries fired                 1057
 *     failures that SURVIVED the retry       97
 *     rescue rate                          90.8%
 *
 * The first ask fails on roughly half the charts this loop sees, and the pause
 * plus a fresh slide handle fixes nine in ten of them. A host that changes its
 * answer 91% of the time is the opposite of one that has settled.
 *
 * AND THE PAUSE IS NOT PER CHART. Look at the loop: the `await` sits under
 * `if (attempt > 0)`, once per PASS, covering every chart still pending — and
 * `pending` shrinks to `retry` each time round. A further attempt therefore
 * costs one pause only while charts remain, which across the archive is 97
 * events in 161 rounds — **about one second per round**, not a second and a half
 * per chart.
 *
 * What it buys is the population that currently ends as loose rectangles: those
 * 97 are the charts whose re-read named nothing, which then take the positional
 * guess, throw `addGroup`, and lose both the group and the config tag.
 *
 * STAKED IN THE JOURNAL, NOT THE LEDGER, and deliberately. The claim is that a
 * RATE falls; `trace-line-present` can only assert a line is absent, and staking
 * an absolute where the data supports a rate is what made #684 read `held` on
 * evidence recorded before the change existed. Revert if `re-read named none` does not fall, if a
 * round gets materially slower, or if any counter moves the wrong way. Three
 * shipped-broken fixes in this repo came from changing this path on a theory,
 * so this one names its refutation in advance.
 */
export const REREAD_ATTEMPTS = 3;
