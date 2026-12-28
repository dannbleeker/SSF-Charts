/**
 * The pause, retry and trace around re-reading shapes before they are grouped.
 */
import { trace } from "../core/trace";
import { loadedValue } from "./office-proxy-read";
import { boundedSync } from "./host-deadline";

/**
 * What the COLD re-read said, before the settled retry got its turn. TRACED, NOT COUNTED: `hostFriction` deliberately
 * ignores a first answer that a settled re-read then fills in, since reporting the host as failing on a chart that came
 * out fine would be wrong.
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
    // WHICH shapes, where that is the question: a short read names most of ours and its ids would be noise.
    ...(kind === "short" ? {} : listingFacts(created, items)),
  });
}

/** When and how fast one pre-grouping re-read answered. See `timedReReadSync`. */
export interface ReReadFacts {
  attempt: number;
  syncMs: number;
  sinceFirstMs: number;
  /** How many charts' slides that ONE sync listed. `syncMs` is the sync's, not one listing's: read it per listing only where this is 1. */
  charts: number;
}

/** The facts for a line only the LAST ask writes. `attempt` is left off: it is `REREAD_ATTEMPTS` on every one of them. */
export function lastAskFacts(f: ReReadFacts): Omit<ReReadFacts, "attempt"> {
  return { syncMs: f.syncMs, sinceFirstMs: f.sinceFirstMs, charts: f.charts };
}

/**
 * A retry that found the WHOLE chart: said, so a round can tell which chart a retry rescued. Not said on the first read,
 * where a whole match is ordinary.
 */
export function traceWholeOnRetry(index: number, drew: number, facts: ReReadFacts): void {
  trace("group", "the re-read came back whole on a retry", { index, drew, ...facts });
}

/** The pause before a retry of the pre-grouping re-read, and the line that says it happened. */
export async function pauseBeforeReRead(attempt: number, charts: number, slides: string): Promise<void> {
  // The wait this attempt actually takes, used for both the line and the pause.
  const waitMs = reReadWaitMs(attempt);
  trace("group", "re-reading the slide's shapes again after a settle delay", {
    // WHICH ASK this is: without it a second ask cannot be told from a first ask of another update call.
    attempt,
    charts,
    waitedMs: waitMs,
    slides,
  });
  if (waitMs > 0) await new Promise((r) => setTimeout(r, waitMs));
}

/**
 * One sync of the pre-grouping re-read, TIMED. Measured: every stale answer came back fast (median 24-29 ms) and every
 * answer that saw the new shapes took 223 ms or more, so a fast reply is the cheapest sign of a stale view.
 * `sinceFirstMs` counts from the start of the re-read.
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
 * The ids a re-read LISTED, for its trace line: a count cannot say what a stale listing is stale ABOUT (measured: it held
 * the shapes the slide had before the draw). The TAIL when there are more than the cap, since the newest shapes sit at
 * the end of the listing and are the ones a stale view leaves out. The ids are loaded already, so no host call.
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
 * How long to wait before asking a slide for its shapes a SECOND time, when the first answer was short or empty.
 *
 * PowerPoint Online does not populate a slide's shapes collection immediately after the slide is added; the workaround
 * is to wait a second or two before reading it (office-js#2903, the issue `SETTLE_MS` quotes for another symptom).
 * Without the retry, a chart on a slide this run just added gets a short or empty re-read, so it is not grouped and its
 * tag falls back to a `created` handle, which this host refused about seven times in ten (measured). What the host does
 * today is in `docs/WHAT-WE-KNOW.md`, checked by `scripts/claims.mjs` (`fresh-slides-group`).
 *
 * The pause is paid per PASS, not per chart (the whole batch re-reads in one sync), and only when a read came back short
 * or empty.
 */
let REREAD_RETRY_MS = 1_500;

/**
 * The pause before the LAST re-read: 2.5 s, where every earlier one is 1.5 s. A chart still stale after the third ask
 * was left ungrouped, and the drawing context then reached its anchor BY ID a quarter of a second later; this pause puts
 * one listing at about +5.5 s after the draw, well clear of the window already sampled. Paid only by charts still stale
 * after three asks.
 */
let REREAD_LAST_RETRY_MS = 2_500;

/** Test-only: a suite cannot spend a real 1.5 s per short re-read. The last pause follows the others unless a test names it. */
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
 * Measured: the host does not answer the same way twice. Over 161 archived rounds, 1,057 settle retries fired and 97
 * failures survived them (rescue rate 90.8%); a still-stale listing showed the slide as it was BEFORE the draw. The
 * pause is once per PASS, covering every chart still pending, so a further attempt costs one pause only while charts
 * remain. What it buys is the charts that would otherwise end as loose rectangles: they take the positional guess,
 * throw `addGroup`, and lose both the group and the config tag.
 *
 * Revert if the last ask never groups a chart in rounds where it fired (the `the re-read came back whole on a retry`
 * line after `attempt: 3`), or if a round gets materially slower.
 */
export const REREAD_ATTEMPTS = 3;
