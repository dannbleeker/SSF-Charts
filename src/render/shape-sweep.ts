/**
 * Deleting shapes by id from a slide, and the watch for copies the host shows late.
 *
 * `deleteShapesById` and `sweepShapesById` delete in a context of their own and answer what the slide still lists;
 * `watchForLateCopies` looks again after an update for a first draw that arrived late. Split out of `update-chart.ts`.
 */
import { trace } from "../core/trace";
import { isLive, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import type { EditTarget } from "./render-types";
import { forgetShapesDrawnOn } from "./run-state";
import { forgetNamedShape } from "./named-shape";
import { ppRun } from "./host-run";
import { unwinding } from "./view-settle";
import {
  idsStillOnSlide,
  queueSlideShapeCount,
  queueSlideShapeIds,
  readSlideShapeIds,
  shapeCountOf,
} from "./draw-debris";
import { freshSlideFacts, pauseMs, readUntilGone, settleTiming } from "./draw-first";

/**
 * Delete named shapes from one slide, in a context of its own.
 *
 * A fresh context on purpose: this runs after a redraw that stalled, and the
 * context it stalled in is exactly the one that cannot be trusted to carry a
 * repair. Best-effort — a stray that will not go is worth less than the
 * recovery that follows it. The count it answers is what the slide still lists after the delete, not the deletes queued: a
 * host that ignores `delete()` throws nothing.
 */
export function deleteShapesById(
  slideId: string,
  ids: string[],
  /**
   * Filled with how many of the shapes the delete is NOT confirmed for: the listing behind it never answered or could not be
   * trusted, so "gone" is not what it says and the number returned does not count them. Distinct from a shape the host kept
   * (that one is proven, and is simply not in the number returned). A caller that says what stays says these "may" stay.
   */
  report?: { unconfirmed: number },
): Promise<number> {
  // A sweep of wreckage: after a Stop it waits out the view settle and is then sent (`unwinding`), not abandoned.
  return unwinding(() => sweepShapesById(slideId, ids, report));
}

export async function sweepShapesById(
  slideId: string,
  ids: string[],
  report?: { unconfirmed: number },
): Promise<number> {
  const first: SweepOnce = { unconfirmed: 0, stayed: 0, asked: [] };
  const gone = await sweepOnce(slideId, ids, first);
  if (report) report.unconfirmed += first.unconfirmed;
  if (!first.stayed) return gone;
  // ONE EARLY READ SAID "STAYED", AND THE HOST LISTS A DELETE LATE (trace h2): read again, patiently, before the note says so.
  const again = await readUntilGone(slideId, first.asked, async (left) => {
    const second: SweepOnce = { unconfirmed: 0, stayed: 0, asked: [] };
    await sweepOnce(slideId, left, second);
  });
  const stillThere = again.stopped ? 0 : (again.left?.length ?? 0);
  // A Stop, a host that answered no listing, or a listing that is not the whole slide (a short one names none of them too): what it
  // does not name is not KNOWN to be gone, so "may remain", never "could not be removed" and never counted gone.
  const proven = !again.stopped && !!again.left && !!again.facts?.whole;
  const recovered = proven ? Math.max(0, first.stayed - stillThere) : 0;
  const unknown = proven ? 0 : first.stayed - stillThere;
  if (report) report.unconfirmed += unknown;
  trace(
    "insert",
    stillThere && !again.stopped
      ? "the host ignored the delete of wreckage"
      : "the delete of wreckage showed up late or not at all",
    { slideId, asked: first.asked.length, stayed: stillThere, recovered, reads: again.reads, stopped: again.stopped },
  );
  if (recovered) forgetShapesDrawnOn(slideId, recovered);
  return gone + recovered;
}

/** What one pass of the sweep found: the ids it asked to delete, how many a listing still named after it, and how many nobody vouches for. */
interface SweepOnce {
  unconfirmed: number;
  stayed: number;
  asked: string[];
}

async function sweepOnce(slideId: string, ids: string[], report: SweepOnce): Promise<number> {
  if (!ids.length) return 0;
  // BEFORE the attempt, not after it. These ids are wreckage from a redraw that
  // stalled, so they are no longer ids this host will vouch for whether or not
  // the sweep manages to take them. The asymmetry decides it: forgetting a shape
  // that turns out to survive costs the probe one deferral, which is honest,
  // while keeping one that is gone produces a confident `unreadable` that reads
  // as office-js #2903. Rounds 242 and 243 are what that looks like.
  forgetNamedShape(ids);
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      if (!isLive(slide)) {
        trace("insert", "wreckage sweep could not resolve the slide", { slideId, strays: ids.length });
        return 0;
      }
      const shapes = ids.map((id) => slide.shapes.getItemOrNullObject(id));
      for (const s of shapes) queueNullCheck(s);
      // How many shapes the slide holds before any delete, in the sync that resolves them: see `idsStillOnSlide`.
      const countBefore = queueSlideShapeCount(() => slide);
      const listingBefore = queueSlideShapeIds(() => slide);
      await context.sync();
      const idsBefore = readSlideShapeIds(listingBefore);
      let gone = 0;
      let unresolved = 0;
      const queuedIds: string[] = [];
      for (const [k, s] of shapes.entries()) {
        // Through `isLive`, not a raw `s.isNullObject`. Every id here names a
        // shape that COMMITTED, so it is on the slide by construction — a host
        // that will not resolve it has not told us the stray is gone. The raw
        // read was worse than wrong: on an unanswered proxy it throws
        // `PropertyNotLoaded`, which took the whole sweep down and left the
        // catch below reporting 0 for the addressable strays too.
        if (!isLive(s)) {
          unresolved++;
          continue;
        }
        s.delete();
        queuedIds.push(ids[k]);
        gone++;
      }
      // The slide's own listing and shape count, queued behind the deletes so the same sync answers them: `delete()`
      // on a host that ignores it does not throw, and a count taken at the call said "gone" over shapes still on the
      // slide (the caller then said nothing). A listing that answers is not a listing that is true (short, empty, hollow
      // or under ids we hold nothing for), so it is checked against the counts: see `idsStillOnSlide`.
      const after = queueSlideShapeIds(() => slide);
      const countAfter = queueSlideShapeCount(() => slide);
      await context.sync();
      const { stayed, unproven } = idsStillOnSlide(
        after,
        queuedIds,
        { before: shapeCountOf(countBefore), after: shapeCountOf(countAfter) },
        idsBefore,
      );
      report.stayed = stayed;
      report.asked = queuedIds;
      // Of the rest, nothing is known when no listing proven whole (or count) answered: not counted gone, and said as unconfirmed.
      const unknown = unproven ? queuedIds.length - stayed : 0;
      if (unknown) {
        trace("insert", "nothing the host answered says the wreckage is gone", {
          slideId,
          asked: queuedIds.length,
          stayed,
        });
        report.unconfirmed += unknown;
      }
      // An id the host would not resolve was neither seen on the slide nor deleted: the note says "may remain", never "could not be
      // removed" (a delete nobody answered, then a rollback, left the slide empty under that sentence on 2026-12-23).
      if (unresolved) report.unconfirmed += unresolved;
      gone -= stayed + unknown;
      /**
       * A COLLECTION-READ FALLBACK WAS BUILT HERE AND REMOVED. Do not add it
       * back without reading this and `docs/BACKLOG.md`'s "THE RE-READ NEVER
       * MATCHES OUR IDS".
       *
       * The reasoning that gets you here is sound and I followed it: a by-id
       * lookup through a slide handle a sync old is the one thing this host
       * reliably refuses, a collection read is the one thing it honours, and
       * `reReadRefusedShapes` uses exactly that asymmetry on the update path
       * every round. When the sweep is refused it leaves everything — 239
       * refused sweeps across the archive left 248 shapes and never took a
       * partial bite — and `what a chart kind costs` walked its slide from 0 to
       * 61 shapes that way before the tab died on 2026-09-07.
       *
       * ROUND 431 MEASURED IT AND IT REPAIRS NOTHING. The fallback fired seven
       * times, threw never, and recovered zero every time while the collection
       * happily listed shapes:
       *
       *     asked  1  listed  8   recovered 0
       *     asked  1  listed 12   recovered 0
       *     asked 10  listed 14   recovered 0
       *     asked  1  listed 31   recovered 0
       *
       * The shapes ARE there and the host DOES list them. It lists them under
       * ids that are not the ones it returned at creation, so nothing we hold
       * matches. That is the defect rounds 068/069 named, `matched 0` against
       * `listed 9, 10, 16, 17`, and its own entry records that a 1.5-second
       * settle does not change it. `reReadRefusedShapes` succeeds because the
       * charts it re-reads were drawn in an EARLIER round and have settled; a
       * shape drawn seconds ago is a different population and I generalised
       * across it.
       *
       * So the fallback cost one extra sync per refused sweep — eight a round
       * here, on a host where office-js#6329 says every sync forces a document
       * save — and repaired nothing. Matching by anything other than id (name,
       * or "the last N on the slide") is how the grouping fallback works and is
       * not legal for a DELETE: it would take shapes the caller never named.
       *
       * The route this leaves is the one the backlog already parks:
       * `bindings.add` takes the live Shape proxy inside the batch that created
       * it, with no id round trip and no collection read — the two things that
       * fail above.
       */
      // The strays were drawn by this run by construction, so the slide's count
      // owes back every one the sweep committed — and this is the sweep that
      // runs before `slideHoldsOnlyChart`, which now reads that count.
      forgetShapesDrawnOn(slideId, gone);
      // Say what was left. Both callers use this sweep as the precondition for
      // what they do next — the picture fallback draws over whatever is still
      // there, `slideHoldsOnlyChart` gates the slide swap on the slide being
      // clean, and Stop's promise that nothing is left behind rests on it —
      // and all three used to be handed a bare number that could not say
      // whether it meant "nothing to do" or "could not touch any of it".
      // THE POSITIVE, not just the failure. This loop is the only place left in
      // production that resolves a shape by id through a slide handle resolved
      // a SYNC AGO, and `shape-resolve-held-slide-proxy` — the probe that asks
      // whether this host permits that — has answered `no-scratch-shape` in all
      // 133 archived rounds and will keep doing so: it needs an id for a fresh
      // shape, which this host refuses to give.
      //
      // So this sweep is the only witness, and until now it testified only
      // against: a line when the host would not resolve, nothing at all when it
      // did. An absent failure line is not an answer — a healthy round sweeps no
      // wreckage and produces the same silence.
      if (gone)
        trace("insert", "resolved a shape by id through a slide handle a sync old", { slideId, resolved: gone });
      if (unresolved) trace("insert", "wreckage the host would not resolve", { slideId, unresolved, swept: gone });
      return gone;
    });
  } catch {
    // The sweep itself threw (a refused or a timed-out sync): a delete it queued may have landed, so none is confirmed either way.
    report.unconfirmed += ids.length;
    return 0;
  }
}

/**
 * Remove the shapes of a first attempt that landed AFTER its repair drew the chart again, and say how many could not be removed. The
 * host may show them seconds late (`settleTiming.late`), so the slide is read, patiently, for them, and each one listed is deleted. Then
 * the slide is read until a read finds none (a copy can show up on the very read that checks): what is still listed after the last
 * delete is a second copy that stays. 0 when there was no late copy or it went. Never throws.
 */
async function clearLateCopies(slideId: string, ids: string[]): Promise<number> {
  let stuck = 0;
  const present = async (): Promise<string[] | undefined> => {
    const facts = await freshSlideFacts(slideId);
    return facts?.ids ? ids.filter((id) => facts.ids!.has(id)) : undefined;
  };
  try {
    for (const ms of [...settleTiming.late, ...settleTiming.late.slice(0, 1), ...settleTiming.late.slice(0, 1)]) {
      await pauseMs(ms);
      const found = await present();
      if (!found?.length) continue;
      await sweepShapesById(slideId, found);
      trace("draw", "a late copy of the first draw appeared — removed it", { shapes: found.length });
    }
    // Checked, and removed again if it came in on the check itself.
    for (let round = 0; round < 3; round++) {
      const found = await present();
      stuck = found?.length ?? 0;
      if (!stuck) break;
      await sweepShapesById(slideId, found!);
    }
    if (stuck) stuck = (await present())?.length ?? stuck;
  } catch (err) {
    trace("draw", "watching for a late copy failed", { error: errorText(err) });
  }
  if (stuck) trace("draw", "a second copy of the chart stays on the slide", { shapes: stuck });
  return stuck;
}

/** The very end of an update: for every chart whose repair replaced a first attempt, look for it, remove it, and say what stays. */
export async function watchForLateCopies(
  targets: EditTarget[],
  watch: Map<number, { slideId: string; ids: string[] }>,
): Promise<void> {
  for (const [i, w] of watch) {
    const stuck = await clearLateCopies(w.slideId, w.ids);
    if (stuck && targets[i]) targets[i] = { ...targets[i], secondCopy: stuck };
  }
}
