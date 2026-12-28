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
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { READBACK_TIMEOUT_MS } from "./host-timing";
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
 * Delete named shapes from one slide, in a context of its own: this runs after a redraw that stalled, whose context cannot be
 * trusted to carry a repair. Best-effort. The count it answers is what the slide still lists after the delete, not the deletes
 * queued: a host that ignores `delete()` throws nothing.
 */
export function deleteShapesById(
  slideId: string,
  ids: string[],
  /**
   * Filled with how many of the shapes the delete is not confirmed for: the listing behind it never answered or could not be
   * trusted, so the number returned does not count them. Distinct from a shape the host kept (proven, and simply not in the
   * number returned). A caller that says what stays says these "may" stay.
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
  // One early read said "stayed", and the host lists a delete late: read again, patiently, before the note says so.
  const again = await readUntilGone(slideId, first.asked, async (left) => {
    const second: SweepOnce = { unconfirmed: 0, stayed: 0, asked: [] };
    await sweepOnce(slideId, left, second);
  });
  const stillThere = again.stopped ? 0 : (again.left?.length ?? 0);
  // After a Stop, no listing, or a listing that is not the whole slide, what it does not name is not known to be gone: "may
  // remain", never "could not be removed" and never counted gone.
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
  // Before the attempt, not after: these ids are wreckage of a stalled redraw, so the host stops vouching for them whether or not the
  // sweep takes them. Forgetting a survivor costs the probe one deferral; keeping a gone shape yields a confident `unreadable`.
  forgetNamedShape(ids);
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      // Bounded, all three: this runs right after the host stopped answering.
      await boundedSync(context, "finding the slide of a failed draw", READBACK_TIMEOUT_MS);
      if (!isLive(slide)) {
        trace("insert", "wreckage sweep could not resolve the slide", { slideId, strays: ids.length });
        // Neither seen nor deleted: "may remain".
        report.unconfirmed += ids.length;
        return 0;
      }
      const shapes = ids.map((id) => slide.shapes.getItemOrNullObject(id));
      for (const s of shapes) queueNullCheck(s);
      // The slide's shape count before any delete, in the sync that resolves them: see `idsStillOnSlide`.
      const countBefore = queueSlideShapeCount(() => slide);
      const listingBefore = queueSlideShapeIds(() => slide);
      await boundedSync(context, "finding the shapes of a failed draw", READBACK_TIMEOUT_MS);
      const idsBefore = readSlideShapeIds(listingBefore);
      let gone = 0;
      let unresolved = 0;
      const queuedIds: string[] = [];
      for (const [k, s] of shapes.entries()) {
        // `isLive`, not a raw `s.isNullObject`: every id here names a committed shape, so a host that will not resolve it has not
        // said it is gone, and the raw read throws `PropertyNotLoaded` on an unanswered proxy and took the whole sweep down.
        if (!isLive(s)) {
          unresolved++;
          continue;
        }
        s.delete();
        queuedIds.push(ids[k]);
        gone++;
      }
      // The slide's own listing and count are queued behind the deletes: `delete()` on a host that ignores it does not throw, and a
      // listing that answers is not a true one (short, empty, hollow, or under ids we hold nothing for), so it is checked against
      // the counts (`idsStillOnSlide`).
      const after = queueSlideShapeIds(() => slide);
      const countAfter = queueSlideShapeCount(() => slide);
      await boundedSync(context, "deleting the shapes of a failed draw", READBACK_TIMEOUT_MS);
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
      // An id the host would not resolve was neither seen nor deleted: "may remain", never "could not be removed".
      if (unresolved) report.unconfirmed += unresolved;
      gone -= stayed + unknown;
      // Deliberately no collection-read fallback after a refused sweep (see `docs/BACKLOG.md`, "THE RE-READ NEVER MATCHES OUR
      // IDS"). Measured: the collection lists freshly drawn shapes under ids other than those returned at creation, so nothing
      // matches (recovered 0 in seven firings, an extra sync each). Matching by name or "the last N" is not legal for a delete:
      // it would take shapes the caller never named.
      // The strays were drawn by this run, so the slide's count owes back every one the sweep committed (`slideHoldsOnlyChart` reads it).
      forgetShapesDrawnOn(slideId, gone);
      // Trace the success too: an absent failure line is no answer (a healthy round sweeps no wreckage and is just as silent).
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
 * Remove the shapes of a first attempt that landed after its repair drew the chart again, and say how many could not be removed.
 * The host may show them seconds late (`settleTiming.late`), so the slide is read patiently and each one listed is deleted; then it
 * is read until a read finds none (a copy can show up on the checking read). What is still listed after the last delete is a
 * second copy that stays. 0 when there was no late copy or it went, "unknown" when the last look was not answered. Never throws.
 */
async function clearLateCopies(slideId: string, ids: string[]): Promise<number | "unknown"> {
  let stuck: number | "unknown" = "unknown";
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
      stuck = found?.length ?? "unknown";
      if (!found?.length) break;
      await sweepShapesById(slideId, found);
    }
    if (stuck) stuck = (await present())?.length ?? stuck;
  } catch (err) {
    trace("draw", "watching for a late copy failed", { error: errorText(err) });
  }
  if (stuck === "unknown") trace("draw", "could not look for a late copy of the first draw");
  else if (stuck) trace("draw", "a second copy of the chart stays on the slide", { shapes: stuck });
  return stuck;
}

/** The very end of an update: for every chart whose repair replaced a first attempt, look for it, remove it, and say what stays. */
export async function watchForLateCopies(
  targets: EditTarget[],
  watch: Map<number, { slideId: string; ids: string[] }>,
): Promise<void> {
  for (const [i, w] of watch) {
    const stuck = await clearLateCopies(w.slideId, w.ids);
    if (stuck && targets[i])
      targets[i] = { ...targets[i], ...(stuck === "unknown" ? { secondCopyUnknown: true } : { secondCopy: stuck }) };
  }
}
