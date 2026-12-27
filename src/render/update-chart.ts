/**
 * Updating charts that are already on the deck: in place where it can, a redraw where it must.
 *
 * What a redraw leaves is said: shapes the host ignored the delete of (`oldNotRemoved`), the old chart's shapes that the
 * list named and the update could not prove its own or find (`leftKept`, `parts-list-kept.ts`), and the new chart's
 * shapes its group did not take (`looseShapes`). Nothing is deleted to make any of them come out.
 */
import { type Scene } from "../core/scene";
import { trace, traceAbout, tracing } from "../core/trace";
import { hasUpdateAnswer, withoutUpdateAnswer } from "./render-types";
import type { EditTarget, InsertOptions, UpdateAnswer, UpdatedTargets } from "./render-types";
import { drawKey, hostFrictionCounts } from "./run-state";
import { forgetGroupReadRefusal, ppRun } from "./host-run";
import { slideShapeCounts } from "./deck-slides";
import { frameOriginAt } from "./frame-origin";
import { type Grouping } from "./group-tag";
import { isStopRequested } from "./run-stop";
import type { SeenOnTheSlide } from "./shape-evidence";
import { tryInPlaceUpdate } from "./in-place";
import { tidyBindings } from "./anchor-binding";
import { assertDrawable } from "./scene-limit";
import { type ChartBox } from "./settle";
import { ZOrderPlan } from "./z-order";
import {
  bindingChores,
  chartsToSettle,
  finishedTargets,
  recordNamed,
  updatedTargetsFor,
  withPerItemAnswer,
} from "./update-answer";
import {
  type RedrawChart,
  type RedrawLedger,
  type SlideChurn,
  groupThenRemoveOld,
  redrawChart,
  redrawOptions,
  settleStoppedWrite,
} from "./update-redraw";
import { resolveChartsToUpdate } from "./update-resolve";

/**
 * Replace an existing SSF Charts group with a re-rendered scene, in place.
 *
 * `null` is a chart that is gone, or that nothing was done to. `answer.unconfirmed` is set, with `null`, when the host
 * could not be asked whether the chart is still there (`UpdatedTargets.unconfirmed`): it is not gone, and a caller that
 * says it is makes the person insert a duplicate. `answer.settingsGone` is set, with `null`, when the shape is there and holds no
 * settings (`UpdatedTargets.settingsGone`): the add-in cannot find the chart, and it may still be on the slide.
 */
export async function updateChartInSlide(
  scene: Scene,
  target: EditTarget,
  opts: InsertOptions = {},
  answer?: UpdateAnswer,
): Promise<EditTarget | null> {
  return traceAbout(drawKey(), () => updateChartInSlideInner(scene, target, opts, answer));
}

/**
 * The same label the draw path gets (see `drawKey`): an update that cannot map its nodes to shapes REDRAWS, and those redraws issue
 * batches carrying `onSlide` readings like a fresh draw, which need a label to be joined to anything. Here rather than in
 * `updateChartsInSlides`, which shares one set of syncs across every chart in its batch and has no per-item seam to wrap. The
 * rescale's own `traceAbout({ chart: "i/n" })` still wins, because `drawKey` only mints when nothing has been named.
 */
async function updateChartInSlideInner(
  scene: Scene,
  target: EditTarget,
  opts: InsertOptions = {},
  answer?: UpdateAnswer,
): Promise<EditTarget | null> {
  const updated = await updateChartsInSlides([{ scene, target, opts }]);
  const [next] = updated;
  if (answer && updated.unconfirmed.length) answer.unconfirmed = true;
  if (answer && updated.settingsGone.length) answer.settingsGone = true;
  if (answer && next && updated.perItem[0] === null) answer.untouched = true;
  // Say so when nothing comes back: a null is how `explode a degraded picture` fails, and the scenario's own note can only report
  // what it OBSERVED (the chart is still on the slide), not whether the batch resolved the shape, whether the picture fill was the
  // step that failed, or whether an id was refused on the way.
  if (!next)
    trace("update", "the update produced no target for this chart", {
      slideId: target.slideId,
      shapeId: target.shapeId,
      // The picture path is the one that fails intermittently, so whether this update carried one is the first thing a reader needs.
      asPicture: !!opts.pictureBase64,
      parts: target.partIds?.length ?? 0,
      // Cumulative for the session; a reader differences them against the scenario's own start, as `updateLossNote` does.
      idRefusals: hostFrictionCounts().idRefusals,
    });
  return next ?? null;
}

/**
 * Does an update leave the rest of an UNGROUPED chart behind? PowerPoint on the web ungroups every chart it cannot group, so an
 * ungrouped chart's identity is its CHART_PARTS_TAG, and an update that cannot read that list deletes the one shape it can name and
 * redraws all of them. Only ungrouped charts write the tag, so a count of charts with "no parts list" mostly counts grouped charts
 * correctly having none.
 *
 * The one reading is `growth`: the slide's own top-level shape count before the update against the count after it, taken from the
 * host in separate contexts. Stranding shows as more shapes after than before. `removed` (delete CALLS) and `drew` (shapes INSIDE a
 * chart) are context in their own units and never subtracted from anything: a grouped chart is one top-level shape however many it
 * contains, so a difference between those units and a top-level count means nothing.
 *
 * `withParts` stays beside it: growth on a chart that HAD its parts list is an ordinary change of size, and growth on one that did
 * not is the stranding.
 */
function reportOrphanedShapes(
  before: Map<string, number>,
  after: Map<string, number>,
  churn: Map<string, { removed: number; drew: number; charts: number; withParts: number; atRisk: number }>,
  /** Slides whose two reads disagreed — kept, but not to be weighed as settled. */
  unsettled: Set<string> = new Set(),
): void {
  for (const [slideId, c] of churn) {
    const b = before.get(slideId);
    const a = after.get(slideId);
    // Both ends or no reading. A missing count is not a zero, and treating it as one would invent orphans on a slide nobody could
    // count.
    if (typeof b !== "number" || typeof a !== "number") continue;
    trace("update", "shapes left on the slide after an in-place update", {
      slideId,
      before: b,
      after: a,
      // Top-level shapes the slide gained across the update, host-measured at both ends. Zero means the update replaced what it removed.
      growth: a - b,
      // Whether two host reads agreed. A single read can show phantom growth (the host lagging an addGroup it had already
      // committed), so this is a measurement, not a literal.
      settled: !unsettled.has(slideId),
      charts: c.charts,
      // The discriminator. Growth on charts that HAD a parts list is an ordinary
      // change of size; growth on charts without one is the stranding.
      withParts: c.withParts,
      // Ungrouped and unlisted: the only charts that can strand anything. Zero growth over zero at-risk charts is not an all-clear.
      atRisk: c.atRisk,
      // Context in their own units, never subtracted from anything above: `removed` counts delete CALLS (one for a group), `drew` the
      // shapes a chart contains.
      removedCalls: c.removed,
      drewInner: c.drew,
    });
  }
}

/** Whether a target still carries an answer a previous call left on it, which is never a question. */
const hasAnAnswer = (t: EditTarget): boolean => !!t.size || hasUpdateAnswer(t);

/** The target without the answer a previous update left on it. See `updateChartsInSlides`. */
function withoutSize(target: EditTarget): EditTarget {
  const { size: _size, ...rest } = withoutUpdateAnswer(target);
  return rest;
}

/**
 * Replace any number of existing SSF charts in place, in ONE request context. Every Office.js sync is a round-trip, so what must not
 * scale with the chart count is the number of syncs, not shapes (which ride along in a batch for free): it is a fixed number,
 * whatever N is.
 *
 * The phases are ordered, and the order is load-bearing: every old shape resolves before any is deleted, and every new shape COMMITS
 * before anything is grouped, so a host without grouping cannot roll back the charts themselves. Batching happens across charts
 * WITHIN a phase, never across phases. The delete is the one thing NOT batched across charts, deliberately (see the loop below).
 *
 * `onFailed` is called for each chart whose redraw did not finish; charts are independent, so one that stalls does not take the rest
 * with it. The call throws only when EVERY chart failed, which keeps the single-chart wrapper's contract (`updateChartResilient`
 * needs that throw to reach its slide-swap and picture fallbacks).
 *
 * Answers `UpdatedTargets`: the targets of the charts it resolved, and, in `perItem`, one answer for every chart asked.
 */
export async function updateChartsInSlides(
  asked: { scene: Scene; target: EditTarget; opts?: InsertOptions }[],
  onFailed?: (item: { scene: Scene; target: EditTarget; opts?: InsertOptions }, err: unknown) => void,
): Promise<UpdatedTargets> {
  // `EditTarget.size` is an ANSWER, never a question: a caller hands back the target its last update returned, so a size on it would
  // be echoed by every path that returns the target it was given, and the pane would adopt a size it had since changed.
  // BEFORE ANY HOST CALL: a scene no slide can hold is refused with the chart that is there untouched. See `scene-limit.ts`.
  for (const it of asked) assertDrawable(it.scene);
  const items = asked.map((it) => (hasAnAnswer(it.target) ? { ...it, target: withoutSize(it.target) } : it));
  if (!items.length) return withPerItemAnswer([], new Map(), 0);
  // A refusal in an earlier batch says nothing about this one (see `forgetGroupReadRefusal`).
  forgetGroupReadRefusal();
  /**
   * Charts that reached the slide and came back with NO tagged target. Their `shapeId` is the caller's old one, naming a shape this
   * call deleted, so the settle must not be handed it: it would resolve a dead id and give up without trying the collection.
   * Tracked by index, the only thing left that identifies them.
   */
  const untargeted = new Set<number>();
  const unconfirmed = new Set<number>();
  /** Where each redrawn chart was drawn, by index in `alive`: all the settle has to tell it from a bystander by name. */
  const drawn = new Map<number, ChartBox>();
  /**
   * The orphan instrument's before-reading, and what each slide churned. Only under verbose tracing, since it costs one extra
   * context that no ordinary edit should pay (see `reportOrphanedShapes`).
   */
  const watching = tracing();
  const countsBefore = await countsWhenTracing(watching, items);
  const churn = new Map<string, SlideChurn>();
  /** Each returned target's own `tagData`, in the SAME index space as `updated` (`items` is not that space: see where this is filled, in the map below). */
  const planned: (string | undefined)[] = [];
  /** Which chart ASKED about each returned target answers for, only for charts this call touched: the key is an index in `updated` (as `planned`), the value an index in `items`. See `withPerItemAnswer`. */
  const touchedAs = new Map<number, number>();
  /** The charts (by place in what was asked) the host could not be asked about: see `UpdatedTargets.unconfirmed`. */
  const [unproven, noConfig] = [new Set<number>(), new Set<number>()];
  const lateWatch = new Map<number, { slideId: string; ids: string[] }>();
  const updated = await ppRun(async (context) => {
    for (const s of [unproven, noConfig, lateWatch]) s.clear();
    const alive = await resolveChartsToUpdate(context, items, unproven, noConfig);
    if (!alive.length) return [];

    // 2-3. Per chart: drop its old shapes, then redraw it, before moving to the next chart. Deleting every chart's old shapes up
    // front was one sync cheaper and much worse: those deletes COMMIT, the redraws then run one at a time, and a single stalled
    // redraw rejected the whole run, leaving every later chart blank (old shapes gone, new ones never queued). Same Scale includes
    // the chart on the visible slide, the one documented condition that reliably stalls a redraw. Deleting per chart costs one
    // extra sync each and bounds the damage to the chart that failed.
    //
    // Siblings go with it: deleting only the tagged shape of an ungrouped chart leaves the rest under the redraw. The redraw itself
    // is batched per chart, since a live canvas will not take a whole chart in one sync and a chart's shapes must all reach the same
    // slide.
    const rendered: Grouping[] = [];
    const zOrder = new ZOrderPlan();
    /** Index in `alive` → index in `rendered`. Absent means that chart failed. */
    const placed = new Map<number, number>();
    /**
     * Charts whose OLD shapes are committed gone. A stale target and an untouched one differ: a stop before a chart's delete costs
     * it nothing (its target still names its shapes), while a chart whose delete committed and whose redraw then failed has a target
     * pointing at nothing. Marking both lost would tell the user their chart had gone when the stop had protected it.
     */
    const wrecked = new Set<number>();
    const notRemoved = new Map<number, number>();
    const keptOld = new Map<number, number>();
    const unverified = new Set<number>();
    let firstFailure: unknown;
    /**
     * Charts that LANDED WITHOUT BEING REDRAWN, which `rendered` cannot count. `tryInPlaceUpdate` writes only the changed shapes,
     * syncs, rewrites the tags and `continue`s, never touching `rendered`: those shapes already exist and must not be handed to
     * `groupAndTagAll`, and `placed` is keyed on `rendered.length`. The "did anything land?" test below must count them, or a batch
     * where every REDRAWN chart failed while one landed in place would throw and report total failure over committed work, and jump
     * past the wreckage sweep (`onFailed` collected the stalled chart's stray ids, but `deleteShapesById` runs after the awaited
     * call). Indices in `alive` rather than a count, because the per-chart answer must know WHICH landed: an edit that moved nothing
     * is handed back as the target it went in with, as is a chart a Stop came before. See `withPerItemAnswer`.
     */
    const landedInPlace = new Set<number>();
    /**
     * The targets in-place landings hand back that are NOT the caller's own, by index in `alive` (as `placed`). An edit that moved
     * the chart's corner returns its target with the corner it left (`cornerAfterEdit`); one that moved nothing is absent and falls
     * through at the return.
     */
    const movedInPlace = new Map<number, EditTarget>();
    /** The size each chart was redrawn at when it is the person's resize (`keepResizedSize`), by index in `alive`. */
    const keptSize = new Map<number, { width: number; height: number }>();
    const redraws = new Map<number, RedrawChart>();
    const ledger: RedrawLedger = {
      rendered,
      placed,
      wrecked,
      watching,
      churn,
      zOrder,
      notRemoved,
      keptOld,
      unverified,
      pictureLeft: new Map(),
      pictureRefused: new Set(),
      lateWatch,
      failed: [],
      drawnFirst: new Map(),
      halves: new Map(),
    };
    const route = { ledger, onFailed, drawn, redraws, keptSize, movedInPlace, landedInPlace };
    for (const [i, entry] of alive.entries()) {
      // Stop BEFORE this chart's delete, and break rather than throw: every chart past here is still whole, so this is the cheapest,
      // safest stop. Charts already redrawn keep their new targets; the rest keep their old ones.
      if (isStopRequested()) break;
      const { at } = entry;
      const { it } = entry;
      const frame = frameOriginAt(it.target, at);
      const opts = redrawOptions(it, frame);
      // The slide proxy is re-acquired per batch inside `redrawChart`: a held by-id slide handle on a slide added this session is
      // refused on PowerPoint web (`GeneralException` at `SlideCollection.getItem`), thrown out of the whole update.
      // Write only what changed, when that is provably the same thing as redrawing. Before the delete, so a refusal costs nothing
      // (nothing has been removed yet). See `tryInPlaceUpdate`.
      const seen: SeenOnTheSlide = {};
      const landed = entry.partsApart ? false : await tryInPlaceUpdate(context, entry, opts, seen);
      // THE CHART MAY BE HALF WRITTEN: an in-place write that started and did not finish is read back before anything else is done to
      // it, and finished or restored where the host answers. Whole at the new scene, it is a success and needs no redraw.
      const half = !landed && seen.writing ? await settleStoppedWrite(seen.writing, entry) : undefined;
      const done = landed || (half?.settled.verdict === "new" ? half.settled.landed : undefined);
      if (done) {
        // Counted, NOT pushed into `rendered` (see `landedInPlace`): pushing would hand `groupAndTagAll` a chart whose shapes it never
        // drew and shift every later chart's `placed` index.
        if (done !== it.target) movedInPlace.set(i, done);
        landedInPlace.add(i);
        continue;
      }
      if (half) ledger.halves.set(i, half);
      const failure = await redrawChart(context, { entry, i, frame, opts, seen, half }, route);
      if (firstFailure === undefined) firstFailure = failure;
    }
    // Nothing landed AT ALL: the single-chart case, whose caller recovers by catching (swallowing it would strand
    // `updateChartResilient` on layer 1). `landedInPlace` stops a partly successful batch taking this exit.
    if (!rendered.length && !landedInPlace.size && firstFailure !== undefined) throw firstFailure;

    const tagged = await groupThenRemoveOld(context, ledger, redraws, route);
    // Every chart that was drawn failed its proof and none landed in place: a single chart's failure is the update's.
    if (ledger.failed.length && !ledger.drawnFirst.size && !landedInPlace.size) throw firstFailure ?? ledger.failed[0];

    await zOrder.finish(context, placed, tagged);

    const result = updatedTargetsFor(alive, tagged, {
      placed,
      wrecked,
      landedInPlace,
      movedInPlace,
      keptSize,
      planned,
      touchedAs,
      untargeted,
      unconfirmed,
      notRemoved,
      keptOld,
      unverified,
      pictureLeft: ledger.pictureLeft,
      pictureRefused: ledger.pictureRefused,
    });
    // LAST, in the run's own context (no context is added to an update), and best effort: nothing it does can change what the update returns.
    await tidyBindings(context, bindingChores(alive, landedInPlace, placed));
    return result;
  });
  // OUTSIDE THE RUN, so the count is settled: one taken inside would be the context's own stale view.
  if (watching && churn.size) {
    const after = await slideShapeCounts([...churn.keys()], true);
    reportOrphanedShapes(countsBefore, after.counts, churn, after.unsettled);
  }

  // Outside the run, for the reason the insert path is: the context that could
  // not write the tag cannot write it now either.
  const untagged = chartsToSettle(updated, planned, untargeted, drawn);
  // The per-chart answer is attached to what the settle leaves, not to what the run returned: a settle that lands changes the target
  // it answers with. `recordNamed` is called at this ONE return site, not at each of the tag-write sites (instrumenting them one at
  // a time missed the in-place and settle routes); the bar is the caller's: `lost` unset means the config tag is on that shape (see
  // `namedShape`).
  const answer = (ts: EditTarget[]) => withPerItemAnswer(recordNamed(ts), touchedAs, items.length, unproven, noConfig);
  return answer(await finishedTargets(updated, untagged, { untargeted, unconfirmed }, lateWatch));
}

/** The orphan instrument's before-reading: each item's slide's shape count, only while tracing. */
async function countsWhenTracing(watching: boolean, items: { target: EditTarget }[]): Promise<Map<string, number>> {
  if (!watching) return new Map<string, number>();
  return (await slideShapeCounts(items.map((i) => i.target.slideId))).counts;
}
