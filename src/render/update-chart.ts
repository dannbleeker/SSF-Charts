/**
 * Updating charts that are already on the deck: in place where it can, a redraw where it must.
 *
 * This is the entry. The steps live beside it: `update-resolve.ts` finds the charts and their old parts,
 * `update-redraw.ts` draws the new chart and removes the old one, `shape-sweep.ts` deletes shapes by id and watches for
 * late copies, and `update-answer.ts` says what the update hands back. It was one file until 2026-12-24.
 *
 * What a redraw leaves is said: shapes the host ignored the delete of (`oldNotRemoved`), the old chart's shapes that the
 * list named and the update could not prove its own or find (`leftKept`, `parts-list-kept.ts`), and the new chart's
 * shapes its group did not take (`looseShapes`). Nothing is deleted to make any of them come out. A redraw that FAILS after
 * its delete carries the same count on its wreckage (`UpdateWreckage.leftBehind`), for the pane to say beside "removed",
 * and the shapes of the delete the host ignored (`UpdateWreckage.oldNotRemoved`), so "removed" is not said over them.
 */
import { type Scene } from "../core/scene";
import { trace, traceAbout, tracing } from "../core/trace";
import { hasUpdateAnswer, withoutUpdateAnswer } from "./render-types";
import type { EditTarget, InsertOptions, UpdateAnswer, UpdatedTargets } from "./render-types";
import { drawKey, hostFrictionCounts, slidesWithALostChart } from "./run-state";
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
 * The same label the draw path gets — see `drawKey`.
 *
 * An update that cannot map its nodes to shapes REDRAWS, and those redraws issue
 * batches carrying `onSlide` readings exactly like a fresh draw. Round 228 left
 * six of them unattributed: `explode a degraded picture` and `edit the chart the
 * user selected` both reach this path without naming a chart, so their slide
 * readings could not be joined to anything.
 *
 * Here rather than in `updateChartsInSlides`, which shares one set of syncs
 * across every chart in its batch and has no per-item seam to wrap without
 * restructuring the batching. Every scenario reaches the update path through
 * THIS wrapper — the multi-chart form has no caller outside the file — so a
 * label here covers what the rounds actually exercise. The rescale's own
 * `traceAbout({ chart: "i/n" })` still wins, because `drawKey` only mints when
 * nothing has been named.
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
  // SAY SO WHEN NOTHING COMES BACK. `explode a degraded picture` fails by
  // reaching exactly this null — and until 2026-08-16 the round said nothing at
  // all between the deck scan and the verdict, so five failures across eight
  // rounds produced no evidence about which of them was which.
  //
  // The scenario's own note can only report what it OBSERVED: the chart is
  // still on the slide, and the update would not work. Whether the batch
  // resolved the shape, whether the picture fill was the step that failed, and
  // whether an id was refused on the way are all invisible from there.
  //
  // Upstream has no matching report. office-js#3698 is the nearest — image
  // insertion refused while another shape is selected, still in backlog — but
  // that is `setSelectedDataAsync`, not `ShapeFill.setImage`, and nothing here
  // shows a selection. #225 (large base64 fails mid-insert) and #5022 (sync
  // hangs after an image) are adjacent and neither matches either. So this is
  // ours to characterise, and it cannot be characterised without a line.
  if (!next)
    trace("update", "the update produced no target for this chart", {
      slideId: target.slideId,
      shapeId: target.shapeId,
      // The picture path is the one that fails intermittently, so whether this
      // update was carrying one is the first thing a reader needs.
      asPicture: !!opts.pictureBase64,
      parts: target.partIds?.length ?? 0,
      // Refusals are cumulative for the session; a reader differences them
      // against the scenario's own start, exactly as `updateLossNote` does.
      idRefusals: hostFrictionCounts().idRefusals,
    });
  return next ?? null;
}

/**
 * DOES AN UPDATE LEAVE THE REST OF AN UNGROUPED CHART BEHIND?
 *
 * The open question this exists to settle. PowerPoint on the web ungroups every
 * chart it cannot group, so an ungrouped chart's identity is its
 * CHART_PARTS_TAG — the list naming its other shapes. That list is built by
 * `reading back an ungrouped chart's shape ids`, which is the ONE `GetItem(id)`
 * refusal site still firing: 56 of 57 archived rounds carry it, round 081
 * included.
 *
 * THE EXPOSURE IS NARROWER THAN THE HEADLINE SUGGESTS, and this comment said
 * otherwise for a day. Every round reports 9 to 12 charts with "no parts list",
 * which reads like 9 to 12 charts that lost one — but the tag is only ever
 * written for UNGROUPED charts, because a grouped chart's shapes live inside the
 * group and are deleted with it. Most of that count is grouped charts correctly
 * having nothing to list. The rounds agree: `not grouping` runs 0 to 4 per round
 * while "no parts list" sits at 9 to 12, moving independently of it.
 *
 * So the population at risk is the UNGROUPED charts whose id read-back was
 * refused, which some rounds do not contain at all — round 082 grouped 20 of 20
 * and could not have answered this question either way.
 *
 * The consequence is written down beside that read — "the chart grows by a
 * whole chart on every edit", because the update deletes the one shape it can
 * name and redraws all of them. NOBODY HAS EVER SEEN IT HAPPEN. The scenario
 * that would notice passes 57 of 57, and no round records whether one of those
 * 9-to-12 charts was ever the one an update touched.
 *
 * ONE READING, AND IT IS `growth`. The slide's own top-level shape count before
 * the update against the same count after it, both taken from the host in their
 * own contexts. If an update strands the rest of a chart, the slide ends with
 * more shapes on it than it started with. If it does not, the count comes back.
 *
 * THE SECOND DRAFT REPORTED `drew - removed` AND CALLED IT THE STRANDING, and
 * round 082 refuted it in its own first line: every entry read `before: 3,
 * after: 3` — nothing left behind at all — beside a `shortfall` of 23. Three
 * different units were being subtracted from each other. `drew` counts the
 * shapes INSIDE a chart, `removed` counts delete CALLS, and `before`/`after`
 * count TOP-LEVEL shapes on the slide. A grouped chart is one top-level shape
 * however many it contains, so deleting it is one call and redrawing it is one
 * shape — and 24 minus 1 is 23 of nothing.
 *
 * The tell was there without the host: `shortfall` and `unexplained` summed to
 * zero on every line, so the pair carried one bit between them. That is the same
 * flaw as the FIRST draft, which reported an identity and read zero on the sick
 * case and the healthy one alike. Two drafts, two arrangements of numbers that
 * could only come out one way.
 *
 * `removed` and `drew` are still recorded, as context and in their own names,
 * because knowing an update deleted one thing and drew twenty-four is worth
 * having when reading a growth of zero. They are not subtracted from anything.
 *
 * `withParts` stays beside it: growth on a chart that HAD its parts list is an
 * ordinary change of size, and growth on one that did not is the stranding this
 * exists to catch.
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
    // Both ends or no reading. A missing count is not a zero, and treating it as
    // one would invent orphans on a slide nobody could count.
    if (typeof b !== "number" || typeof a !== "number") continue;
    trace("update", "shapes left on the slide after an in-place update", {
      slideId,
      before: b,
      after: a,
      // THE READING. Top-level shapes the slide gained across the update, host-
      // measured at both ends. Zero means the update replaced what it removed.
      growth: a - b,
      // THE MARK OF A READING TWO HOST READS AGREED ON. Round 084 produced
      // growth lines from a single read and every non-zero one was a phantom —
      // the host lagging an addGroup it had already committed. Entries without
      // this field come from that build and cannot be told apart from real
      // growth by their values alone, so the pool quarantines them.
      //
      // A MEASUREMENT, NOT A LITERAL. This was hardcoded `true`, which was
      // tautologically correct only because a disagreeing slide never reached
      // here — it was dropped upstream. Now that the second read is kept, the
      // flag has to say which it is, or it would assert agreement about the one
      // fifth of readings that had none. Third time this session a field turned
      // out to be stating a conclusion rather than reporting one.
      settled: !unsettled.has(slideId),
      charts: c.charts,
      // The discriminator. Growth on charts that HAD a parts list is an ordinary
      // change of size; growth on charts without one is the stranding.
      withParts: c.withParts,
      // UNGROUPED AND UNLISTED — the only charts that can strand anything. A
      // reading of zero growth over zero at-risk charts is not an all-clear.
      atRisk: c.atRisk,
      // CONTEXT, IN THEIR OWN UNITS, and never subtracted from anything above.
      // `removed` counts delete CALLS — one for a group however many shapes it
      // holds — and `drew` counts the shapes a chart contains. Neither is
      // comparable with a top-level slide count, and treating them as though
      // they were is what the second draft of this got wrong.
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
 * Replace any number of existing SSF charts in place, in ONE request context.
 *
 * Every Office.js sync is a round-trip to PowerPoint, so the thing that must not
 * scale with the chart count is the number of syncs — not the number of shapes,
 * which ride along in a batch for free. Re-rendering charts one at a time (a
 * loop around the single-chart update) cost 4 syncs and a whole PowerPoint.run
 * context EACH: Same Scale across a 20-chart deck was 80 round-trips. This is
 * a fixed number, whatever N is: four, and two in a context of their own that read each new chart on its slide
 * before the old ones go (`new-chart-proof.ts`).
 *
 * The phases are ordered, and that order is load-bearing: every old shape
 * resolves before any is deleted, and every new shape COMMITS before anything is
 * grouped — so a host without grouping cannot roll back the charts themselves.
 * Batching happens across charts WITHIN a phase, never across phases.
 *
 * The one thing NOT batched across charts is the delete, and that is deliberate
 * — see the loop below.
 *
 * `onFailed` is called for each chart whose redraw did not finish. Charts are
 * independent here: one that stalls no longer takes the rest of the batch with
 * it. The call throws only when EVERY chart failed, which is what keeps the
 * single-chart wrapper's contract — `updateChartResilient` needs that throw to
 * reach its slide-swap and picture fallbacks.
 *
 * Answers `UpdatedTargets`: the targets of the charts it resolved, and, in `perItem`, one answer for every chart asked.
 */
export async function updateChartsInSlides(
  asked: { scene: Scene; target: EditTarget; opts?: InsertOptions }[],
  onFailed?: (item: { scene: Scene; target: EditTarget; opts?: InsertOptions }, err: unknown) => void,
): Promise<UpdatedTargets> {
  // `EditTarget.size` is an ANSWER and never a question. A caller hands back the
  // target its last update returned, so one that carries a size would be echoed
  // by every path that returns the target it was given (an in-place edit, a
  // chart the host never resolved), and the pane would take over, after an edit
  // that resized nothing, a size it had since changed.
  // BEFORE ANY HOST CALL: a scene no slide can hold is refused with the chart that is there untouched. See `scene-limit.ts`.
  for (const it of asked) assertDrawable(it.scene);
  const items = asked.map((it) => (hasAnAnswer(it.target) ? { ...it, target: withoutSize(it.target) } : it));
  if (!items.length) return withPerItemAnswer([], new Map(), 0);
  for (const it of items) slidesWithALostChart.delete(it.target.slideId);
  // A REFUSAL IN AN EARLIER BATCH SAYS NOTHING ABOUT THIS ONE — see
  // `forgetGroupReadRefusal`. Latched for the session, one refusal turned every
  // later update in the round into a redraw: 46 of them across the last 25
  // rounds, against 0 before the latch fired.
  forgetGroupReadRefusal();
  /**
   * Charts that reached the slide and came back with NO tagged target.
   *
   * Their `shapeId` is the caller's old one, naming a shape this call deleted,
   * so the settle must not be handed it — `settleAndTagChart` would resolve a
   * dead id and give up without ever trying the collection it could still have
   * searched. Tracked by index because that is the only thing left that
   * identifies them.
   */
  const untargeted = new Set<number>();
  const unconfirmed = new Set<number>();
  /** Where each redrawn chart was drawn, by index in `alive`: all the settle has to tell it from a bystander by name. */
  const drawn = new Map<number, ChartBox>();
  /**
   * The orphan instrument's before-reading, and what each slide churned.
   *
   * Only under verbose tracing, which every round turns on and no ordinary user
   * ever does — it costs one extra context, and an instrument that taxed every
   * edit in the product to answer a question about the host would not deserve
   * to ship. See `reportOrphanedShapes`.
   */
  const watching = tracing();
  const countsBefore = await countsWhenTracing(watching, items);
  const churn = new Map<string, SlideChurn>();
  /**
   * Each returned target's own `tagData`, in the SAME index space as `updated`.
   *
   * `items` is not that space. See where this is filled, inside the map below.
   */
  const planned: (string | undefined)[] = [];
  /**
   * Which chart ASKED about each returned target answers for, and only for the
   * charts this call touched — the key is an index in `updated`, the same space
   * as `planned`, and the value an index in `items`. See `withPerItemAnswer`.
   */
  const touchedAs = new Map<number, number>();
  /** The charts (by place in what was asked) the host could not be asked about: see `UpdatedTargets.unconfirmed`. */
  const [unproven, noConfig] = [new Set<number>(), new Set<number>()];
  const lateWatch = new Map<number, { slideId: string; ids: string[] }>();
  const updated = await ppRun(async (context) => {
    for (const s of [unproven, noConfig, lateWatch]) s.clear();
    const alive = await resolveChartsToUpdate(context, items, unproven, noConfig);
    if (!alive.length) return [];

    // 2-3. Per chart: drop its old shapes, then redraw it. Both, before moving
    //    to the next chart.
    //
    //    Deleting every chart's old shapes up front was one sync cheaper and a
    //    great deal worse. Those deletes COMMIT; the redraws then run one at a
    //    time, and a single stalled redraw rejected the whole PowerPoint.run —
    //    leaving every chart after it in the batch blank, its old shapes gone
    //    and its new ones never queued. Same Scale runs across the whole deck
    //    and necessarily includes the chart on the visible slide, which is the
    //    one documented condition that reliably stalls a redraw. So the cheap
    //    ordering turned one slow chart into a deck-wide wipe.
    //
    //    Deleting per chart costs one extra sync each (against the many
    //    `renderShapesChunked` already spends) and bounds the damage to the
    //    chart that actually failed: the ones after it are still untouched.
    //
    //    Siblings go with it: deleting only the tagged shape of an ungrouped
    //    chart leaves the rest of it on the slide, under the redraw.
    //
    //    The redraw itself is batched. One of these charts is on the slide the
    //    user is looking at, and a live canvas will not take a whole chart in
    //    one sync — so the batching is not an optimisation here, it is the only
    //    way the shapes arrive at all. Per chart, because a chart's shapes must
    //    all reach the same slide.
    const rendered: Grouping[] = [];
    const zOrder = new ZOrderPlan();
    /** Index in `alive` → index in `rendered`. Absent means that chart failed. */
    const placed = new Map<number, number>();
    /**
     * Charts whose OLD shapes are committed gone.
     *
     * The difference between "this target is stale" and "this target is
     * untouched", and the two are not interchangeable. A stop taken before a
     * chart's delete costs it nothing — its shapes are still on the slide and
     * its target still names them — while a chart whose delete committed and
     * whose redraw then failed has a target pointing at nothing. Marking both
     * as lost would tell the user their chart had gone when the stop had in
     * fact protected it, which is the opposite of the truth.
     */
    const wrecked = new Set<number>();
    const notRemoved = new Map<number, number>();
    const keptOld = new Map<number, number>();
    const unverified = new Set<number>();
    const pictureLeft = new Map<number, number | "unknown">();
    let firstFailure: unknown;
    /**
     * CHARTS THAT LANDED WITHOUT BEING REDRAWN, which `rendered` cannot count.
     *
     * Two success routes run through this loop. `tryInPlaceUpdate` writes only
     * the changed shapes, syncs them, rewrites the tags and `continue`s — it
     * deliberately never touches `rendered`, because those shapes already exist
     * and must not be handed to `groupAndTagAll`, and because `placed` is keyed
     * on `rendered.length`. The redraw route deletes, draws and pushes.
     *
     * The "did anything land?" test below counted only the second, so a batch
     * where every REDRAWN chart failed while at least one landed in place had
     * `rendered.length === 0` and threw — reporting total failure over work
     * that had already committed. That is the ordinary shape of a Same Scale
     * run: the archive measures 14.5% redrawn, so in-place is the majority and
     * the redrawn minority stalling is exactly what its error handling is for.
     *
     * Two costs, the second worse than the wrong message. `doSameScale` has no
     * try/catch, so the throw reaches `guard()` and the pane says "Failed: …"
     * while N-1 charts carry the new scale. And it jumps PAST the wreckage
     * sweep: `onFailed` has already collected the stalled chart's stray ids,
     * but `deleteShapesById` runs after the awaited call, so the half-drawn
     * chart is left on the slide. That is the regression the test "tells the
     * caller what EVERY stalled chart destroyed" exists to prevent, arriving
     * through a different door.
     *
     * Their indices in `alive` rather than a count, because the per-chart answer
     * has to know WHICH landed: an edit that moved nothing is handed back as the
     * target it went in with, which is also what a chart a Stop came before is
     * handed back as. See `withPerItemAnswer`.
     */
    const landedInPlace = new Set<number>();
    /**
     * The targets in-place landings hand back that are NOT the caller's own, by
     * index in `alive` — the same index `placed` uses. An edit that moved the
     * chart's corner returns its target with the corner it left
     * (`cornerAfterEdit`); one that moved nothing is absent and takes the
     * fall-through at the return, as it always has.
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
      pictureLeft,
      lateWatch,
      failed: [],
      drawnFirst: new Map(),
      halves: new Map(),
    };
    const route = { ledger, onFailed, drawn, redraws, keptSize, movedInPlace, landedInPlace };
    for (const [i, entry] of alive.entries()) {
      // Stop BEFORE this chart's delete, and break rather than throw. Every
      // chart past here is still whole — untouched old shapes, nothing queued —
      // so the cheapest, safest stop in the whole add-in is the one taken at
      // this line. The charts already redrawn keep their new targets; the rest
      // keep their old ones, which is exactly what the return below does for a
      // chart that was never reached.
      if (isStopRequested()) break;
      const { at } = entry;
      const { it } = entry;
      const frame = frameOriginAt(it.target, at);
      const opts = redrawOptions(it, frame);
      // Re-acquired per batch, always. The comment here used to say "an
      // existing slide's proxy is stable across syncs — hold it. Only a
      // freshly-added slide needs a per-batch fresh proxy", and every word of
      // that is true except the assumption underneath it: that this path only
      // ever edits slides the user has had for a while.
      //
      // It does not. The demo deck's slides are added minutes before someone
      // edits a chart on one, and the self-test's `same scale` scenario updates
      // charts on slides the battery itself has just inserted. On PowerPoint
      // web that is the one case a held by-id handle refuses — `GeneralException`
      // at `SlideCollection.getItem`, thrown out of the whole update rather than
      // degraded — and it is why editing a chart worked in every test and every
      // hand-check: those all used a slide that was already in the deck.
      //
      // A fresh by-id resolve costs nothing and works on both kinds of slide;
      // the host probe's `shape-add-fresh-slide-proxy` says yes and
      // `shape-add-held-slide-proxy` threw.
      // Write only what changed, when that is provably the same thing as
      // redrawing. Before the delete, so a refusal costs nothing: nothing has
      // been removed yet and the loop below does the whole job as it always
      // has. See `tryInPlaceUpdate` for every reason it says no.
      const seen: SeenOnTheSlide = {};
      const landed = entry.partsApart ? false : await tryInPlaceUpdate(context, entry, opts, seen);
      // THE CHART MAY BE HALF WRITTEN: an in-place write that started and did not finish is read back before anything else is done to
      // it, and finished or restored where the host answers. Whole at the new scene, it is a success and needs no redraw.
      const half = !landed && seen.writing ? await settleStoppedWrite(seen.writing, entry) : undefined;
      const done = landed || (half?.settled.verdict === "new" ? half.settled.landed : undefined);
      if (done) {
        // Counted, NOT pushed into `rendered`. See `landedInPlace`: pushing it
        // would hand `groupAndTagAll` a chart whose shapes it never drew, and
        // shift every later chart's `placed` index onto another chart's ids.
        if (done !== it.target) movedInPlace.set(i, done);
        landedInPlace.add(i);
        continue;
      }
      if (half) ledger.halves.set(i, half);
      const failure = await redrawChart(context, { entry, i, frame, opts, seen, half }, route);
      if (firstFailure === undefined) firstFailure = failure;
    }
    // Nothing landed AT ALL — no redraw finished and no chart updated in place.
    // That is the single-chart case, and its caller recovers by catching;
    // swallowing it would strand `updateChartResilient` on layer 1 with a chart
    // it just deleted. `landedInPlace` is what stops a partly-successful batch
    // taking this exit: with one item a chart cannot both land in place and
    // fail, so the single-chart contract is untouched.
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
      pictureLeft,
    });
    // LAST, in the run's own context (no context is added to an update), and best effort: nothing it does can change what the update returns.
    await tidyBindings(context, bindingChores(alive, landedInPlace, placed));
    return result;
  });
  // OUTSIDE THE RUN, so the count is settled: one taken inside would be the
  // context's own stale view of a slide it has just been adding to.
  if (watching && churn.size) {
    const after = await slideShapeCounts([...churn.keys()], true);
    reportOrphanedShapes(countsBefore, after.counts, churn, after.unsettled);
  }

  // Outside the run, for the reason the insert path is: the context that could
  // not write the tag cannot write it now either.
  const untagged = chartsToSettle(updated, planned, untargeted, drawn);
  /**
   * Every chart this batch can still call re-editable — see `namedShape`.
   *
   * ONE site, at the return, rather than at each tag write. There are five write
   * sites in this file and instrumenting them one at a time missed two: the
   * in-place route and the settle route, which between them are most of what a
   * round actually does. The bar here is the one the CALLER uses — `lost` unset
   * means the config tag is on that shape — so a route added later is covered
   * without anyone remembering to come back.
   */
  // The per-chart answer is attached to what the settle leaves, not to what the
  // run returned: a settle that lands changes the target it answers with.
  const answer = (ts: EditTarget[]) => withPerItemAnswer(recordNamed(ts), touchedAs, items.length, unproven, noConfig);
  return answer(await finishedTargets(updated, untagged, { untargeted, unconfirmed }, lateWatch));
}

/** The orphan instrument's before-reading: each item's slide's shape count, only while tracing. */
async function countsWhenTracing(watching: boolean, items: { target: EditTarget }[]): Promise<Map<string, number>> {
  if (!watching) return new Map<string, number>();
  return (await slideShapeCounts(items.map((i) => i.target.slideId))).counts;
}
