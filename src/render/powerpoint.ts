/**
 * Office.js renderer: draws a scene as native, individually editable
 * PowerPoint shapes on the current slide, then groups them.
 *
 * This is the same output strategy as think-cell/UpSlide-style tools —
 * charts stay fully editable in PowerPoint (every bar and label is a shape),
 * rather than being pasted as pictures or opaque OLE charts.
 *
 * Requires PowerPointApi 1.4+ (ShapeCollection.addGeometricShape / addLine /
 * addTextBox) — marker symbols are preset geometry, so they need only 1.4 too.
 * Grouping (1.8+) and shape rotation (1.10+) degrade gracefully on older hosts.
 */
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace, traceAbout, tracing } from "../core/trace";
import {
  checkShapesAgainstScene,
  liveScaleOfScene,
  planSceneUpdate,
  sceneFingerprint,
  worthUpdating,
} from "../core/scene-diff";
import {
  hostAnswered,
  isConfirmedMember,
  isLive,
  loadedItems,
  loadedValue,
  queueNullCheck,
  tagValue,
  untrack,
} from "./office-proxy-read";
import { errorText } from "./office-error-text";
import {
  type ExpectedItem,
  keptTwins,
  NOT_COMPLETE_NAME,
  planReconcile,
  type ReconcileOptions,
  type ReconcilePlan,
  refusedClaims,
  type SlideSnapshot,
} from "../core/reconcile";
import { buildChart, clampDim } from "../core/chart";
import type { ChartConfig } from "../core/types";
import { DECK_STYLE_NS, type DeckStyle, isEmptyStyle, styleFromXml, styleToXml } from "../core/deck-style";
import type { EditTarget, InsertOptions, InsertPhase, SlideThunk, UpdatedTargets } from "./render-types";
import {
  drawKey,
  forgetShapesDrawnOn,
  hostFrictionCounts,
  replacedShapeCount,
  slidesWithALostChart,
  wreck,
} from "./run-state";
import { forgetGroupReadRefusal, ppRun, step, syncsOf } from "./host-run";
import {
  addSlides,
  askWhatTheDeckStillHolds,
  blankLayoutTarget,
  countSlideShapesOnce,
  deleteSlideById,
  getTargetSlide,
  lastAddsLost,
  resetAddsLost,
  slideCount,
  slideIds,
  slideShapeCounts,
} from "./deck-slides";
import { needsPreGroupRefresh, renderShapesChunked, SHAPES_PER_SYNC_OFFSCREEN } from "./render-shapes";
import { groupAndTagAll, type Grouping } from "./group-tag";
import { forgetNamedShape, namedShape, rememberNamedShape } from "./named-shape";
import { rescueGroupAndTag, retagSlideChart, settleUntaggedCharts } from "./settle";
import {
  boundedRun,
  boundedSync,
  deadlinesFired,
  enterActiveRun,
  lastLateSync,
  lastLateSyncOwner,
  lastLateSyncSeq,
  waitForLateSync,
} from "./host-deadline";
import {
  CHART_ORIGIN_TAG,
  CHART_PARTS_TAG,
  CHART_SCENE_TAG,
  CHART_TAG,
  DEMO_SLOT_TAG,
  GROUP_NAME,
  isPlaceholderShape,
  partIdsOf,
} from "./chart-tags";
import { groupMembersInOrder, queueGroupMembers, queuePartReads } from "./group-members";
import { cornerAfterEdit, type Frame, frameOrigin, frameOriginAt, withTrueAnchor } from "./frame-origin";
import { isStopRequested } from "./run-stop";
import { groupScaleIfMembersSilent, hostEvidence, type SeenOnTheSlide } from "./shape-evidence";
import {
  canInsertPicture,
  canInsertSlidesFromBase64,
  requirementSets,
  slotTagsLookUnpublished,
  supports,
} from "./host-support";
import {
  COUNT_SETTLE_MS,
  deckStyleTimeoutMs,
  READBACK_PAGE,
  READBACK_TIMEOUT_MS,
  SELECTION_TIMEOUT_MS,
} from "./host-timing";
import { slideSize } from "./slide-size";
import { applyAltText, applyNodeInPlace } from "./shape-draw";
/**
 * RE-EXPORTED, so the move cost no call site anything.
 *
 * `errorText` and `stepOf` are imported from here by `app.ts` and
 * `selftest.ts`, and `trimDebugInfo` by `web-host.test.ts`. Rewriting those
 * imports would put behaviour-shaped churn in a commit whose whole claim is
 * that nothing changed. They can move later, one caller at a time, against a
 * green gate.
 */
export { errorText, stepOf, trimDebugInfo } from "./office-error-text";
export {
  syncsSoFar,
  resetSyncCount,
  _ppRunForTest,
  syncsOf,
  isGroupReadRefusal,
  _setGroupReadRefusedForTest,
  groupReadHasBeenRefused,
} from "./host-run";
export type { InsertOptions, EditTarget, UpdatedTargets, InsertPhase } from "./render-types";
export { CHART_TAG, CHART_PARTS_TAG, CHART_ORIGIN_TAG, CHART_SCENE_TAG, DEMO_SLOT_TAG } from "./chart-tags";
export {
  forgetNamedShape,
  namedShape,
  refreshNamedShapeFromDeck,
  _resetNamedShapeForTest,
  _rememberNamedShapeForTest,
} from "./named-shape";
export {
  deadlinesFired,
  _resetDeadlinesFiredForTest,
  lastLateSync,
  lastLateSyncSeq,
  lastLateSyncOwner,
  RASTERISE_OP,
  lastStall,
  _setLastStallForTest,
  stallShape,
  idleSinceLastAnswer,
  _resetStallContextForTest,
  onLateSync,
  waitForLateSync,
  isTimeout,
} from "./host-deadline";
export type { StallContext } from "./host-deadline";
export {
  replacedShapeCount,
  VISIBLE_SLIDE_KEY,
  slideKeyFor,
  shapesDrawnOn,
  hostFrictionCounts,
  wreckageOf,
} from "./run-state";
export type { UpdateWreckage } from "./run-state";
export {
  _setBatchTimeoutForTest,
  _setSelectionTimeoutForTest,
  _setSlideSizeTimeoutForTest,
  _setSlideExportTimeoutForTest,
  _setDocumentFileTimeoutForTest,
  _setCountSettleDelayForTest,
  READBACK_PAGE,
  _setReadbackTimeoutForTest,
  readbackTimeoutMs,
  deckStyleTimeoutMs,
  rasteriseTimeoutMs,
} from "./host-timing";
export {
  slideOccupancy,
  MAX_ADD_RETRY_ROUNDS,
  slideCount,
  settleCountReads,
  settledSlideCount,
  deckSlideIds,
  scratchSlideIdByPosition,
  addScratchSlide,
  deleteSlideById,
  deleteTrailingSlides,
} from "./deck-slides";
export { requestStop, resetStop, isStopRequested, isStopped } from "./run-stop";
export {
  deckIdForSelectedSlide,
  loadChartFromSelection,
  readInsertSelection,
  getSelectionBounds,
  listChartsInSelection,
  getSlideShapeBounds,
} from "./selection-read";
export type { InsertSelection } from "./selection-read";
export { scanIsComplete, scanGap, listChartsInDeck } from "./deck-scan";
export type { DeckScan, SlideInventory } from "./deck-scan";
export { mintBindingId } from "./tag-binding";
export { moveShapeBy, resizeShapeBy, readChartShapes } from "./chart-shapes";
export type { ChartReading } from "./chart-shapes";
export { mayTakeConfig } from "./settle";
export {
  requirementSets,
  marksThisHostWillDrop,
  canInsertPicture,
  canInsertSlidesFromBase64,
  canSelectShapes,
  canWatchSelection,
  isPowerPointHost,
} from "./host-support";
export { _setRasterGapForTest, rasterGap, slideImageBase64, slideShots } from "./slide-image";
export type { SlideShot } from "./slide-image";
export { _setReReadRetryDelayForTest, reReadWaitMs } from "./group-reread";
export {
  _setDeckInsertPerSlideForTest,
  chartOnItsOwnSlideAsFile,
  insertSlidesFromPptx,
  replaceSlideWithDeck,
} from "./pptx-insert";
export type { SwapOutcome } from "./pptx-insert";
export {
  showSlide,
  awaitSelectedChart,
  selectionLadder,
  selectShape,
  clearShapeSelection,
  dropShapeSelection,
  withSlideDeselected,
} from "./selection";
export type { SelectionWait, LadderRung } from "./selection";
export { _lateSlideExportForTest, _resetSlideSizeCache, slideSize } from "./slide-size";
export type { SlideSizeSource, SlideSize } from "./slide-size";
export { OFFSCREEN_BATCH, SHAPES_PER_SYNC, needsPreGroupRefresh } from "./render-shapes";
export { shapeGeometryByName, slideShapeList, slideShapeNames, slideHoldsOnlyChart } from "./slide-shapes";
export { chooseGroupMembers, positionalGuessNamesOurs } from "./group-members";
export type { GroupMembers } from "./group-members";
export { rawRead } from "./shape-evidence";
export type { SeenOnTheSlide, RawShape, HostEvidence } from "./shape-evidence";
export { applyNodeInPlace } from "./shape-draw";

export async function insertSceneIntoSlide(
  scene: Scene,
  opts: InsertOptions = {},
  onPhase?: (phase: InsertPhase, detail?: string) => void,
): Promise<EditTarget | null> {
  try {
    return await traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, opts, onPhase));
  } catch (err) {
    /**
     * THE OFFER FALLS BACK RATHER THAN FAILING, when the slide it was given
     * has stopped existing.
     *
     * `offerOwnSlide` ships: the pane offers "put it on a slide of its own"
     * for a big chart, adds a slide, and passes that id here. At 4:3 that
     * slide is added, listed, listed AGAIN by the index resolution — and is
     * gone by the next sync of the same context, before one shape is issued.
     * Round 371 measured it twice; `askWhatTheDeckStillHolds` is what asks.
     *
     * What a user got for accepting the offer was `GeneralException` and, on
     * roughly half of those runs, a dead PowerPoint tab — that scenario sits
     * at 500 deaths per 1000 runs, the worst number in the suite. What they
     * get now is the chart, on the slide they were already looking at.
     *
     * NOT A REPAIR OF THE HOST BUG, and it must not be read as one. The slide
     * still vanishes and nobody knows why; this only stops the product dying
     * of it. The mechanism is open in `docs/BACKLOG.md` — and notably NOT the
     * documented server-side lost edit, which appears in zero steps of round
     * 371.
     *
     * ONE RETRY, STRUCTURALLY. The retry carries no `slideId`, so `index`
     * stays -1, so nothing can set the flag again and there is no second pass
     * to guard against. The EditTarget it returns names the slide actually
     * drawn on, which is what lets the pane tell the truth about where the
     * chart went.
     */
    if (!opts.slideId || !(err as { ownSlideVanished?: boolean } | null)?.ownSlideVanished) throw err;
    trace("insert", "the slide added for this chart is gone — drawing on the visible slide instead", {
      slideId: opts.slideId,
      nodes: scene.nodes.length,
    });
    return traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, { ...opts, slideId: undefined }, onPhase));
  }
}

async function insertSceneIntoSlideInner(
  scene: Scene,
  opts: InsertOptions = {},
  onPhase?: (phase: InsertPhase, detail?: string) => void,
): Promise<EditTarget | null> {
  // Stamp what this draw produces, so the chart's next update can diff against
  // the scene actually on the slide rather than against whatever the stored
  // config renders to by then. A caller that set its own wins.
  opts = { sceneTag: sceneFingerprint(scene), ...opts };
  onPhase?.("context");
  // Filled inside the run, acted on after it — a chart whose config tag the
  // drawing context could not write is settled and tagged from a fresh one.
  // See `settleAndTagChart`: on PowerPoint web this is the difference between
  // an inserted chart and a re-editable one.
  const untagged: { key: string; slideId: string; tagData: string; shapeId?: string }[] = [];
  const inserted = await ppRun(async (context) => {
    // Held for the whole draw, and that is a KNOWN, UNFIXED risk when the
    // caller names a freshly-added slide.
    //
    // A per-batch thunk was tried here and reverted, because on this path it is
    // worse than what it fixes. `groupAndTagAll` re-reads the slide's shape
    // collection through this same thunk one sync before it groups, and a shape
    // proxy carries its parent's object path — so handing out a fresh handle
    // per batch makes every re-read member an orphan by grouping time. Measured
    // on a 40-shape chart inserted onto a freshly-added slide: the chart landed
    // ungrouped with no CHART_PARTS_TAG, and the next edit left the old chart's
    // 39 shapes orphaned under the new one — 41 shapes became 79. Nothing in
    // the suite asserts grouping or parts on this path, which is how 2016 tests
    // passed over it.
    //
    // WHAT THIS COMMENT SAID FOR THREE WEEKS WAS WRONG, and the correction is
    // the reason the slow-insert offer works at all.
    //
    // It said: `shape-add-fresh-getitem-slide` answers `threw` on this host, so
    // a freshly-added slide "does not work, by any route", and no caller passes
    // one. Both halves are now false. `addSlideForChart` passes exactly such an
    // id on every accepted slow-insert offer, and the probe answers `yes`.
    //
    // The archive says when it changed and why. Over 269 rounds the answer was
    // `threw` 227 times and `yes` 41. The boundary is 77f9ca4, OUR commit, which
    // stopped the probe holding the id `slides.add()` hands back and made it
    // re-read the slide's id positionally after the add settled. The two are
    // different id spaces, not near-misses: `4123571114#123571113` at add time,
    // `256#2587447327` a moment later for the same slide. The old answer was
    // never a fact about `getItem`; it was a fact about a stale id.
    //
    // **"EVERY `threw` IS ROUND 253 OR EARLIER" WAS FALSE THE DAY IT WAS
    // WRITTEN — corrected 2026-09-10.** Not stale, wrong: it entered at
    // `f769521` on 2026-08-29, and rounds **263 and 280** had already answered
    // `threw` by then, inside the same 269 files the sentence counts over. A
    // first draft of this correction said "was true when written and is false
    // now", which is decay-framing applied to an error and is the more
    // comfortable of the two readings. It is not the true one.
    //
    // Counted over all 429 round files: pre-254 is `threw` 225 / `yes` 4;
    // post-254 is `yes` 159, **`threw` 34**, silent 3, no-scratch 4. The latest
    // `threw` is **round 453, the newest file in the archive**. So the boundary
    // is a strong shift, not a wall, and this paragraph is the argument the
    // slow-insert offer rests on — which makes the difference load-bearing
    // rather than cosmetic. (The retained "227 + 41" above omits 1 `silent`.)
    //
    // WHAT SURVIVES THE CORRECTION, and it is the part that matters: the RULE
    // below is not damaged, because `addSlideForChart` does not take the route
    // the probe takes. The probe asks on a scratch slide it has just bought.
    //
    // BUT NOT FOR THE REASON THE PARAGRAPH BELOW GIVES, and a first draft of
    // this correction repeated that reason instead of checking it. It says
    // `addSlideForChart` "reads the id off a positional handle". It does not:
    // it DISCARDS the positional thunk and recovers the id by diffing
    // `slideIds()` across the add, in its own context — its docstring says so in
    // capitals, "DIFFED RATHER THAN RE-READ POSITIONALLY, because the position
    // is not knowable from here". The conclusion is if anything stronger that
    // way, since both sides of the diff are in the id space `getItem` accepts,
    // but the stated mechanism was not the code.
    //
    // The 34 are consistent with a slide that had not settled when it was asked.
    // **That is a reconstruction, not a measurement** — nobody has stratified
    // those 34 by settle state — so treat the rule as supported by
    // `addSlideForChart`'s deck diff and by the offer working in production, NOT
    // by the sentence above it.
    //
    // So the rule is: **a new slide's id is not durable until the slide
    // settles, and is durable afterwards.** `addSlideForChart` is built on that
    // and nothing else — it goes through `addSlides`, which does not return
    // until a FRESH context has confirmed the deck grew, then reads the id off
    // a positional handle. Any future caller that wants a fresh slide must do
    // the same; passing the add-time id is what fails, and it fails silently,
    // because `getItem` returns a proxy synchronously and the GeneralException
    // does not arrive until this draw's first sync.
    //
    // The hold below stays for the reason in the paragraph above it — the
    // per-batch thunk orphans grouping — not for this one.
    /**
     * A NAMED SLIDE IS TARGETED BY INDEX, AND THE ARCHIVE SAID SO FOR 342 ROUNDS.
     *
     * Two probes exist to answer exactly this, and `shape-add-positional-slide-proxy`
     * states the conclusion in its own comment: "If by-index works where by-id
     * does not, the id is what this host will not take, and every write path
     * that names a freshly-added slide by id needs an index instead."
     *
     * It does, and we were the write path. Paired over the 318 rounds where
     * both probes answered cleanly:
     *
     *     by-id THREW while by-index WORKED   198   (62%)
     *     both worked                         104
     *     both threw                           13
     *     by-index threw while by-id worked     3   (0.9%)
     *
     * A 66:1 ratio. And `shape-add-held-slide-proxy-again` — a proxy re-used
     * across syncs, which is precisely what the hold below does — THREW in 313
     * of 342. So the old path did both of the things this host refuses: named a
     * fresh slide by id, then held that one proxy for every batch of the draw.
     *
     * WHAT IT COST: `offerOwnSlide` ships. A user accepting "put it on a slide
     * of its own" got GeneralException at `SlideCollection.getItem` on the
     * FIRST batch — an error and an empty slide. Four attempts to VALIDATE the
     * id were each ruled out by a real round; none of them asked whether we
     * should be using one.
     *
     * The listing is where the id resolves. `getItem` refuses it and
     * `items.findIndex` finds it, which is the same route the probe takes.
     * Costs one sync on a path the user explicitly asked for.
     *
     * The thunk RE-ACQUIRES on every call rather than closing over a proxy,
     * which is what `renderShapesChunked` asks of a thunk in the first place.
     */
    let index = -1;
    // The deck ANSWERED, every id in the answer was readable, and the id is not
    // among them: the slide is not in the deck. Not the same as `index === -1`,
    // which is also what an unanswered listing or one with unreadable ids
    // leaves — see where it is used. (`slideIds` holds its listings to the same
    // bar for the same reason: an id nobody could read is not an absent one.)
    let notInTheDeck = false;
    if (opts.slideId) {
      const all = context.presentation.slides;
      all.load("items/id");
      await context.sync();
      const items = loadedItems(all);
      const ids = items?.map((s) => loadedValue(() => s.id));
      index = ids?.indexOf(opts.slideId) ?? -1;
      notInTheDeck = !!ids && index < 0 && ids.every((id) => typeof id === "string" && !!id);
      trace("insert", "resolved the target slide to an index", { slideId: opts.slideId, index });
      if (notInTheDeck)
        trace("insert", "the slide named for this chart is not in the deck — drawing on the selected slide", {
          slideId: opts.slideId,
          deckSlides: ids!.length,
        });
    }
    /**
     * BOTH come from the index once it resolves, and the first draft got this
     * half wrong in a way the suite caught in one run.
     *
     * It passed `undefined` here, so `getTargetSlide` fell through to the
     * SELECTED slide: the thunk drew on the right slide while `slide.load("id")`
     * read the id of whichever slide the user happened to be looking at, and
     * THAT id went out on the `EditTarget`. The next update then hunted the
     * chart on the wrong slide. `edits a chart on a slide added in this
     * session` failed on precisely that.
     *
     * The thunk still RE-ACQUIRES on every call — the half that fixes the held
     * proxy — while this single handle exists only to carry the id out.
     */
    // AN ID THE LISTING DID NOT HOLD IS NOT HANDED TO `getTargetSlide`, whose
    // `getItem` returns a proxy on the real host and refuses a dead id at the
    // FIRST SYNC THAT USES IT — inside `renderShapesChunked`, long after the
    // fallback it was relied on for could have fired. The insert then threw (the
    // outer recovery cannot help: `reading` is only taken for `index >= 0`) where
    // `InsertOptions.slideId` promises the selected slide. Only the test fake
    // throws at the call, which is how the suite saw the fallback work. So when
    // the deck has just said the slide is absent, no id is passed and the
    // selected slide is the target. A listing that did NOT answer still gets the
    // id: there the slide may well be there, and the draw's own error is the
    // honest outcome if it is not.
    const slide =
      index >= 0
        ? context.presentation.slides.getItemAt(index)
        : getTargetSlide(context, notInTheDeck ? undefined : opts.slideId);
    slide.load("id");
    const getSlide: SlideThunk = index >= 0 ? () => context.presentation.slides.getItemAt(index) : () => slide;
    onPhase?.("queue", `${scene.nodes.length} nodes`);
    // Committed in batches: the whole scene in one sync is what a live canvas
    // will not take. Each batch reports, so progress here is measured, not
    // guessed — see renderShapesChunked.
    let created: Awaited<ReturnType<typeof renderShapesChunked>>;
    try {
      created = await step("drawing the chart's shapes", () =>
        renderShapesChunked(context, getSlide, scene, opts, (sending, total) =>
          onPhase?.("commit", `${sending} of ${total} shapes`),
        ),
      );
    } catch (err) {
      // Round 370's question, asked at the moment it matters. Costs nothing
      // unless the draw has already failed. See `askWhatTheDeckStillHolds`.
      const reading = index >= 0 ? await askWhatTheDeckStillHolds(opts.slideId, index) : "unreadable";
      /**
       * THE SLIDE IS GONE, SO THIS IS RECOVERABLE — and the caller is told by a
       * flag on the error rather than here, because retrying inside this
       * `ppRun` would nest a context inside a failed one.
       *
       * `gone` IS THE WHOLE GUARD, and the version shipped in `2414ceb` had a
       * second one that was both broken and unnecessary. It required that
       * nothing had been committed, counted from the `onBatch` callback — whose
       * first argument is named `sending` and is reported BEFORE the sync, by
       * deliberate design ("the sync is where a bad host stops answering, so
       * this is the number that has to be on screen WHILE we wait"). On the
       * host that number was 10 before the first batch failed, so the guard
       * never held and THE FALLBACK NEVER FIRED. Round 372 is the receipt: the
       * discriminator reads "gone" twice and there is not one fallback line in
       * its trace. The unit tests passed because the fake fails earlier —
       * synchronously, at `getSlide()`, before a shape is queued — so it
       * reported 0 where the host reports 10. A fake that cannot fail the way
       * the real thing fails, again.
       *
       * Switching it to the `sink` would have repeated the mistake: `sink` IS
       * the accumulator (`const created = sink ?? []`) and fills at QUEUE time,
       * not on commit.
       *
       * And no such guard is needed. It was there to prevent a double-draw —
       * re-running a scene whose first batches had already landed. But shapes
       * live on a slide, and this branch is only reached when that slide is
       * GONE: whatever had landed went with it. There is nothing left to draw
       * twice. The double-draw risk exists only while the slide SURVIVES, which
       * is exactly what `reading !== "gone"` already excludes.
       *
       * ONLY IF "GONE" MEANS THE SLIDE IS MISSING. It once meant "the index is
       * past the end of the deck", and a slide that survived an earlier slide's
       * deletion satisfied that while still holding its committed batches — the
       * premise above was false for it and the chart was drawn twice. The
       * classifier now asks the listing for the id first; see
       * `askWhatTheDeckStillHolds`.
       */
      trace("insert", "the draw failed — deciding whether it can be re-run", {
        reading,
        recoverable: reading === "gone",
      });
      if (reading === "gone" && err && typeof err === "object") {
        (err as { ownSlideVanished?: boolean }).ownSlideVanished = true;
      }
      throw err;
    }
    // Shapes are committed by now, so grouping/tagging (which some hosts,
    // notably PowerPoint on the web, don't support) can't roll back the chart.
    onPhase?.("group");
    const [tagged] = await step("grouping and tagging the new chart", () =>
      groupAndTagAll(context, [
        {
          getSlide,
          created,
          opts: { ...opts, altText: scene.desc, altTitle: scene.title },
          // Any chart that will be GROUPED, not just one that crossed a sync
          // boundary — this host refuses a creation proxy for addGroup whatever
          // its age. See `needsPreGroupRefresh`.
          refreshShapes: needsPreGroupRefresh(created, opts),
        },
      ]),
    );
    onPhase?.("done");
    // Hand back an edit target, so a caller that inserted as a RECOVERY (see
    // updateChartResilient) can keep the chart editable instead of telling the
    // user to go and find it.
    //
    // Null only when there is no id at all. It used to be null whenever the
    // host would not TAG the chart too — the comment here said so — and that
    // stopped being true when the `unresolved` re-read was added to
    // `groupAndTagAll`: an untagged chart now comes back with a perfectly good
    // shape id. Which left the caller no way to tell a re-editable chart from
    // one carrying no config, so it printed "Done." over both. `lost` is that
    // difference, carried rather than discarded.
    const t = tagged?.target;
    // The slide's own id, which the load at the top asked for. A host that did
    // not answer leaves nothing to re-open — the same answer as an untagged
    // chart, and better than an EditTarget naming a slide we cannot name.
    const slideId = loadedValue(() => slide.id);
    if (!t || typeof slideId !== "string") {
      // SAY WHICH CHART FELL OUT OF THE SETTLE QUEUE, AND WHY.
      //
      // A chart that reaches here is never pushed to `untagged`, so the settle
      // pass never sees it. Across 180 archived rounds, **25 rounds carry a
      // `tagging failed` line and no `settle pass:` line at all** — 27 charts
      // that failed tagging and got no repair attempt, and 26 of those rounds
      // still reported `scenario passed`. The silence is the whole problem:
      // `settleUntaggedCharts` traces unconditionally once it has anything to
      // do, so no line means nothing was queued, which is indistinguishable
      // from a settle that ran and failed.
      //
      // NOT REORDERED, and that was the tempting fix. The push needs BOTH
      // `t.id` and `slideId` — a settle re-opens the slide to find the shape —
      // so a chart missing either cannot be queued at all. The early return is
      // right; its silence was not.
      //
      // Which of the two is missing decides whether anything could be done:
      // no `t` is a chart with no identity, and there is nothing to settle; a
      // good `t` with an unreadable slide id is a chart we can name but not
      // place, which a deck-wide search could in principle still reach. The
      // archive cannot say which of those the 27 were, because nothing
      // recorded it. Now it does.
      trace("insert", "not queueing a settle: the chart cannot be named and placed", {
        haveTarget: !!t,
        haveSlideId: typeof slideId === "string",
        shapeId: t?.id,
        wouldHaveNeededSettle: !tagged?.tagged && !!opts.tagData,
      });
      return null;
    }
    if (!tagged?.tagged && opts.tagData) untagged.push({ key: t.id, slideId, tagData: opts.tagData, shapeId: t.id });
    // AN ID THIS HOST HAS AGREED TO NAME — see `namedShape`.
    //
    // Recorded only when the tag WROTE, because that is the evidence: the tag
    // went onto this shape through this id and the host accepted it. A chart
    // that lost its config proves nothing about whether its id is honoured.
    if (tagged?.tagged) rememberNamedShape(slideId, t.id);
    return {
      slideId,
      shapeId: t.id,
      left: t.left,
      top: t.top,
      partIds: tagged?.partIds,
      origin: { left: opts.left ?? 60, top: opts.top ?? 90, anchorLeft: t.left, anchorTop: t.top },
      ...(tagged?.tagged ? {} : { lost: "no-config" as const }),
    };
  });
  // After the run, never inside it: the context that could not write the tag is
  // the one thing that certainly cannot write it now.
  const settled = (await settleUntaggedCharts(untagged)).size;
  // A chart that is re-editable again must not still be reported as lost —
  // `lost: "no-config"` is what makes the pane tell the user their chart cannot
  // be re-opened. Decided from the settle's own committed sync, not from a
  // second readback: `settleAndTagChart` returns true only after its write
  // landed, which is the same bar `taggedOk` uses inside the drawing context.
  if (inserted?.lost === "no-config" && settled > 0) {
    const { lost: _lost, ...reEditable } = inserted;
    return reEditable;
  }
  return inserted;
}

/** Replace an existing SSF Charts group with a re-rendered scene, in place. */
export async function updateChartInSlide(
  scene: Scene,
  target: EditTarget,
  opts: InsertOptions = {},
): Promise<EditTarget | null> {
  return traceAbout(drawKey(), () => updateChartInSlideInner(scene, target, opts));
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
): Promise<EditTarget | null> {
  const [next] = await updateChartsInSlides([{ scene, target, opts }]);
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
 * Add one blank slide for a chart to go on, and name it. `null` if it did not.
 *
 * For the slow-insert offer: adding to a loaded slide costs about 24s where a
 * new slide costs about 0.75s, so the pane offers to move the chart rather than
 * make the user wait. That offer is only honest if the slide it promises
 * actually arrives.
 *
 * THROUGH `addSlides`, NOT AROUND IT, and that is the whole reason this exists
 * as a function rather than a `slides.add()` at the call site. This host DROPS
 * add() calls: `addSlides` retries `MAX_ADD_RETRY_ROUNDS` times, re-reads the
 * count from a fresh context, and returns thunks only for slides that really
 * landed — plus it books the shortfall into `lastAddsLost` so a lost slide is
 * counted rather than merely absent. A hand-rolled add here would silently put
 * a chart nowhere and report success, which is worse than the slow insert it
 * was trying to avoid.
 *
 * `null` on every failure — a dropped add, a slide that will not name itself, a
 * throw — because the caller's fallback is to insert where the user originally
 * asked. Losing the offer is a nuisance; losing the chart is not acceptable.
 */
export async function addSlideForChart(): Promise<string | null> {
  try {
    /**
     * THE ID IS READ FROM A FRESH CONTEXT, BY DIFFING THE DECK — and the version
     * before this one returned an id no caller could use.
     *
     * It took a positional thunk (correct) and then read `.id` off it INSIDE the
     * same `ppRun` that issued the add, after one sync. That returns the
     * ADD-TIME id, and the rule this file states 350 lines above `getTargetSlide`
     * is exactly that a new slide's id is not durable until the slide settles.
     * The two spaces are not near-misses: `4123571152#123571113` at add time
     * against `256#2587447327` once settled.
     *
     * WHAT IT COST. Every caller passing that id into `insertSceneIntoSlide`
     * fails on its FIRST batch with `GeneralException` at
     * `SlideCollection.getItem`, and the crash records carry the statement
     * verbatim: `var slide = slides.getItem("4123571152#123571113");` while the
     * same rounds list deck ids as `256#109857222`. `stop a run mid-draw` has
     * failed on all six builds since it began using an added slide, and
     * `a big chart on a slide of its own` — written to isolate this, with no
     * stop involved — failed the same way on its first run.
     *
     * AND IT IS NOT ONLY THE HARNESS. `offerOwnSlide` ships: when a user accepts
     * "put it on a slide of its own", `app.ts` passes this id straight into the
     * same call. They get an error and an empty slide.
     *
     * DIFFED RATHER THAN RE-READ POSITIONALLY, because the position is not
     * knowable from here — `addSlides` does not say where it landed, and
     * assuming "the last one" would be a guess about a host that has been seen
     * to append elsewhere. Both listings go through `slideIds`, which runs in
     * its own context, so both sides of the diff are in the id space `getItem`
     * accepts. Two extra deck reads per add, on a path that already costs a
     * slide add and a settle.
     *
     * REFUSES RATHER THAN GUESSES when it has to: a deck that will not list
     * before the add (nothing is added at all, so no orphan is left), one that
     * will not list after even on a second ask, and a diff whose newest slides
     * cannot be proved new. Null is what the caller already handles — `app.ts`
     * says "Could not add a slide — inserting here instead."
     *
     * A DIFF THAT IS NOT EXACTLY ONE SLIDE USED TO BE A REFUSAL, FULL STOP, and
     * the slides it refused to name stayed in the deck. This host does both
     * things it can produce here: ONE `add()` lands TWO slides (every
     * `scratch slide landed but could not be named` event in the archive has
     * `after - before === 2`), and appending renumbers an existing slide so the
     * diff names two ids for a deck that grew by one. `addSlides` hands out a
     * thunk for the first and says `added`; this then returned null, and the
     * user who had accepted "put it on a slide of its own" got two blank slides
     * at the end of the deck, a message saying no slide could be added, and the
     * slow insert the offer exists to spare them. `claimAppendedSlide` owns what
     * happens instead.
     */
    /**
     * BEFORE the add, deliberately: a deck we cannot list is a deck whose new
     * slide we could not name afterwards, and adding one anyway would leave a
     * blank slide nobody asked for behind.
     *
     * RETRIED ONCE, because this read is now on the critical path and a single
     * failed sync is a bad moment rather than a refusal — `addSlides` has
     * recovered exactly that inside the add since it was written, and moving a
     * read in front of it must not quietly make the whole offer less tolerant
     * than it was. One retry, no new machinery; a host that refuses twice is
     * making a statement.
     */
    const listOnce = async (): Promise<string[] | undefined> => {
      // CAUGHT, not just null-coalesced. `slideIds` does not swallow a failed
      // sync — it throws — so `(await slideIds()) ?? (await slideIds())` never
      // reaches its second call and the retry above was decorative. Caught by a
      // test that had been passing for the wrong reason before this line.
      try {
        return await slideIds();
      } catch {
        return undefined;
      }
    };
    const before = (await listOnce()) ?? (await listOnce());
    if (!before) return null;
    const known = new Set(before);
    const added = await ppRun(async (context) => {
      const thunks = await addSlides(context, 1, await blankLayoutTarget(context));
      return thunks.length > 0;
    });
    if (!added) return null;
    /**
     * THE ID IS REPORTED, NOT TESTED, AND THE CALLER RESOLVES IT TO AN INDEX.
     *
     * This comment used to open "THE ID IS TESTED, NOT TRUSTED, AND THAT IS THE
     * WHOLE FIX" and went on to describe a `getItemOrNullObject` probe, a
     * re-listing loop and a retry budget. `6438dd1` removed all of it and left
     * the prose, which is worse than no comment: it told a reader the returned
     * id had been validated. It has not been. What follows is one listing, one
     * diff, and the single fresh id.
     *
     * The probe was removed because it asked an EASIER question than its
     * caller. Four such fixes were tried and each was ruled out by a real
     * round: a fresh-context listing, a `getItemOrNullObject` probe, a
     * `getItem`+`load("id")` probe and a `getItem`+`shapes.getCount()` probe.
     * A probe that resolves proves the host will answer about the slide, not
     * that it will accept a hundred shapes onto it.
     *
     * So the id is returned as-is and `insertSceneIntoSlide` turns it into an
     * INDEX against the deck listing, because the id CHANGES:
     * `4123571153#123571113` at add time and `256#2587447327` once settled are
     * one slide under two names. That is what round 369 verified at 16:9 —
     * 103 of 103 shapes onto a slide added seconds earlier.
     *
     * AND IT IS NOT ENOUGH AT 4:3. Round 370: the add reports `landed=1`, the
     * listing puts the slide at index 7 of 8, `getItemAt(7)` throws
     * `GeneralException`, and the next scenario sees a deck of 7. Either the
     * slide did not persist or the host will not hand it over yet — the
     * evidence fits both, and nothing here can tell them apart. See
     * `docs/BACKLOG.md`, "The by-index fix works at 16:9 and cannot work at
     * 4:3", for the one measurement that would.
     *
     * A null here is handled: `app.ts` falls back to the slide the user was on.
     */
    // ASKED TWICE, like the listing before the add and for the same reason: a
    // single failed sync here is a bad moment, and the cost of treating it as a
    // refusal is not "no id" but a slide the add has already put in the deck.
    const after = (await listOnce()) ?? (await listOnce());
    if (!after) {
      trace("host", "a slide was added for a chart but the deck would not list afterwards", {
        before: before.length,
      });
      return null;
    }
    const fresh = after.filter((id) => !known.has(id));
    if (fresh.length === 1) return fresh[0];
    return await claimAppendedSlide(before, after);
  } catch {
    return null;
  }
}

/**
 * The slide `addSlideForChart` hands back when the id diff names more than one
 * new id — and the cleanup that goes with claiming it.
 *
 * Two host behaviours put more than one id in the diff, and they need opposite
 * handling of what is left over:
 *
 *   the deck grew by ONE, two ids are new   appending renumbered an existing
 *                                           slide. One slide landed; nothing to
 *                                           take back.
 *   the deck grew by TWO or more            one `add()` landed several slides.
 *                                           All but the one we use are taken back
 *                                           out — each one a FRESH READ has shown
 *                                           to hold no shapes, and no other.
 *
 * `slides.add()` APPENDS, so the slides the add made are the last `grew` of the
 * deck. That is the whole basis, and it is checked rather than assumed: every
 * one of those trailing ids must be absent from the listing taken before the
 * add. A tail that contains a slide the deck already held means the add did not
 * land where an add lands, and this refuses — it names nothing and deletes
 * nothing, because the only thing worse than a blank slide left behind is a
 * slide of the user's removed. `addScratchSlide` makes the same claim on the
 * same evidence (`test/host-probe.test.ts` arms `addsAtFront` and
 * `renumbersOnAdd` together to prove the freshness half).
 *
 * "ABSENT FROM THE LISTING" PROVES THE SLIDE IS NEW TO THE LISTING, NOT THAT THE
 * ADD MADE IT, and this deleted on the first alone. A slide that appears between
 * the two listings — a co-author's, or the user duplicating the last slide while
 * the offer is mid-add — lands BEFORE the appended one and satisfies both tests,
 * so it was deleted with whatever it held (25 shapes, in the reproduction) and
 * the chart went on the slide behind it. Before `54bde3b` a diff that was not
 * exactly one slide deleted nothing. A slide the add made is BLANK — it is built
 * on the blank layout — so blank is the extra test, asked of the deck now rather
 * than assumed: an extra whose shape count does not read back as zero (it holds
 * shapes, or the host would not say) is left where it is and traced. That also
 * leaves a blank behind on a deck with no blank layout, where the add inherits
 * placeholders; a blank slide in a finished deck is the cheaper mistake.
 *
 * The LAST of the new slides is the one used, as there. The others go through
 * `deleteSlideById`, which re-reads the deck and matches the id before it
 * deletes by position. When one will not go the chart is still put on its own
 * slide — what the user asked for — and the leftover is traced, because a
 * silent blank slide in a finished deck is the defect this repairs.
 */
async function claimAppendedSlide(before: string[], after: string[]): Promise<string | null> {
  const known = new Set(before);
  const grew = after.length - before.length;
  const added = grew >= 1 ? after.slice(-grew) : [];
  if (!added.length || added.some((id) => known.has(id))) {
    trace("host", "the deck's newest slides could not be attributed to the add made for a chart", {
      before: before.length,
      after: after.length,
      grew,
    });
    return null;
  }
  const claimed = added[added.length - 1];
  const extras = added.slice(0, -1);
  // ONE read for all of them, in a context of its own and taken now — after the
  // add and its listing, so it is the deck's answer about these slides at the
  // moment of deleting them. `countSlideShapesOnce` leaves an id it could not
  // read out of the map, which is not zero: only a count that reads back as
  // exactly 0 clears a slide for deletion.
  const counts = extras.length ? await countSlideShapesOnce(extras) : new Map<string, number>();
  const stuck: string[] = [];
  const kept: string[] = [];
  // Highest first, so taking one out cannot move the position of another still
  // to go.
  for (const id of [...extras].reverse()) {
    if (counts.get(id) !== 0) {
      kept.push(id);
      trace("host", "left a new-looking slide in the deck: it is not shown to be blank", {
        slideId: id,
        shapes: counts.get(id) ?? "unreadable",
      });
      continue;
    }
    if (!(await deleteSlideById(id))) stuck.push(id);
  }
  // A different line from `addScratchSlide`'s "claimed the appended slide
  // though the id list churned": `poolIdChurn` counts that one, and these are a
  // different population (a slide for a chart, not a probe's scratch).
  trace("host", "claimed the appended slide for a chart though the id diff named several", {
    before: before.length,
    after: after.length,
    landed: grew,
    removed: extras.length - stuck.length - kept.length,
    leftBehind: stuck.length,
    notBlank: kept.length,
  });
  return claimed;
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

/**
 * Second chance for the shapes a by-id lookup would not resolve.
 *
 * PowerPoint on the web refuses `shapes.getItem(id)` for shapes a run has
 * recently created, and answers a collection read of the same slide perfectly
 * well. Every other user of that asymmetry in this file recovered a TAG with it;
 * this recovers the update itself, which is the one place the refusal was still
 * being read as "the user deleted this chart".
 *
 * Returns the shapes it could re-acquire, keyed by the ENTRY that asked — never
 * by shape id. PowerPoint numbers shapes per slide, so two charts on different
 * slides routinely share an id (423 of the 469 archived decks that carry an
 * inventory hold two `PowerChart` groups under one id), and a map keyed on the
 * id let the later slide's shape overwrite the earlier one's: both charts then
 * held the SAME proxy, one redraw deleted the other chart's group and left its
 * own old one under the new, and drew at the other slide's position. A shape
 * genuinely absent from its slide is absent from the collection too, so it is
 * simply not in the map, and the caller drops it exactly as before.
 *
 * An ungrouped chart's PARTS come back with it. The collection that confirms
 * the tagged shape lists every part of the chart too, and the by-id lookups
 * that would have confirmed them died in the same refused sync — so without
 * this the delete took the anchor alone and the rest of the chart stayed under
 * every redraw, untracked, because the new parts tag names only the new shapes.
 *
 * ONE EXTRA SYNC, and only when something went unanswered. Slides are read
 * once each however many charts on them were refused, because the refusals
 * arrive in batches — a whole update against a freshly added slide is the
 * shape of it — and a read per chart would turn one bad slide into a dozen
 * round trips.
 *
 * Best-effort throughout. A re-read that fails leaves the map empty and the
 * caller behaving precisely as it did before this existed, which is the only
 * safe way to add a step to a path whose other outcome is deleting someone's
 * chart.
 */
async function reReadRefusedShapes<E extends { it: { target: EditTarget }; old: PowerPoint.Shape }>(
  context: PowerPoint.RequestContext,
  entries: E[],
  wholeResolveRefused = false,
): Promise<Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>> {
  const out = new Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>();
  // A refused sync resolved NOTHING, so every chart in the batch is a candidate
  // — there is no way to tell from out here which lookup poisoned it, and the
  // others' proxies are just as unloaded.
  const refused = entries.filter((e) => (wholeResolveRefused || !hostAnswered(e.old)) && e.it.target.shapeId);
  if (!refused.length) return out;
  const bySlide = new Map<string, E[]>();
  for (const e of refused) {
    const asked = bySlide.get(e.it.target.slideId) ?? [];
    asked.push(e);
    bySlide.set(e.it.target.slideId, asked);
  }
  trace("update", "a by-id lookup went unanswered — re-reading the slide instead", {
    charts: refused.length,
    slides: bySlide.size,
  });
  try {
    const reads = [...bySlide.keys()].map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      // `left,top` alongside the id, because the caller reads the live position
      // off whatever proxy it ends up with — and a recovered shape that cannot
      // say where it is costs that chart its drag delta for no reason.
      shapes.load("items/id,left,top");
      return { slideId, shapes };
    });
    await boundedSync(context, "re-reading a slide whose shape ids were refused");
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items?.length) continue;
      // Matched within THIS slide's own collection: an id means something only
      // beside the slide it was read from.
      const listed = (id: string) => items.find((sh) => loadedValue(() => sh.id) === id);
      for (const e of bySlide.get(slideId) ?? []) {
        const shape = listed(e.it.target.shapeId);
        if (shape) out.set(e, { shape, parts: (e.it.target.partIds ?? []).map((id) => listed(id)) });
      }
    }
  } catch (err) {
    trace("update", "the re-read of a refused slide would not answer either", { error: errorText(err) });
    return out;
  }
  trace("update", "re-read recovered shapes a by-id lookup had refused", {
    asked: refused.length,
    recovered: out.size,
    // The parts of ungrouped charts the same read listed, against the parts the
    // chart claims. A short answer here is the host re-keying shapes it listed
    // under other ids (see `deleteShapesById`) and leaves those parts behind.
    partsAsked: refused.reduce((n, e) => n + (e.it.target.partIds?.length ?? 0), 0),
    partsListed: [...out.values()].reduce((n, r) => n + r.parts.filter(Boolean).length, 0),
  });
  return out;
}

/**
 * The parts of an ungrouped chart that are there to be deleted with it.
 *
 * A part the by-id lookup confirmed (`isLive`), else the one the slide's own
 * collection listed under that id when the lookup was refused — appearing in the
 * slide's collection is positive proof the shape exists, the same proof that
 * re-acquires the tagged shape. A part neither source confirms is left alone:
 * deleting a shape we cannot see risks taking something that is not ours, while
 * a stray under the redraw is a visible, fixable outcome and a wrong delete is
 * neither.
 *
 * `listed` is aligned with `parts` (both follow the chart's `partIds`), which is
 * what keeps one part from being deleted twice through two proxies.
 */
function confirmedParts(parts: PowerPoint.Shape[], listed: (PowerPoint.Shape | undefined)[]): PowerPoint.Shape[] {
  const there: PowerPoint.Shape[] = [];
  parts.forEach((p, k) => {
    const shape = isLive(p) ? p : listed[k];
    if (shape) there.push(shape);
  });
  return there;
}

/** The number a shape id ends in, or undefined when it does not end in one. */
function shapeOrdinal(id: string): number | undefined {
  const n = /(\d+)$/.exec(id);
  return n ? Number(n[1]) : undefined;
}

/**
 * Which of these ungrouped charts name parts that ANOTHER chart on the slide
 * names too — and so are not theirs to rewrite or delete.
 *
 * An ungrouped chart's identity is its parts tag: the anchor carries the ids of
 * the chart's other shapes, and the update resolves them on the slide and treats
 * whatever it finds as the chart. That is only true while the tag is on the
 * shape that drew them. The tag survives a copy (desktop keeps shape tags, and
 * `partIdsOf` says it travels into other decks), and a same-slide duplicate —
 * Ctrl+D, or copy and paste — gives the copy NEW shape ids and the ORIGINAL's
 * parts tag. Every id in it then resolves to a live shape of the original, and
 * the copy's update wrote its changed nodes onto the original's bars (leaving
 * the original a bar short and the copy two bars deep), or on a redraw deleted
 * all twenty-three of the original's parts and stranded the copy's own under
 * the new drawing.
 *
 * NOTHING ELSE ON THE SHAPES CAN SAY SO. The parts carry no tag of their own, and
 * the copy's anchor tag is a verbatim copy of the original's — fingerprint,
 * origin and all. The only evidence is that a SECOND shape on the slide names the
 * same ids, so that is what is read: the parts tag of every top-level shape that
 * is not one of the chart's own parts, two syncs for the whole batch and none at
 * all when no chart in it has a parts list (a grouped chart has none, and is not
 * exposed — its members are read off the group).
 *
 * THE OWNER IS THE OLDER ANCHOR. Two shapes sharing a parts list are a chart and
 * its copy, and a shape added to a slide is given an id above those already on it,
 * so the lower id is the original. Editing the original still works exactly as it
 * did; only the chart that is NOT the owner has its list dropped. An id that
 * carries no number cannot be ordered, and then nobody owns the list: a
 * stray under a redraw is a visible, fixable outcome, and a wrong delete of
 * someone else's chart is neither (the rule `confirmedParts` already states).
 *
 * A chart whose list is dropped is updated with the anchor alone — redrawn, with
 * its own parts left where they are, because nothing can say which they are. It
 * costs the copy a clean edit; it cannot cost the original a shape.
 *
 * Best-effort: a slide the host will not list says nothing, and the caller then
 * behaves exactly as it did before this existed.
 */
async function partsNamedByAnotherChart<E extends { it: { target: EditTarget } }>(
  context: PowerPoint.RequestContext,
  entries: E[],
): Promise<Set<E>> {
  const foreign = new Set<E>();
  const listed = entries.filter((e) => e.it.target.partIds?.length && e.it.target.shapeId);
  if (!listed.length) return foreign;
  const bySlide = new Map<string, E[]>();
  for (const e of listed) bySlide.set(e.it.target.slideId, [...(bySlide.get(e.it.target.slideId) ?? []), e]);
  try {
    const reads = [...bySlide.keys()].map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      shapes.load("items/id,items/type");
      return { slideId, shapes };
    });
    await boundedSync(context, "listing a slide whose charts name their parts");
    const asked: { slideId: string; id: string; parts: PowerPoint.Tag }[] = [];
    for (const { slideId, shapes } of reads) {
      const items = loadedItems(shapes);
      if (!items) continue;
      // A chart's own parts are never the claimant: the question is who ELSE
      // names them.
      const ours = new Set(bySlide.get(slideId)!.flatMap((e) => e.it.target.partIds ?? []));
      for (const shape of items) {
        const id = loadedValue(() => shape.id);
        if (typeof id !== "string" || ours.has(id)) continue;
        // Not a placeholder's: see `isPlaceholderShape`. One on the slide
        // rejected this sync, the catch below answered "nobody else names these
        // parts", and an edit of a Ctrl+D copy wrote over the original.
        if (isPlaceholderShape(shape)) continue;
        const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
        parts.load("value");
        asked.push({ slideId, id, parts });
      }
    }
    await boundedSync(context, "reading which shapes name a chart's parts");
    for (const { slideId, id, parts } of asked) {
      const named = partIdsOf(parts);
      if (!named) continue;
      for (const e of bySlide.get(slideId)!) {
        const own = e.it.target.shapeId;
        if (id === own || !named.some((n) => e.it.target.partIds!.includes(n))) continue;
        // The chart keeps its list only when it is provably the older of the two.
        // An id with no number in it cannot be ordered, and then nobody owns it.
        const mine = shapeOrdinal(own);
        const theirs = shapeOrdinal(id);
        if (mine !== undefined && theirs !== undefined && mine < theirs) continue;
        foreign.add(e);
        trace("update", "a chart's parts list names shapes another chart on the slide names too — leaving them alone", {
          slideId,
          shapeId: own,
          alsoNamedBy: id,
          shared: named.filter((n) => e.it.target.partIds!.includes(n)).length,
          of: e.it.target.partIds!.length,
        });
      }
    }
    for (const { parts } of asked) untrack(parts);
  } catch (err) {
    trace("update", "could not ask who else names a chart's parts", { error: errorText(err) });
  }
  return foreign;
}

/**
 * What an update hands back for a chart whose group-and-tag step produced no
 * target at all — three different situations that look identical from here.
 *
 * Extracted because getting one of the three wrong is invisible in a green
 * suite and expensive on a real host, and because the state that produces it
 * needs four simultaneous host failures to reproduce end-to-end. The rule is
 * pure; it should be checkable without a PowerPoint.
 *
 * - **Drew, then lost its identity.** `groupAndTagAll` could not group it,
 *   could not tag it, and could not even read an id back — a real PowerPoint
 *   did all three in one scenario on 2026-08-06, ending `reading back where the
 *   charts landed | InvalidParam passed to GetItem(id)`. The chart is on the
 *   slide and carries no config, so it is `no-config`: THERE, but not
 *   re-openable. This case used to return the target bare, and that hole is why
 *   the settle pass never ran on that host — `lost` stayed undefined, the
 *   `no-config` filter matched nothing, and `settleUntaggedCharts` returned
 *   before it could even trace. Five "tagging failed" events in one run and not
 *   one settle attempt, which from outside looked exactly like a settle that
 *   had tried and failed. Two entirely different bugs; only one was real.
 * - **Wrecked before it drew.** A stop broke in after the delete committed, so
 *   the shapes are gone and the old `shapeId` names something deleted:
 *   `unknown-shape`. Returning it bare was the original trap — the pane kept it
 *   as the live edit target, printed "Done." in green, and the next push
 *   resolved a dead id and told the user their chart was gone.
 * - **Neither.** A stop broke in BEFORE the delete committed. The chart still
 *   has its shapes and its old target is still true, so it comes back untouched.
 */
export function targetWithNoTagResult(old: EditTarget, o: { drew: boolean; wrecked: boolean }): EditTarget {
  if (o.wrecked && !o.drew) return { ...old, lost: "unknown-shape" };
  if (o.drew) return { ...old, lost: "no-config" };
  return old;
}

/** The target without the answer a previous update left on it. See `updateChartsInSlides`. */
function withoutSize(target: EditTarget): EditTarget {
  const { size: _size, ...rest } = target;
  return rest;
}

/**
 * `targets` with the per-chart answer attached — see `UpdatedTargets`.
 *
 * `touchedAs` maps an index in `targets` to the index of the chart asked about
 * that it answers for, and holds ONLY the charts this call touched: the rest stay
 * `null`. Built from the call's own bookkeeping rather than read back off the
 * targets, because a target cannot say it: the one a Stop left alone and the one
 * an in-place edit returned are the same object.
 */
function withPerItemAnswer(targets: EditTarget[], touchedAs: Map<number, number>, asked: number): UpdatedTargets {
  const perItem = Array.from({ length: asked }, (): EditTarget | null => null);
  for (const [i, k] of touchedAs) perItem[k] = targets[i] ?? null;
  return Object.defineProperty(targets, "perItem", { value: perItem }) as UpdatedTargets;
}

/**
 * The charts an update drew whose config tag did not land, as the settle pass
 * wants them — keyed by their index in `updated`.
 *
 * Same contract as the insert path: charts whose config tag the drawing context
 * could not write, settled and tagged from a fresh one afterwards. This is the
 * path `same scale across the deck` drives, and the one that reported "3 of 8
 * charts carry the shared scale" on a real host.
 */
function chartsToSettle(
  updated: EditTarget[],
  planned: (string | undefined)[],
  untargeted: Set<number>,
): { key: string; slideId: string; tagData: string; shapeId?: string }[] {
  return (
    updated
      // `planned`, not `items` — the two are different index spaces the moment a
      // single item is filtered out, and mixing them tagged the wrong chart.
      .map((t, i) => ({ t, i, tagData: planned[i] }))
      .filter(({ t, tagData }) => t.lost === "no-config" && tagData)
      .map(({ t, i, tagData }) => ({
        key: String(i),
        slideId: t.slideId,
        tagData: tagData!,
        // Omitted for a chart whose new shapes were never read back: its
        // `shapeId` names the shape THIS call deleted. Handing that to the settle
        // buys a guaranteed failure on a dead id in place of the collection
        // search that is the only thing left with a chance.
        shapeId: untargeted.has(i) ? undefined : t.shapeId,
      }))
  );
}

/**
 * Delete named shapes from one slide, in a context of its own.
 *
 * A fresh context on purpose: this runs after a redraw that stalled, and the
 * context it stalled in is exactly the one that cannot be trusted to carry a
 * repair. Best-effort — a stray that will not go is worth less than the
 * recovery that follows it.
 */
export async function deleteShapesById(slideId: string, ids: string[]): Promise<number> {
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
      await context.sync();
      let gone = 0;
      let unresolved = 0;
      for (const s of shapes) {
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
        gone++;
      }
      await context.sync();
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
    return 0;
  }
}

/**
 * Replace SSF charts in place — see the block above `UpdateWreckage` for the
 * batching and the failure contract. Answers `UpdatedTargets`: the targets of the
 * charts it resolved, and, in `perItem`, one answer for every chart asked.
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
  const items = asked.map((it) => (it.target.size ? { ...it, target: withoutSize(it.target) } : it));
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
  /**
   * The orphan instrument's before-reading, and what each slide churned.
   *
   * Only under verbose tracing, which every round turns on and no ordinary user
   * ever does — it costs one extra context, and an instrument that taxed every
   * edit in the product to answer a question about the host would not deserve
   * to ship. See `reportOrphanedShapes`.
   */
  const watching = tracing();
  const countsBefore = watching
    ? (await slideShapeCounts(items.map((i) => i.target.slideId))).counts
    : new Map<string, number>();
  const churn = new Map<string, { removed: number; drew: number; charts: number; withParts: number; atRisk: number }>();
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
  const updated = await ppRun(async (context) => {
    // 1. Resolve every old shape — one sync for all of them.
    //
    // getItemOrNullObject, never getItem: a target names a slide that the user
    // may have deleted, undone, or closed since we read it, and getItem THROWS
    // on a stale id — "InvalidParam passed to GetItem(id)", code 5010, which is
    // a normal condition wearing a crash's clothes. A chart whose slide is gone
    // is not an error, it is nothing to do.
    // `k` is the chart's place in what was asked. The filters below drop charts,
    // and once they have nothing else says which ones — see `withPerItemAnswer`.
    const found = items.map((it, k) => {
      const slide = context.presentation.slides.getItemOrNullObject(it.target.slideId);
      queueNullCheck(slide);
      return { it, slide, k };
    });
    await boundedSync(context, "resolving the charts' slides");

    // Confirmed present, never merely "not confirmed gone". A slide the host
    // would not answer for is one we cannot safely delete a chart off.
    const live = found.filter(({ slide }) => isLive(slide));
    if (!live.length) return [];
    const withOld = live.map(({ it, k }) => {
      // A FRESH handle for the lookups, not the one the liveness check above
      // just resolved — that one is a sync old by now, and a sync-old by-id
      // handle on a slide added this session is what the web host refuses. The
      // check keeps using its own proxy, because deciding whether the slide is
      // there is exactly what it was resolved for.
      const shapes = context.presentation.slides.getItemOrNullObject(it.target.slideId).shapes;
      const old = shapes.getItemOrNullObject(it.target.shapeId);
      // The shape's LIVE position, queued in the sync this resolution already
      // costs. The caller's EditTarget is a snapshot — the task pane holds one
      // from whenever the chart was loaded — so measuring the user's drag against
      // it reports no movement for a chart that has since been dragged, and the
      // update puts it back where it was. Only the host knows where the shape is
      // now.
      // `type` rides along with the position, on a load this sync already
      // carries. It is the discriminator the orphan instrument could not
      // otherwise get: stranding is only possible for an UNGROUPED chart,
      // because a group is deleted whole — and `partIds` cannot tell the two
      // apart, since a grouped chart has none either. Without this the reading
      // says "no growth" over a population that may have contained nothing at
      // risk, which is not an all-clear and would be read as one.
      //
      // `name,width,height` ride the same load: an ungrouped chart's tagged shape
      // IS node 0, and `tryInPlaceUpdate` checks it against the scene before it
      // writes anything. See `checkShapesAgainstScene`.
      old.load("left,top,type,name,width,height");
      // The config this chart was drawn from, and the fingerprint of the scene
      // it produced — both read in the sync that was already resolving the
      // shape, so the fast path below costs no extra round trip when it does
      // not apply. See `tryInPlaceUpdate`.
      //
      // Wrapped, because `old` may name a shape the user has since deleted and
      // reading `.tags` off a resolved-to-nothing proxy THROWS at queue time —
      // synchronously, out of the whole PowerPoint.run. That is not a theory:
      // the same access is what produced "Cannot read properties of undefined
      // (reading 'add')" on a real host, four times in one run. The liveness
      // check that would have caught it is a sync away, and this has to be
      // queued before it. No tags read is simply no fast path.
      let wasConfig: PowerPoint.Tag | undefined;
      let wasScene: PowerPoint.Tag | undefined;
      try {
        wasConfig = old.tags.getItemOrNullObject(CHART_TAG);
        wasConfig.load("value");
        wasScene = old.tags.getItemOrNullObject(CHART_SCENE_TAG);
        wasScene.load("value");
      } catch {
        wasConfig = undefined;
        wasScene = undefined;
      }
      // An ungrouped chart is more than its tagged shape (see CHART_PARTS_TAG).
      // Resolved in this same sync, so the delete below already knows which of
      // them the user has since removed by hand.
      const parts = (it.target.partIds ?? []).map((id) => shapes.getItemOrNullObject(id));
      // Each part has to be LOADED, not merely resolved. A getItemOrNullObject
      // proxy nobody loads takes no part in the sync, so `isNullObject` is never
      // populated and reading it throws PropertyNotLoaded — which is what
      // editing any UNGROUPED chart did, and PowerPoint on the web ungroups
      // every chart it cannot group. `old` above only escaped it by accident:
      // its load("left,top") is what put it in the sync — a REAL property,
      // which is the only kind that counts. See `queueNullCheck`.
      for (const p of parts) queuePartReads(p);
      // A GROUPED CHART HAS NO PARTS TAG BY DESIGN — its shapes live inside the
      // group and are deleted with it, so `ungroupedFallback` correctly writes
      // nothing for it. The in-place update then refused every grouped chart for
      // want of a list, which on this host is nearly all of them: 18 of 21 in
      // round 142, and the feature had never once run in 117 rounds.
      //
      // The group can be read directly at PowerPointApi 1.8 — `shape.group.shapes`
      // — which this project already requires for the rasteriser. office-js#3014
      // says sub-shapes "cannot be reached", and that note is from 2022 and is
      // now out of date; the type definitions carry `ShapeGroup.shapes` as a
      // `ShapeScopedCollection`.
      //
      // Queued in the SAME sync as the part lookups above, and only when there
      // is no parts list to use.
      //
      // **"SO IT COSTS NO EXTRA ROUND TRIP" IS WHAT THIS SAID, AND THE ARCHIVE
      // REFUTES IT.** `Shape.group` on a shape that is not a group returns
      // GeneralException — Microsoft's own reference says so — and that POISONS
      // THE SYNC it was queued in. The archive carries it 76 times across 38
      // rounds, and in the last twenty rounds it is EXACTLY 2 EVERY ROUND,
      // deterministic, always `errorLocation: Shape.group`,
      // `statement: var group = itemOrNullObject1.group;`. The very next trace
      // line is `a by-id lookup refused the whole resolve — re-reading the
      // slides instead`. So it costs a whole extra resolve, twice a round.
      //
      // WHY IT FIRES ON EVERY CHART: this is guarded by `parts.length`, and in
      // practice the parts list is not there when it is checked — `withParts`
      // is 0 across 872 charts. Every chart therefore reaches `.group`, and the
      // ones that are not groups throw.
      //
      // "HAS NEVER ONCE BEEN PRODUCED ON THIS HOST" STOOD HERE AND IS NOT WHAT
      // THAT ZERO SHOWS, corrected 2026-09-07. `withParts` is counted only on
      // charts whose in-place update was refused, and 77% of those refusals
      // are refused BECAUSE there is no parts list; the production-side
      // `gotPartsList` is 35. The behaviour this comment describes is
      // unaffected — the guard does fire on every chart — but the reason is
      // "the list is absent here", not "the list is never written".
      //
      // Which means the parts-list repair may remove this by itself: a chart
      // that arrives carrying parts never queues `.group` at all. Left to a
      // round to measure rather than restructured on that theory — the batch
      // shape here has three shipped-broken fixes on record behind it.
      const groupMembers = parts.length ? undefined : queueGroupMembers(old);
      return { it, k, old, parts, groupMembers, wasConfig, wasScene };
    });
    // WHAT THE BATCH ARRIVED CARRYING — the measurement the comment above asks
    // for, taken before the sync that may refuse it.
    //
    // The other `withParts` counter (`churn`, in the redraw loop) cannot answer
    // this: it is incremented only for charts whose in-place update was ALREADY
    // refused, so it counts a pool that excludes its own successes. Reading its
    // 0 as "no chart ever arrives with a parts list" is the inference that was
    // corrected on 2026-09-07. This one counts every chart in the batch,
    // whatever happens to it afterwards.
    //
    // `queuedGroup` is the population that can throw — `.group` on a shape that
    // is not a group returns GeneralException and poisons this sync. It is NOT
    // `charts - withParts`: `queueGroupMembers` also returns undefined when the
    // host is below PowerPointApi 1.8 and when the refusal is already latched
    // for this batch. Those two make it a real reading rather than a restated
    // subtraction, and the number to watch is whether it ever reaches 0.
    //
    // NO EMPTINESS GUARD, deliberately, and this line is why nobody should add
    // one. `tracePartsOutcome` needs its guard because it can be reached with
    // an empty list; this cannot. `items.length` returns at the top of the
    // function and `live.length` returns twenty lines above, so `withOld` holds
    // at least one chart by the time control gets here. A guard here would be a
    // condition no input can make false — an instrument that cannot report
    // nothing, dressed as one that checks.
    trace("update", "parts lists at the update", {
      charts: withOld.length,
      withParts: withOld.filter((e) => e.parts.length > 0).length,
      queuedGroup: withOld.filter((e) => e.groupMembers !== undefined).length,
    });
    // THE REFUSAL LANDS HERE, not on the proxies. A by-id lookup that this host
    // will not honour poisons the SYNC it was queued in — `InvalidParam passed
    // to GetItem(id)`, errorLocation `ShapeCollection.getItem` — so an
    // unguarded sync took the whole update down with it, every chart in the
    // batch included, and the caller saw only a null target.
    //
    // That is the common case rather than the exotic one: 46 of the 47 recorded
    // `explode a degraded picture` failures carry `idRefusals > 0`, and the ones
    // that could report a verdict said the chart was STILL ON THE SLIDE. An
    // update that dies wholesale over a lookup is a silent no-op on a chart the
    // user is looking at.
    let refusedResolve = false;
    try {
      await boundedSync(context, "resolving the charts' shapes");
    } catch (err) {
      // Never swallowed — recorded, then recovered from. If the re-read below
      // cannot save it either, `alive` empties and the caller behaves exactly
      // as it did before this catch existed.
      refusedResolve = true;
      trace("update", "a by-id lookup refused the whole resolve — re-reading the slides instead", {
        charts: withOld.length,
        error: errorText(err),
      });
    }

    // ASK AGAIN, before deciding anything is gone. A by-id lookup is the one
    // thing PowerPoint on the web reliably refuses, and a collection read is the
    // one thing it reliably honours — the same asymmetry the settle pass is
    // built on, and the same one `faults.refuseShapeById` was written to model.
    //
    // Two ways in. The sync refused outright, in which case NOTHING in the batch
    // resolved and every chart needs asking about; or it succeeded and left a
    // proxy unanswered, which `hostAnswered` catches. Both used to end as "the
    // user must have deleted it".
    //
    // Costs nothing on a healthy host: no refusal, nothing unanswered, no read.
    const recovered = await reReadRefusedShapes(context, withOld, refusedResolve);
    // MARKED, not merely swapped. A shape that came back from a collection read
    // is not a null-object proxy at all, so `isNullObject` never populates on it
    // and `isLive` — which reads exactly that — answers false. Substituting the
    // handle without carrying this flag walks the recovered chart straight back
    // into the predicate the re-read exists to get past, and the update goes on
    // failing with the shape sitting in its hand. It did, on the first run of
    // the test below: `recovered: 1 of 1` and a null target in the same trace.
    //
    // The flag is honest rather than a workaround: appearing in its slide's own
    // shape collection is POSITIVE proof the shape exists, and a stronger one
    // than a null-object check, which only ever reports what a by-id lookup
    // thought.
    //
    // Looked up by the ENTRY, not by its shape id: ids repeat across slides, and
    // an id-keyed lookup handed a chart that was never refused — or was refused
    // on its own slide — the proxy of whichever other slide's chart shared its
    // number. See `reReadRefusedShapes`.
    // A parts list another chart on the slide names too is not this chart's to
    // write to or delete — see `partsNamedByAnotherChart`. Asked of the ENTRIES
    // before they are re-wrapped below, because the set is keyed by them.
    const foreign = await partsNamedByAnotherChart(context, withOld);
    const withOldSettled = withOld.map((e) => {
      const again = recovered.get(e);
      const base = foreign.has(e) ? { ...e, parts: [] as PowerPoint.Shape[] } : e;
      return again
        ? { ...base, old: again.shape, reacquired: true, listedParts: foreign.has(e) ? [] : again.parts }
        : { ...base, reacquired: false, listedParts: [] as (PowerPoint.Shape | undefined)[] };
    });

    // A GROUP REFUSED IN THIS BATCH CANNOT BE RE-ASKED IN THIS BATCH. It is
    // recovered by the NEXT one, and the reset at the top of this function is
    // what does it.
    //
    // Three rounds went into a retry here and it never once produced an in-place
    // update. Both routes into the group are closed, for different reasons, and
    // between them there is no third:
    //
    //     the recovered proxy   the `.group.shapes` property answers, and then
    //                           the SYNC throws — round 267, `viaCollection: 1`
    //                           with `got: 0`, in production
    //     a fresh by-id proxy   the LOOKUP is what poisons the sync it joins, so
    //                           asking this way spends the same exception that
    //                           sent us here. The refusal above was a by-id
    //                           refusal; `faults.refuseShapeById` models exactly
    //                           this and the retry read `got: 0` under it too
    //
    // So the archive's sequence stands, and the fourth line is CORRECT rather
    // than wasteful:
    //
    //     resolving the charts' shapes            GeneralException
    //     a by-id lookup refused the whole resolve — re-reading the slides
    //     re-read recovered shapes                asked 1, recovered 1
    //     not updating in place — redrawing       "no readable group members"
    //
    // The shape really did come back; its GROUP did not, and nothing available
    // inside this context can fetch it. The redraw is the right answer.
    //
    // WHAT MADE THE RETRY LOOK ALIVE FOR THREE ROUNDS, because the mistake is
    // easier to repeat than to spot: `got` counted the queued proxies with
    // `filter(Boolean)`, and `queueGroupMembers` returns a PROXY — truthy the
    // instant it is queued, whether or not the host will honour it. The trace
    // read "got", the test asserted `got > 0` under the message "the retry asked
    // nothing", and both were satisfied by the act of asking. A count taken
    // before the sync cannot report what the sync returned.

    // A target whose SHAPE is gone gets the same treatment as one whose slide
    // is gone: nothing to do. Re-rendering it would resurrect a chart the user
    // deleted — an in-place update that inserts is not an update.
    //
    // STILL TRUE, and the re-read above does not weaken it: a shape the host
    // said was gone is still dropped here, and one it would not answer for
    // twice is dropped too. What changed is that silence alone no longer counts
    // as a deletion.
    // Read the live positions off the proxies BEFORE the delete below detaches
    // them; from here on `at` is where each chart actually sits on the slide.
    const alive = withOldSettled
      .filter(({ old, reacquired }) => reacquired || isLive(old))
      .map((e) => {
        // The live position, falling back to the caller's snapshot when the
        // host answered for the shape but not for where it is. The snapshot is
        // stale for a chart the user has since dragged, which costs that chart
        // its drag delta — a chart drawn back at its recorded origin, not a
        // failed update. Losing the whole redraw over an unread number is the
        // worse trade.
        const left = loadedValue(() => e.old.left) ?? e.it.target.left;
        const top = loadedValue(() => e.old.top) ?? e.it.target.top;
        // THE ONE PLACE the stored anchor is believed or mended, so every reader of
        // `it.target.origin` below (the redraw's frame, the in-place corner check,
        // the target handed back) sees the same one. See `withTrueAnchor`.
        return { ...e, it: withTrueAnchor(e.it, e.old, e.wasConfig, e.wasScene), at: { left, top } };
      });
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
    for (const [i, entry] of alive.entries()) {
      // Stop BEFORE this chart's delete, and break rather than throw. Every
      // chart past here is still whole — untouched old shapes, nothing queued —
      // so the cheapest, safest stop in the whole add-in is the one taken at
      // this line. The charts already redrawn keep their new targets; the rest
      // keep their old ones, which is exactly what the return below does for a
      // chart that was never reached.
      if (isStopRequested()) break;
      const { old, parts, listedParts, at } = entry;
      let { it } = entry;
      const frame = frameOriginAt(it.target, at);
      let opts = redrawOptions(it, frame);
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
      const landed = await tryInPlaceUpdate(context, entry, opts, seen);
      if (landed) {
        // Counted, NOT pushed into `rendered`. See `landedInPlace`: pushing it
        // would hand `groupAndTagAll` a chart whose shapes it never drew, and
        // shift every later chart's `placed` index onto another chart's ids.
        if (landed !== it.target) movedInPlace.set(i, landed);
        landedInPlace.add(i);
        continue;
      }
      // The redraw, at the size the person gave the chart if they resized it.
      // `entry.it` too, because the return below reads each chart's config from
      // `alive` and the settle pass writes THAT one back if the tag did not land.
      const kept = keepResizedSize(it, seen);
      if (kept) {
        entry.it = it = kept.it;
        opts = redrawOptions(it, frame);
        keptSize.set(i, kept.size);
      }
      const getSlide: SlideThunk = () => context.presentation.slides.getItemOrNullObject(it.target.slideId);
      // Everything the redraw manages to commit, whether or not it finishes.
      // On the failure path this is the litter to clear; see the catch.
      const drawn: PowerPoint.Shape[] = [];
      let deleted = false;
      // WHAT A REDRAW'S DELETE COSTS, which nothing has ever recorded.
      //
      // A redraw is delete-then-draw and only the draw half is timed (`batch
      // issued`). That gap is why the picture question below cannot be answered:
      // collapsing a chart to a picture must remove its shapes whatever path it
      // takes, so a "picture fast path" could at best save one create and one
      // delete out of ~25 operations — and whether that is 8% or 80% of the cost
      // turns entirely on what a delete costs against a draw. Nobody knows.
      const delStartedAt = Date.now();
      try {
        old.delete();
        // Only the siblings the host CONFIRMED are there. One it would not
        // answer for is left alone: deleting a shape we cannot see risks
        // taking something that is not ours, and the redraw covering a stray
        // is a visible, fixable outcome where a wrong delete is neither.
        //
        // CONFIRMED includes a part the slide's own collection listed, for a
        // chart whose by-id lookups died in a refused sync. Counting only the
        // lookups left the whole of such a chart under every redraw bar its
        // anchor, and the new parts tag names only the new shapes — so the
        // strays were permanent and grew with each refused edit.
        const sibling = confirmedParts(parts, listedParts);
        for (const p of sibling) p.delete();
        const removed = 1 + sibling.length;
        await boundedSync(context, "deleting the chart being replaced");
        // Paired with `batch issued`'s timings, this is the whole cost of a
        // redraw. `removed` is what the host CONFIRMED and took, not what the
        // chart holds — a chart with no parts list removes exactly one shape
        // however many it has, and reading the ms without it would average a
        // one-shape delete together with a twenty-four-shape one.
        trace("draw", "deleted the chart being replaced", {
          ms: Date.now() - delStartedAt,
          removed,
          drawing: estimateOfficeShapes(it.scene),
          slideId: it.target.slideId,
        });
        // Committed gone, so the slide's count owes them back.
        forgetShapesDrawnOn(it.target.slideId, replacedShapeCount(removed, estimateOfficeShapes(it.scene)));
        // The chart this redraw just replaced. THE path that made the probe's id
        // stale: a round tags a chart, redraws it minutes later, and the probe
        // then asks the host about a shape that no longer exists.
        forgetNamedShape([it.target.shapeId]);
        // RECORDED HERE because this is the only place that knows `removed` —
        // the number the host actually confirmed and took, which is the whole
        // point. A chart with no parts list removes exactly one shape however
        // many it has, and that gap is what the reading is looking for.
        if (watching) {
          const c = churn.get(it.target.slideId) ?? { removed: 0, drew: 0, charts: 0, withParts: 0, atRisk: 0 };
          c.removed += removed;
          c.drew += estimateOfficeShapes(it.scene);
          c.charts += 1;
          if (it.target.partIds?.length) c.withParts += 1;
          // THE POPULATION THE QUESTION IS ABOUT. Ungrouped, and with no parts
          // list to delete by — so this update could name only its anchor and
          // the rest of the chart is what might be left behind. `partIds` alone
          // cannot say which is which because a grouped chart has none either.
          //
          // "A GROUP IS NOT AT RISK HOWEVER MANY SHAPES IT HOLDS" was the rest
          // of this sentence, and #586 ended it on 2026-08-19: a subset group
          // holds the majority the host would name and leaves the remainder
          // loose in the chart's own box, out of the parts tag on purpose. Such
          // a chart IS at risk and this line calls it safe.
          //
          // Deliberately not fixed here. The host says `group` for both, so
          // telling them apart costs a member-count load per chart on the update
          // path — and the round file already carries the other half from the
          // draw pass (`partial=N left=i:k`). `poolUpdateShortfalls` does that
          // join and prints the loose shapes beside this count, so the number
          // below is honest as long as it is never read alone. If the subset
          // branch ever starts firing on this host, buy the load.
          //
          // Read from the host's own `type`, defaulting to NOT-at-risk when it
          // could not be read: inventing risk from an unread property would
          // make the instrument cry wolf on a host that simply went quiet.
          // CASE-FOLDED, because `PowerPoint.ShapeType` spells it `group` and a
          // capitalised comparison counts every grouped chart as exposure —
          // which would have made the reading say the whole deck was at risk on
          // a round where nothing was.
          const kind = String(loadedValue(() => (old as unknown as { type?: string }).type) ?? "").toLowerCase();
          // AND IT HAS TO BE ABLE TO LEAVE SOMETHING BEHIND. Without this the
          // count was a false positive in every non-zero reading it has ever
          // produced: all NINE across 69 rounds came from `explode a degraded
          // picture`, always `atRisk=1, charts=1`, and always the same thing —
          // the second update replaces `pictured`, the single picture shape the
          // collapse just made. One shape, deleted by its own id, with nothing
          // behind it. Not `group`, no `partIds`, so it scored.
          //
          // `docs/ROUNDS.md` read those as "three at-risk charts, all with zero
          // growth — three is not five", i.e. three real exposures sampled and
          // found clean. Zero were. A chart that drew one shape cannot strand a
          // second one, so the honest count over this archive is 0 and the
          // stranding question is still waiting for its first sample.
          const couldStrand = estimateOfficeShapes(it.scene) > 1;
          if (kind && kind !== "group" && !it.target.partIds?.length && couldStrand) c.atRisk += 1;
          churn.set(it.target.slideId, c);
        }
        // From here the old chart is committed GONE. Anything that throws below
        // leaves a hole, and the caller has to be told which chart it is.
        deleted = true;
        wrecked.add(i);
        const created = await step("redrawing the chart's shapes", () =>
          renderShapesChunked(context, getSlide, it.scene, opts, undefined, drawn),
        );
        // Only once it landed, or `placed` would point at a chart that isn't
        // in `rendered` and every target after it would come back mismatched.
        placed.set(i, rendered.length);
        rendered.push({ getSlide, created, opts });
      } catch (err) {
        // This chart's old shapes are committed gone and its redraw did not
        // finish, so it is blank and nothing here can undo that. The charts
        // after it can still be saved, which is the whole point of the loop.
        //
        // Wreck EVERY failure, and hand the wrecked error to `onFailed` — not
        // the raw one. Both used to be true only of the first: `wreck` ran
        // inside the `firstFailure === undefined` test, so failures 2..n were
        // never annotated at all, and `onFailed` was passed `err` regardless.
        // A caller doing a deck-wide update is exactly the caller that gets
        // more than one failure, and `wreckageOf` on what it received returned
        // undefined every time — so it could not sweep, and left a half-drawn
        // chart on each stalled slide while reporting them empty. The
        // single-chart path never noticed because it only ever has failure #1.
        const wrecked = wreck(err, deleted, it.target, frame, drawn);
        if (firstFailure === undefined) firstFailure = wrecked;
        trace("draw", "chart update failed mid-batch", { index: i, error: errorText(err) });
        onFailed?.(it, wrecked);
      }
    }
    // Nothing landed AT ALL — no redraw finished and no chart updated in place.
    // That is the single-chart case, and its caller recovers by catching;
    // swallowing it would strand `updateChartResilient` on layer 1 with a chart
    // it just deleted. `landedInPlace` is what stops a partly-successful batch
    // taking this exit: with one item a chart cannot both land in place and
    // fail, so the single-chart contract is untouched.
    if (!rendered.length && !landedInPlace.size && firstFailure !== undefined) throw firstFailure;

    // 4-5. Group, then tag — one sync each, however many charts.
    const tagged = await step("grouping and tagging the redrawn charts", () =>
      groupAndTagAll(
        context,
        // An update redraws every shape, so the same multi-batch staleness that
        // costs a fresh insert its group costs an edit its group too.
        rendered.map((r) => ({ ...r, refreshShapes: r.refreshShapes || needsPreGroupRefresh(r.created, r.opts) })),
      ),
    );

    // 6. Hand back the NEW targets. An update replaces every shape, so the
    //    caller's target is dead as soon as this returns: the pane used to keep
    //    the old one, and its next update resolved a shape id that no longer
    //    existed, was filtered out as "the user deleted this chart", and did
    //    nothing at all — silently. Auto-update died the same way after its
    //    first push. Returning the new target is what lets a caller stay live.
    return alive.map(({ it, at, k }, i) => {
      // The config THIS entry's chart carries, captured here and nowhere else.
      //
      // The settle plan below used to read `items[i]`, and `i` counts `alive`,
      // not `items` — `alive` is what survives the live-slide and live-shape
      // filters. Drop one item and every later pair is off by one, so the
      // settle wrote chart N's POWERCHART_CONFIG onto chart N+1's shape, then
      // returned true, which cleared `lost` and reported the chart fully
      // re-editable. The user opens a good chart, gets someone else's data, and
      // the next Update writes it in. That is precisely what
      // `settleByCollectionRead`'s own header forbids, reached from the far side.
      //
      // Both triggers are ordinary on the web host: the user deletes one chart
      // and runs Same Scale (the `alive` filter drops it), or the host declines
      // to resolve one shape with the 5010 this repo has logged 66 times in a
      // single run.
      planned[i] = it.opts?.tagData;
      // TOUCHED means written: landed in place, or its old shapes are committed
      // gone — `wrecked` holds a redraw that finished as well as one that failed.
      // A chart a Stop came before, or whose redraw failed before the delete
      // committed, is in neither, and its entry below is the target it went in with.
      if (landedInPlace.has(i) || wrecked.has(i)) touchedAs.set(i, k);
      const stayed = movedInPlace.get(i);
      if (stayed) return stayed;
      // Through `placed`, never by position: a chart that failed above is
      // absent from `rendered`, so `tagged` is shorter than `alive` and
      // indexing it directly would hand every chart after the failure the
      // NEXT chart's shape id — an edit target pointing at somebody else's
      // chart, which the next update would then overwrite.
      const ri = placed.get(i);
      const t = ri === undefined ? undefined : tagged[ri]?.target;
      // No id for the new shape. The caller's old target is the only thing left
      // to hand back, and its `shapeId` names the shape THIS CALL DELETED — so
      // it comes back marked spent. Returning it bare was a trap: the pane kept
      // it as the live edit target and printed "Done." in green, and the next
      // push resolved a dead id, was filtered out as "the user deleted this
      // chart", and told them their chart was gone. There is no correct id here
      // — the new one was never read back — so the signal is the fix, not the
      // value.
      //
      // `wrecked` is what keeps this honest. A chart the stop broke out BEFORE
      // still has its shapes and its target; only one whose delete committed has
      // lost them. An existing test caught a version of this that marked both.
      if (!t) {
        const back = targetWithNoTagResult(it.target, { drew: placed.has(i), wrecked: wrecked.has(i) });
        if (back.lost === "no-config") untargeted.add(i);
        return back;
      }
      // The origin this pass actually rendered at, paired with where the tagged
      // shape landed — the same (origin, anchor) contract groupAndTagAll wrote to
      // the tag, so the caller's in-memory target and the on-slide tag agree.
      return {
        slideId: it.target.slideId,
        shapeId: t.id,
        left: t.left,
        top: t.top,
        partIds: ri === undefined ? undefined : tagged[ri]?.partIds,
        origin: { ...frameOriginAt(it.target, at), anchorLeft: t.left, anchorTop: t.top },
        // Redrawn and located, but the config tag did not land — so the chart is
        // on the slide and cannot be re-opened. Same signal the insert path
        // carries, for the same reason.
        ...(ri !== undefined && tagged[ri]?.tagged ? {} : { lost: "no-config" as const }),
        // The size the caller's own copy of the config has to take over, or its
        // next edit is built at the old one. Absent unless the person resized.
        ...(keptSize.has(i) ? { size: keptSize.get(i) } : {}),
      };
    });
  });
  // OUTSIDE THE RUN, so the count is settled: one taken inside would be the
  // context's own stale view of a slide it has just been adding to.
  if (watching && churn.size) {
    const after = await slideShapeCounts([...churn.keys()], true);
    reportOrphanedShapes(countsBefore, after.counts, churn, after.unsettled);
  }

  // Outside the run, for the reason the insert path is: the context that could
  // not write the tag cannot write it now either.
  const untagged = chartsToSettle(updated, planned, untargeted);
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
  const recordNamed = (ts: EditTarget[]): EditTarget[] => {
    for (const t of ts) if (!t.lost) rememberNamedShape(t.slideId, t.shapeId);
    return ts;
  };
  // The per-chart answer is attached to what the settle leaves, not to what the
  // run returned: a settle that lands changes the target it answers with.
  const answer = (ts: EditTarget[]) => withPerItemAnswer(recordNamed(ts), touchedAs, items.length);
  if (!untagged.length) return answer(updated);
  const settledIds = await settleUntaggedCharts(untagged);
  // Per chart, by INDEX: a run where one settle landed and another did not must
  // not report both as re-editable, and the pane reads `lost` per target. Shape
  // id cannot do this job — the charts that most need the settle are exactly
  // the ones with no id to be keyed by.
  return answer(
    updated.map((t, i) => afterSettle(t, { settled: settledIds.has(String(i)), untargeted: untargeted.has(i) })),
  );
}

/**
 * What a target is worth once the settle has had its turn.
 *
 * A settle that lands puts the config back on the slide, so the chart IS
 * re-editable again and `no-config` should go. That is what this did — and it
 * stripped the marker without asking whether the target it was clearing still
 * NAMED anything.
 *
 * For a chart whose new shapes were never read back, `shapeId` names the shape
 * THIS call deleted; `untargeted` is the set of exactly those. Handing one back
 * bare is the trap the update path already documents twenty lines up: the pane
 * keeps it as the live edit target and prints "Done." in green, and the next
 * push resolves a dead id, is filtered out as "the user deleted this chart",
 * and tells them their chart is gone. The settle succeeding made that WORSE,
 * because it is the one path that cleared the marker protecting against it.
 *
 * `unknown-shape` is the honest answer and the pane already says the right
 * thing for it — "PowerPoint would not say where the new chart landed … click
 * the chart and press Edit it to carry on" — which is now true rather than
 * pessimistic: the config did land, so clicking the chart works.
 */
export function afterSettle(t: EditTarget, o: { settled: boolean; untargeted: boolean }): EditTarget {
  if (t.lost !== "no-config" || !o.settled) return t;
  if (o.untargeted) return { ...t, lost: "unknown-shape" };
  const { lost: _lost, ...ok } = t;
  return ok;
}

/**
 * Append one agenda slide per chapter, each highlighting its own chapter
 * (think-cell's agenda). Slides land at the END of the deck: PowerPointApi's
 * slides.add has no insert-at-position (AddSlideOptions.index is preview-only),
 * and repositioning needs Slide.index (1.8) — so for now they stay appended, the
 * same as the demo deck. Requires PowerPointApi 1.3 (slides.add).
 */
export async function insertAgendaSlides(scenes: Scene[]): Promise<void> {
  await ppRun(async (context) => {
    const layout = await blankLayoutTarget(context);
    const slideThunks = await addSlides(context, scenes.length, layout);
    // Batched like every other render: a slide's worth of shapes in one sync is
    // what the host refuses. Off-screen slides tolerate more than the live
    // canvas does, but "more" is not a number worth betting on twice.
    for (let i = 0; i < scenes.length; i++) {
      // `addSlides` hands back a thunk only for an add that LANDED — its own
      // `Array.from({ length: actual })` is deliberately short of `count`,
      // because PowerPoint on the web drops `slides.add()` under load (this
      // file records a deck growing by 10 slides for 20 issued adds). Unchecked,
      // the first missing thunk dies inside the batch loop as "getSlide is not a
      // function": a TypeError from renderer internals, for a condition
      // `addSlides` diagnosed precisely one frame earlier and already logged.
      //
      // `addAndRenderItem` carries this guard with ten lines explaining it. The
      // fix was never swept to this caller, so an agenda insert of N chapters
      // landed some slides and reported "Failed: getSlide is not a function"
      // instead of the host reason.
      if (!slideThunks[i]) {
        throw new Error(
          `PowerPoint added ${slideThunks.length} of ${scenes.length} agenda slides — the host dropped the rest and every retry.`,
        );
      }
      await renderShapesChunked(context, slideThunks[i], scenes[i], {
        left: 0,
        top: 0,
        group: false,
        tagData: undefined,
        // Same off-screen slide, same larger batch as the demo deck.
        shapesPerSync: SHAPES_PER_SYNC_OFFSCREEN,
      });
    }
  });
}

/**
 * A chart above this many native shapes goes in as a picture instead: on
 * PowerPoint web it may not finish inside the batch timeout, and trying it both
 * wastes ~45s and — the original claim — "loads the host toward the 'we ran
 * into a problem' crash". The densest charts (a filled area is one line per
 * edge) run 100-200 shapes; the rest are well under.
 *
 * WAS 90, RAISED TO 105 ON 2026-09-06, ON THE FIRST EVIDENCE THAT EVER BORE ON
 * IT. The number had never been derived from anything — BACKLOG item 3 said
 * "do not raise the number on current evidence", and there was none either way.
 * There is now, and it is specific rather than general.
 *
 * `a big chart on a slide of its own` draws a WAFFLE at 320x220, which is ~103
 * shapes — above the old budget, reached through `bypassBudget`. Split on the
 * two-master fix (`6dfaa4b`):
 *
 *     era     rounds   103-shape draws   that scenario's verdict
 *     PRE        352                35          2 ok / 10 failed
 *     post        35                69         34 ok /  1 failed
 *
 * Same chart, same shape count, opposite outcome. What changed was the SLIDE
 * ADD, not the density. Of the post-fix draws 35 queued every shape they meant
 * to; the 34 that stopped short are `stop a run mid-draw` doing what its name
 * says. So the crash rationale is FALSIFIED at 103 shapes, and the evidence is
 * for the exact chart kind the raise admits rather than for a size in general.
 *
 * WHY 105 AND NOT MORE. At their sample sizes the kinds above the old budget
 * are waffle 103, sunburst 101, area 111, tilemap 122. 105 admits the two that
 * sit at or below the measured point and keeps a clear margin under the two
 * that do not. Area and tilemap have NEVER been drawn as shapes on a host, and
 * neither has the violin at the 253 this comment's ancestor quoted. Those are
 * what the gate is still for.
 *
 * Sunburst at 101 comes in on shape count without a draw of its own — two below
 * the measured waffle, and this project's own kind-cost experiment puts the
 * spread between four geometries at 1.27x per shape, not orders of magnitude.
 * That is the one part of this raise resting on inference rather than a round.
 *
 * WHAT IT ACTUALLY CHANGES FOR A USER, tabulated rather than asserted — shapes
 * per kind at three frames, with the newly-admitted ones marked:
 *
 *     kind        320x220   480x300   640x400
 *     waffle          103*      103*      103*     (a 10x10 grid: flat)
 *     sunburst         96*      101*      111
 *     violin           67        79        94*
 *     tilemap         111       122       122      still gated
 *     area             84       111       150      still gated above 320pt
 *
 * At the DEFAULT 480x300 the raise turns waffle and sunburst from a picture
 * into native, re-editable shapes; violin joins them at 640x400. Tile map and
 * area stay gated, which is the point.
 *
 * AND EVERY KIND THE RAISE ADMITS IS AT OR BELOW THE 103 THAT WAS MEASURED —
 * 94, 96, 101, 103. The window is (90, 105] but nothing this renderer produces
 * lands in 104-105, so the raise never admits a chart denser than the one with
 * 35 completed draws behind it. That is the strongest thing that can be said
 * for it, and it is why 105 rather than a rounder number.
 *
 * IT CHANGES NOTHING ON THE DEMO PATH. Checked rather than assumed: no item in
 * `demoItems()` exceeds 90 shapes at its own frame, so the demo deck was never
 * gated and is not un-gated now. The gate fires on the USER's insert, which is
 * what the table above is about.
 *
 * AND THE UNIT IS RIGHT EVEN THOUGH THE NUMBER WAS NOT. Microsoft's resource
 * limits "apply to add-ins running in Office clients on Windows and Mac, but
 * not on mobile apps or in a browser", and `untrack()` — its named remedy for
 * "large batch operations may generate a lot of proxy objects" — does not exist
 * in the PowerPoint API at all (Word declares it 174 times, OneNote 35, Excel
 * 3, PowerPoint 0; measured here as `untrack-available-on-shape = no`, stable,
 * 383 rounds). With no resource budget, no untrack and no published ceiling,
 * the only quantity an add-in controls is how many shapes it sends. Time is an
 * output of the host's mood; a shape count is an input this code chooses, which
 * is why item 3's "re-express it as a time estimate" was answered no.
 */
export const DEMO_SHAPE_BUDGET = 105;

/**
 * How long a demo item that gave up on a call waits to hear how that call
 * ended, before moving on.
 *
 * Deliberately short next to the 45s deadline that preceded it. This is not an
 * attempt to outlast the host — observed late answers arrive minutes after the
 * timeout, and no per-item wait can catch those without stalling the whole
 * deck. It catches the ones already in flight; the rest are reported by the
 * `a call we gave up on finally answered` trace whenever they land.
 */
const LATE_ANSWER_WAIT_MS = 3_000;

/**
 * Should this chart go on as a picture even though nobody asked?
 *
 * Yes on exactly one host, for exactly one reason. PowerPoint on the web has
 * no resource limits — Microsoft's CPU/memory/crash-tolerance ceilings are
 * scoped to Windows and Mac and explicitly not to a browser — so nothing
 * throttles an add-in that asks too much: the tab dies. The densest chart
 * kinds are far past what it will take as shapes (violin 253, area 176, tile
 * map 122, waffle 103), and `DEMO_SHAPE_BUDGET` is the number this renderer
 * has always used to call a chart too dense for this host. It used to skip
 * those and stamp a placeholder. A picture is strictly better than nothing —
 * it carries the config tag, so the chart stays re-editable, and Explode
 * turns it back on a host that can take it.
 *
 * Pure and exported so the rule can be tested without a DOM, a canvas or a
 * host — the three things that make the pane's own paths awkward to pin down.
 */
export function wantsAutoPicture(
  shapes: number,
  opts: { web: boolean; canPicture: boolean; alreadyPicture: boolean; budget?: number },
): boolean {
  if (opts.alreadyPicture || !opts.web || !opts.canPicture) return false;
  return shapes > (opts.budget ?? DEMO_SHAPE_BUDGET);
}

/**
 * Draw a bold red banner ACROSS THE TOP of a slide so an incomplete one is
 * unmistakable — a half-rendered chart looks almost right, which is the trap.
 *
 * Deliberately a top strip, not a slab over the middle: a stamp that lands on a
 * real chart (a mis-targeted skip once landed on the butterfly) must not destroy
 * it, and a partial chart under a failed render should still be legible beneath
 * the banner. Best-effort styling: a host that lacks a property skips it, the
 * text still lands.
 */
async function stampSlide(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  title: string,
  detail: string,
): Promise<void> {
  const box = (
    getSlide().shapes as unknown as {
      addTextBox(text: string, box: { left: number; top: number; width: number; height: number }): PowerPoint.Shape;
    }
  ).addTextBox(`${title} — ${detail}`, { left: 24, top: 12, width: 912, height: 46 });
  box.name = NOT_COMPLETE_NAME;
  try {
    box.fill.setSolidColor("#c0392b");
    const font = (box.textFrame.textRange as unknown as { font: Record<string, unknown> }).font;
    font.color = "#ffffff";
    font.bold = true;
    font.size = 18;
    const para = (box.textFrame.textRange as unknown as { paragraphFormat: Record<string, unknown> }).paragraphFormat;
    para.horizontalAlignment = "Center";
  } catch {
    /* a styling property the host lacks — the banner text is what matters */
  }
  await context.sync();
}

/** Stamp the LAST slide from a FRESH context — used after a render poisoned its own. */
async function stampLastSlide(title: string, detail: string, ownedFrom = 0): Promise<void> {
  await ppRun(async (context) => {
    const count = context.presentation.slides.getCount();
    await context.sync();
    // "The last slide" is only OUR slide when this item's add actually landed.
    // When the host swallowed it, the last slide belongs to whoever went
    // before — and branding it NOT COMPLETE defaces a chart that is fine. A
    // real run did exactly that: a results page whose add vanished stamped the
    // KPI tile slide, which had rendered perfectly.
    if (count.value < 1 || count.value <= ownedFrom) return;
    await stampSlide(context, () => context.presentation.slides.getItemAt(count.value - 1), title, detail);
  });
}

/**
 * Testing aid: append one slide per item and render its chart, tagged so each
 * stays re-editable. Returns the indices of any items that were NOT drawn as a
 * real chart — skipped as too dense, or failed mid-render — the caller names
 * them so the user knows what to retry on its own. Every such slide is left with
 * a "NOT COMPLETE" stamp so a placeholder is never mistaken for a real chart.
 *
 * ONE `PowerPoint.run` per slide, for two reasons learned on the real host:
 * - Isolation. A chart the host cannot finish (a dense area chart is ~200 native
 *   shapes, since a filled outline is one line per edge) fails ALONE and is
 *   reported, rather than aborting the whole deck. A timed-out sync leaves its
 *   context unusable, so recovery HAS to be a fresh context — i.e. the next slide.
 * - Weight. A chunk of four dense charts piled 400-500 shapes into one context;
 *   one chart per context keeps each run light, which the host tolerates better.
 *
 * Off-screen slides, so the extra round-trips are cheap next to reliability. The
 * per-slide sync ORDER still holds (shapes commit before grouping), so a host
 * lacking grouping never rolls back the chart. Requires PowerPointApi 1.3.
 */
/** One item's outcome from a demo-deck insert — the raw material for self-check. */
export interface DemoResult {
  /** Chart shapes actually drawn (0 when skipped as too dense, or failed early). */
  created: number;
  status: "rendered" | "skipped" | "failed";
  /** Wall-clock time for this slide, ms. A value nearing BATCH_TIMEOUT_MS (45s) is
   *  a near-miss stall — the host was one hair from losing it. */
  ms: number;
  /**
   * This item gave up on a call — a deadline fired inside it. Knowable the
   * instant the item ends, and the reason this field exists separately from
   * `lateOutcome`: which item stalled is worth reading even when the host has
   * not yet said how the stall ended.
   */
  abandoned?: boolean;
  /**
   * How the abandoned sync eventually resolved, when it resolved soon enough
   * to be paired with the item that abandoned it — success, or a real RichApi
   * error. Only ever set on an `abandoned` item.
   *
   * Empty on an `abandoned` item means "the host has not answered yet", not
   * "nothing was outstanding": observed answers arrive minutes after the
   * timeout, and a run cannot wait that long between items. Those land in the
   * `a call we gave up on finally answered` trace and in the pane's late-sync
   * note instead.
   */
  lateOutcome?: string;
  /**
   * The shapes made it onto one native PowerPoint group — the state that makes
   * a chart re-editable, drags-as-one, and lands its POWERCHART_CONFIG tag.
   * False on: hosts without PowerPointApi 1.8 (grouping unsupported),
   * single-shape items (nothing to group), addGroup rejected by the host, or a
   * late-settled render where the group sync never got the chance to run.
   */
  grouped?: boolean;
  /**
   * The `POWERCHART_CONFIG` tag was written AND its sync committed — i.e. what
   * this run believes it left on the slide.
   *
   * Recorded because the settled readback's answer to the same question has
   * been observed to be WRONG. A real 38-slide run reported 20 tagged charts
   * where the produced .pptx provably carried 31, and establishing that took
   * unzipping the file. Intent and observation in the same log make that a
   * diff instead of an investigation: `tagged` true here with `tagged` false
   * in the snapshot is a readback fault, the other way round is a lost write.
   */
  tagged?: boolean;
  /**
   * Slide-adds this item actually issued: 1 normally, 2 when it made a second
   * attempt. Recorded rather than inferred from `retried`/`status`, because the
   * two do not imply each other: a too-dense item whose stamp sync is refused
   * ends "failed" having issued only ONE add (there is nothing to re-render, so
   * it never retries), and inferring a second one from the status reported a
   * slide as lost that the host had in fact kept. See `DemoReport.addsIssued`.
   */
  attempts: number;
}

/** A demo-deck insert's self-verification report. */
export interface DemoReport {
  /**
   * This run's identity — the same token written into every slot tag.
   *
   * Without it a run's report and the .pptx it produced can only be joined by
   * guessing, and a deck routinely holds slides from more than one run: the
   * file that settled the last diagnosis carried 30 slides from the run being
   * read and one from a different one. The token turns that join into a
   * lookup, and the stray into a labelled stray.
   */
  run: string;
  results: DemoResult[];
  /** How much the deck ACTUALLY grew (settled getCount, after − before). */
  slidesAdded: number;
  /**
   * How many slide-adds the run ISSUED: the sum of every item's `attempts` (one
   * per item, plus one more for each that made a second attempt — see
   * `DemoResult.attempts` for why this is counted, not inferred). Comparing this to
   * `slidesAdded` — NOT `results.length` — is what un-masks a lost slide: a
   * retry/fail leaves a stray that inflates `slidesAdded`, so measuring loss
   * against `results.length` reads 0 during real corruption when a stray happens
   * to cancel a lost slide. `addsIssued − slidesAdded` counts adds that did not
   * land (a stray that landed cancels; a swallowed/lost add does not).
   */
  addsIssued: number;
  /**
   * How many of THIS run's `slides.add()` calls `addSlides` itself confirmed
   * missing at a settled, fresh-context readback — even after its one retry
   * round (see `addSlides`, module-scope `lastAddsLost`). A DIFFERENT metric
   * from `addsIssued − slidesAdded`: that pair reads overall deck-growth
   * shortfall for the whole run (a stray from an unrelated retry/fail can
   * cancel a lost slide out of it), while this one is a direct, per-add
   * confirmed-vs-verified deficit — 0 whenever every add either landed or was
   * recovered by the retry.
   */
  addsLostAtCommit: number;
  /**
   * 1-based deck positions of ADDED slides that read back with ZERO shapes — the
   * host committed the slide but its content detached (a silent partial a visual
   * scan misses). Each candidate 0 is re-read once after a short backoff (a
   * struggling host reports transient zeros for hundreds of ms after commit),
   * then recorded only if it re-reads as 0. Honest limits: it cannot see a chart
   * grouped onto ONE shape that lost children, a MERGE of two items onto one
   * slide (that slide isn't blank), or a paint-only blank (office-js#2699 —
   * shapes exist, getCount > 0).
   */
  blankSlides: number[];
  /**
   * Named blanks — same slides as `blankSlides`, enriched with the item title
   * carried on the slot tag (see `DEMO_SLOT_TAG`). A slide without a slot tag
   * (host lacks PowerPointApi 1.3, or the tag itself was lost) appears here
   * with `title: null` — position-only, same as before.
   */
  blankItems: { position: number; title: string | null }[];
  /** False if the blank readback faulted mid-pass — so an empty `blankSlides` is
   *  not mistaken for "no blanks" when it really means "not fully measured". */
  blanksRead: boolean;
  /**
   * The end-of-run repair: what the deck actually held once the host settled,
   * and what was fixed. Present only when the caller asked for it
   * (`runOpts.reconcile`). Its verdicts, not `results`, are the honest answer
   * to "what did this run produce" — `results` is written while the host is
   * still catching up and has been observed calling a chart failed that in
   * fact landed twice.
   */
  reconcile?: ReconcileOutcome;
  /**
   * Item index at which the run stopped drawing shapes and started inserting
   * pictures, with the observation that triggered it. Undefined when the host
   * kept up all the way — which is the normal case everywhere but the web.
   */
  degradedAt?: number;
  degradeReason?: string;
  /** Wall-clock time for the whole run, ms — the headline regression metric. */
  totalMs: number;
}

/** The blank-layout id, resolved lazily on the first slide's context and reused. */
interface LayoutRef {
  /**
   * The layout AND its master, together, because sending a layout without the
   * master it came from is a documented error on any deck with more than one.
   * See `blankLayoutTarget`.
   */
  target?: { layoutId: string; slideMasterId: string };
  resolved: boolean;
}

/**
 * Add one slide in a FRESH context and either render the item onto it, or — when
 * the scene is too dense for the web host — stamp a placeholder instead of
 * attempting it (which would burn the timeout and push the host toward a crash).
 * Returns the shapes drawn (0 when stamped). Throws on a host stall; the caller
 * decides whether to retry. A fresh context per call is what makes a retry safe —
 * the failed attempt's context is already discarded.
 */
/**
 * Outcome of one `addAndRenderItem` attempt — the shape count actually drawn,
 * and whether the addGroup landed. The demo self-check surfaces "N landed
 * ungrouped" so a chart that isn't re-editable doesn't silently pass for one
 * that is.
 */
interface AddAndRenderOutcome {
  created: number;
  grouped: boolean;
  /** The config tag was written and its sync committed — see DemoResult.tagged. */
  tagged: boolean;
}

async function addAndRenderItem(
  item: { scene: Scene; tagData?: string; slotTag?: string; pictureBase64?: string },
  tooDense: boolean,
  shapeCount: number,
  layout: LayoutRef,
): Promise<AddAndRenderOutcome> {
  let created = 0;
  let grouped = false;
  let tagged = false;
  await ppRun(async (context) => {
    if (!layout.resolved) {
      layout.target = await blankLayoutTarget(context);
      layout.resolved = true;
    }
    const [getSlide] = await addSlides(context, 1, layout.target);
    // No slide came back. `addSlides` is documented to hand out thunks only for
    // the adds that actually LANDED, so this is its contract working: every
    // add and every retry round was dropped by the host.
    //
    // Unchecked, the destructure above binds `undefined` and the next line to
    // touch it dies with "getSlide is not a function" — a TypeError from
    // renderer internals, thrown for a condition the run diagnoses precisely
    // one frame earlier and already knows how to report. That message reached
    // the user (and the run's own failure record) in place of the host's, on
    // the one path where knowing the host lost a slide is the whole story.
    //
    // Fail with the real reason instead. Everything above this call is
    // per-item recoverable: `runDemoDeck` records the item as failed and moves
    // on, and a run that loses EVERY item still rethrows as before.
    if (!getSlide) {
      throw new Error("PowerPoint did not add a slide for this chart — the host dropped the add and every retry.");
    }
    // Slot tag first, so identity survives even a render that later stalls —
    // the blank readback can then name the missing chart, not just its position.
    // Best-effort: a host without Slide.tags (pre-1.3) silently skips.
    if (item.slotTag && supports("1.3")) {
      try {
        (getSlide().tags as unknown as { add(k: string, v: string): unknown }).add(DEMO_SLOT_TAG, item.slotTag);
      } catch {
        /* no slide tags on this host — position-only identity, as before */
      }
    }
    if (tooDense) {
      // Leave a stamped placeholder so the slide count and order still line up.
      await stampSlide(
        context,
        getSlide,
        "NOT COMPLETE",
        `Too dense for this host — ${shapeCount} shapes, not rendered`,
      );
      return;
    }
    const opts: InsertOptions = {
      left: 60,
      top: 90,
      group: true,
      tagData: item.tagData,
      altText: item.scene.desc,
      altTitle: item.scene.title,
      // Set once the run has decided to stop drawing shapes — one picture per
      // slide instead of forty shapes. See `pictureFor` on insertDemoDeck.
      pictureBase64: item.pictureBase64,
      // Off-screen — the host tolerates far larger batches than the live canvas.
      shapesPerSync: SHAPES_PER_SYNC_OFFSCREEN,
    };
    const drawn = await renderShapesChunked(context, getSlide, item.scene, opts);
    created = drawn.length;
    // Shapes are committed by now, so grouping cannot roll them back. Ask
    // groupAndTagAll to re-fetch the shape collection before addGroup — the
    // proxies in `drawn` came from earlier syncs and the web host will silently
    // drop addGroup(theseStaleProxies), leaving the chart loose and untagged.
    // A demo slide is blank at start, so the last N shapes ARE the chart's.
    // Refresh only when the render spanned more than one batch: a single-batch
    // chart's proxies are still in their sync's window at group time, so the
    // reload sync adds no safety and just costs a round-trip. Multi-batch
    // charts are the ones the web host tripped on — every ungrouped chart in
    // the real run had more shapes than its own batch could carry. "Its own",
    // because this sentence used to say `>SHAPES_PER_SYNC` and mean the live
    // canvas's ten while the draw below it used forty; see the note on
    // `needsRefresh`.
    // …or when the item is a single degraded picture. Its one proxy is created
    // in one sync and tagged in another, and the web host rejected exactly that
    // — `InvalidParam passed to GetItem(id)`, code 5010, 28 times in one run,
    // which is where that run's missing config tags went. The original
    // condition only considered multi-batch charts because grouping was the
    // only consumer at the time; tagging crosses the same boundary.
    //
    // Asked with the batch size this draw ACTUALLY used, which is what
    // `spansBatches` is for and what the other two callers already do. This one
    // hand-rolled the comparison against `SHAPES_PER_SYNC` — the LIVE canvas's
    // 10 — while drawing at `SHAPES_PER_SYNC_OFFSCREEN`'s 40. So every chart of
    // 11 to 40 shapes drew in ONE batch, with every proxy still inside its own
    // sync's window, and was then told to go and re-read the collection anyway.
    //
    // That is not a harmless extra round trip on this host. The web host does
    // not list the shapes a run has just added, so the re-read comes back
    // empty — and `chooseGroupMembers` reads an EMPTY answer to a refresh it
    // asked for as "group nothing", where not asking would have grouped the
    // perfectly good created proxies. The chart loses its group, and with it
    // the shape id the settle needs to write the config tag through: round 8's
    // finding is that the settle rescues the charts grouping survived for.
    //
    // NOT YET EXERCISED ON A REAL HOST, and nobody may credit it until it is.
    // This branch only differs from the old hand-rolled comparison for a chart
    // of 11 to 40 shapes drawn at `SHAPES_PER_SYNC_OFFSCREEN`, i.e. the deck
    // path. Round 12 (`3223293`) was the first round on a build carrying the
    // fix and every draw in it went down the LIVE path at `total:24` in batches
    // of 10 — so `spansBatches` answered true throughout, exactly as the old
    // code did, and the round says nothing about the change either way. The
    // round did come back without the empty-re-read chain, and that is NOT
    // evidence: this host produces that chain intermittently and the fix was
    // never reached. What would settle it is a round that inserts a demo deck
    // the shape-by-shape way, where charts of 11-40 shapes exist.
    //
    // SETTLED ON A REAL HOST NOW, and the answer was that the condition here was
    // still too narrow. Archive-wide, a chart that spanned batches grouped 353
    // times out of 452 and one that fitted in a single batch 49 out of 214; on
    // builds carrying the settled retry the multi arm is 10 of 10. The gate, not the
    // host, was the difference. `needsPreGroupRefresh` widens it to any chart
    // that will be grouped, and keeps `spansBatches` in the OR for the
    // ungroupable-but-stale case this branch was originally written for.
    const needsRefresh = needsPreGroupRefresh(drawn, opts, !!item.pictureBase64);
    const [result] = await groupAndTagAll(context, [{ getSlide, created: drawn, opts, refreshShapes: needsRefresh }]);
    grouped = !!result?.grouped;
    tagged = !!result?.tagged;
  });
  return { created, grouped, tagged };
}

/** One slide a demo run should produce. */
export interface DemoItem {
  scene: Scene;
  tagData?: string;
  title?: string;
  /**
   * Skip the DEMO_SHAPE_BUDGET too-dense check for this item. The budget
   * exists to bail on charts whose wedge/polygon flood times out the web
   * host; text-only scenes (title, contents, results) are much cheaper per
   * shape and should always be attempted, even when the row count pushes
   * them past 90. Without this, the run's own results slide is the first
   * casualty of a failure-heavy run — it's over budget precisely BECAUSE
   * there were failures to record.
   */
  bypassBudget?: boolean;
}

/** How a demo run should behave when the host starts struggling. */
export interface DemoRunOptions {
  /**
   * Read the deck back when the run finishes and repair what the host got
   * wrong — see `reconcileDeck`. Opt-in, because the results-slide inserts
   * at the end of a run are themselves `insertDemoDeck` calls and must not
   * each trigger a deck-wide sweep.
   */
  reconcile?: boolean;
  /**
   * A picture of item `i`, for when the run gives up on drawing shapes.
   *
   * Rasterizing needs a canvas, which lives in the pane, not here — so the
   * caller supplies it and this module decides WHEN to ask. Omit it and the
   * run never degrades; it just draws shapes until it cannot.
   */
  pictureFor?: (index: number) => Promise<string | undefined>;
  /**
   * Shapes this run may draw before it stops drawing them.
   *
   * The number exists because PowerPoint on the web has no resource limits
   * at all: Microsoft's documented ceilings (CPU, memory, four-crashes,
   * five-seconds-unresponsive) are scoped to Windows and Mac and explicitly
   * NOT to a browser, so nothing throttles a runaway add-in there — the tab
   * simply dies, taking the user's session with it. Twice now.
   *
   * Every 12-item run in this project's history (~400 shapes) survived;
   * every 37-item one (~1850) crashed the client. There is no published
   * number to look up, so this is our own, measured with margin — the same
   * basis as SHAPES_PER_SYNC.
   */
  shapeBudget?: number;
  /**
   * This run's identity, written into every slot tag. Defaults to a fresh
   * one; supplied only by tests that need a predictable tag.
   */
  runId?: string;
}

export async function insertDemoDeck(
  items: DemoItem[],
  onProgress?: (done: number, total: number) => void,
  runOpts: DemoRunOptions = {},
): Promise<DemoReport> {
  // Reset the module-scope lost-adds counter at the start of every run, so
  // `addsLostAtCommit` below reports only THIS run's confirmed losses, not a
  // stale accumulation from an earlier insertDemoDeck call.
  resetAddsLost();
  // Stamped into every slot tag this run writes, so the settled repair pass at
  // the end can tell this run's slides from an earlier run's sitting in the
  // same deck — see `SlideSnapshot.run`.
  const runId = runOpts.runId ?? newRunId();
  // Own the host calls this run makes, so a late answer from somebody else's
  // stalled call cannot be read as this host drowning — see lastLateSyncOwner.
  // Restored rather than nulled: nothing else sets it today, but a run that
  // stomped an outer owner would recreate the very bug this fixes.
  const leaveRun = enterActiveRun(runId);
  try {
    return await runDemoDeck(items, onProgress, runOpts, runId);
  } finally {
    leaveRun();
  }
}

/** The run itself. Split out only so the active run has a scope to be restored in. */
async function runDemoDeck(
  items: DemoItem[],
  onProgress: ((done: number, total: number) => void) | undefined,
  runOpts: DemoRunOptions,
  runId: string,
): Promise<DemoReport> {
  const results: DemoResult[] = [];
  let lastError: unknown;
  const layout: LayoutRef = { resolved: false };
  // Bracket the run with a settled slide count, so a regression run can prove the
  // deck grew by exactly one slide per item — the lost-slide check.
  const before = await slideCount();
  const runStart = Date.now();
  // Index of the first item drawn as a picture instead of shapes, and why.
  // Undefined while the run is still healthy.
  let degradedAt: number | undefined;
  let degradeReason: string | undefined;
  let shapesDrawn = 0;
  let lostAdsSeen = 0;
  for (let i = 0; i < items.length; i++) {
    // Stop between items. A deck run is the longest thing this add-in does —
    // the one that made a cancel worth having — and an item boundary is where
    // stopping costs nothing: every slide so far is complete, grouped and
    // tagged, and the next one has not been added. The run then reports what it
    // landed, exactly as it does for any other early end, so the reconcile pass
    // still sees a truthful deck.
    if (isStopRequested()) {
      trace("draw", "deck run stopped by the user", { done: i, of: items.length });
      break;
    }
    const shapeCount = estimateOfficeShapes(items[i].scene);
    // Once the run has degraded, every remaining item goes on as a picture:
    // ONE shape, whatever the chart's native count. Asked for first, because
    // whether we have a picture is what decides the density question below.
    const degradedPicture = degradedAt !== undefined ? await runOpts.pictureFor?.(i).catch(() => undefined) : undefined;
    // The budget exists to stop a wedge/polygon flood timing the host out. A
    // picture is not a flood — it is one shape — so a run that has already
    // degraded must not still be skipping its densest charts.
    //
    // It did. A real 38-item run degraded at item 2 and then skipped and
    // stamped Area (176), Tile map (122), Waffle (103), Sunburst (101),
    // Violin (253) and Smoothed line (101): six charts drawn as nothing,
    // while the other thirty went on as one-shape pictures in ~1s each.
    // Those six are precisely the charts picture mode exists for, and they
    // were the six it refused.
    const tooDense = !items[i].bypassBudget && !degradedPicture && shapeCount > DEMO_SHAPE_BUDGET;
    let created = 0;
    let grouped = false;
    let tagged = false;
    let status: DemoResult["status"] = tooDense ? "skipped" : "rendered";
    // One add per item. There used to be a second — a retry, issued when the
    // first attempt's readback came back short — and it is where every
    // duplicate slide in this project came from: the readback ran while the
    // host was still committing, so "short" was routinely wrong and the retry
    // drew the same chart again on a new slide. The settled reconcile pass at
    // the end sees what actually landed and repairs it, which is the same job
    // done with evidence instead of a guess.
    const attempts = 1;
    const lateSeqBefore = lastLateSyncSeq;
    // Did THIS item give up on a call? The only thing about a late sync that is
    // knowable the moment an item ends — see the `abandoned` field.
    const deadlinesBefore = deadlinesFired;
    const t0 = Date.now();
    // Slot tag: JSON envelope with the deck-position index and the item title,
    // written at creation so the reconcile pass can pair a slide back to the
    // item it was drawn for however the deck ends up ordered.
    const slotTag = JSON.stringify({ i, title: items[i].title ?? null, run: runId });
    // The chart stays re-editable — the config tag rides on the picture
    // exactly as it does on a group — and "Explode to native shapes" turns it
    // back when the host is willing.
    const itemWithTag = { ...items[i], slotTag, pictureBase64: degradedPicture };
    try {
      // Which item of how many, on every line this draw writes. The grouping
      // pass already reports a meaningful `index` because it sees the whole
      // batch at once; the draw batches never did, so a deck run's log had to
      // be read by adjacency.
      ({ created, grouped, tagged } = await traceAbout({ item: `${i + 1}/${items.length}` }, () =>
        addAndRenderItem(itemWithTag, tooDense, shapeCount, layout),
      ));
    } catch (err) {
      // Do NOT infer from here what landed. A throw means the sync we were
      // waiting on gave up, not that the host discarded the work: the commits
      // observed on PowerPoint web arrive minutes after the timeout that
      // abandoned them. Record the failure, leave the slide alone, and let the
      // settled pass decide — it is the only reader that sees the end state.
      lastError = err;
      status = "failed";
      // `before` is the deck size when the run started: any slide past it was
      // added by THIS run, so stamping one cannot deface a slide the user
      // already had. An item whose add was swallowed stamps nothing.
      await stampLastSlide("NOT COMPLETE", "PowerPoint stopped responding while drawing this chart", before).catch(
        () => {},
      );
    }
    // Read before anything is awaited below: a wait for a late answer must not
    // be charged to the item as drawing time.
    const ms = Date.now() - t0;
    const abandoned = deadlinesFired !== deadlinesBefore;
    // An abandoned call reports its outcome when the host finally answers,
    // which is by definition AFTER the deadline that gave up on it. Reading
    // `lastLateSync` straight through, as this line did, therefore answered
    // whatever the clock happened to allow: the outcome of THIS item's stall if
    // the catch path ran long enough for it to land, and otherwise an EARLIER
    // item's outcome settling during this one — or a call from outside the run
    // entirely, which is the same bug `lastLateSyncOwner` fixed one level up,
    // at run granularity, and which is what the foreign-stall test caught here.
    //
    // So: give the settle a bounded chance to land, and gate on whether this
    // item abandoned anything at all. Only a stalled item waits, and it has
    // already spent BATCH_TIMEOUT_MS, next to which this is noise.
    //
    // The host often answers minutes late — far past any wait a run can afford
    // — so an empty `lateOutcome` on an `abandoned` item means "not yet", not
    // "never". The `a call we gave up on finally answered` trace and the pane's
    // late-sync note carry those, whenever they arrive.
    if (abandoned) await waitForLateSync(LATE_ANSWER_WAIT_MS);
    const lateOutcome = abandoned && lastLateSync && lastLateSyncSeq !== lateSeqBefore ? lastLateSync : undefined;
    // Is the host still keeping up? We cannot catch the crash itself — the tab
    // dies, there is no rejected promise to handle — so watch what precedes
    // it. In this project's runs the precursors are loud: healthy items land
    // in 2-9 seconds, sick ones take 65-125, and the run that killed the
    // client managed two slides in 458. Any one of these means stop drawing
    // shapes; a finished deck of pictures beats a dead session.
    shapesDrawn += created;
    if (degradedAt === undefined && runOpts.pictureFor) {
      const why =
        ms > SICK_ITEM_MS
          ? `an item took ${Math.round(ms / 1000)}s`
          : lastAddsLost > lostAdsSeen
            ? "the host lost a slide"
            : // …and only for a call THIS run issued. See lastLateSyncOwner.
              lastLateSyncSeq !== lateSeqBefore && lastLateSyncOwner === runId
              ? "the host answered after we gave up waiting"
              : shapesDrawn > (runOpts.shapeBudget ?? Infinity)
                ? `${shapesDrawn} shapes drawn`
                : undefined;
      if (why) {
        degradedAt = i + 1;
        degradeReason = why;
        console.warn(`SSF Charts: drawing the rest as pictures — ${why}`);
        trace("demo", "stopped drawing shapes", { fromItem: i + 1, why, shapesDrawn });
      }
    }
    trace("demo", "item finished", {
      i,
      title: items[i].title,
      status,
      created,
      expected: shapeCount,
      grouped,
      // What this run believes it left on the slide, to compare against what
      // the settled readback reports for the same item — see DemoResult.tagged.
      tagged,
      picture: !!degradedPicture,
      attempts,
      ms,
      abandoned,
    });
    lostAdsSeen = lastAddsLost;
    results.push({ created, status, ms, lateOutcome, abandoned, grouped, tagged, attempts });
    onProgress?.(i + 1, items.length);
  }
  const totalMs = Date.now() - runStart;
  const after = await slideCount();
  const slidesAdded = after - before;
  // The deck's size at each boundary. A run once ended with a stamped stray
  // slide PAST this range that nothing owned or cleaned, and finding it took
  // unzipping the .pptx — a count here would have shown it.
  trace("demo", "run finished drawing", {
    before,
    after,
    slidesAdded,
    items: items.length,
    degradedAt,
    totalMs,
    /**
     * EVERY friction counter, because the archive has only ever seen half.
     *
     * `hostFriction` has eight fields. What reaches a round is the per-scenario
     * delta on `SelfTestResult.friction`, and that carries four of them —
     * `errors`, `idRefusals`, `generalExceptions`, `emptyReReads`. The same four-name
     * list appears in four places in this repo and had gone stale in all of
     * them; `resetHostFriction` above is now a loop for that reason.
     *
     * ONE COUNTER HAS NO READER AT ALL: `unmatchedReReads`. Declared,
     * incremented at the `the re-read named none of the chart's shapes` branch,
     * and referenced nowhere else in `src`. It counts the same event as that
     * trace line, which makes it a genuine SECOND SOURCE for a number this
     * project has reasoned about for days — and it reached no archive, so the
     * cross-check could not be run. That is how it was found: the number was
     * wanted, the counter was the obvious place, and the counter was write-only.
     *
     * (`settledByBinding` is a near-miss of the same kind: its only other
     * mention is a comment asserting it is "0 across five rounds", a claim
     * about a value nothing emitted.)
     *
     * CUMULATIVE FOR THE PANE'S SESSION, which the name says out loud. Nothing
     * resets these in production — `resetHostFriction` is reached only from the
     * test seam — and `hostFrictionCounts` is documented as a snapshot to
     * difference against a later one. Read as a per-run figure this would be a
     * running total, so it must not be named like one.
     *
     * The per-scenario delta is deliberately left at its four fields: it feeds
     * `scenarioBlame`, widening it is a separate decision, and this line closes
     * the gap that mattered by putting all eight in the round either way.
     */
    frictionSoFar: hostFrictionCounts(),
  });
  // The adds we actually ISSUED, summed per item rather than inferred from
  // retried/failed — a too-dense item whose stamp sync is refused ends "failed"
  // on ONE add, and inferring a second reported a phantom lost slide. Loss is
  // `addsIssued − slidesAdded`, never `items.length − slidesAdded`: a stray from
  // a retry/fail cancels a lost slide against the latter, hiding corruption
  // (observed on a real run: 2 slides lost, reported 0).
  const addsIssued = results.reduce((n, r) => n + r.attempts, 0);
  // A whole deck lost to HOST errors (not just skipped-as-dense) is a real
  // failure — surface it so the pane says "Failed", not "inserted 0 of N". If
  // everything was merely skipped, there is no error to throw.
  if (items.length && results.every((r) => r.status !== "rendered") && lastError !== undefined) {
    throw lastError instanceof Error ? lastError : new Error(String(lastError));
  }
  // Repair pass. Runs only now, because only now has the host stopped moving:
  // every inline check above races a commit that can land minutes after the
  // timeout that gave up on it, which is how one run shipped two Line charts,
  // two Gantt charts, four false NOT COMPLETE banners and a "BLANK" Agenda
  // slide holding all 13 of its shapes. See `src/core/reconcile.ts`.
  let reconcile: ReconcileOutcome | undefined;
  if (runOpts.reconcile) {
    const expected: ExpectedItem[] = items.map((it, i) => ({
      slot: i,
      title: it.title ?? `Item ${i + 1}`,
      // A DEGRADED item is one picture, not the scene's shape count.
      //
      // `estimateOfficeShapes(it.scene)` is what the chart would be as native
      // shapes, and for everything up to `degradedAt` that is exactly right.
      // Past it the run drew a single picture on purpose — so expecting 253
      // shapes on a Violin slide asks the reconcile to compare a healthy chart
      // against a shape count nothing ever tried to put there, and the honest
      // verdict for that slide is `wreckage`.
      //
      // It has never been SEEN as wreckage, and that is the uncomfortable part:
      // `unmeasured` short-circuits the comparison on this host, so both bugs
      // were invisible because they cancelled. A run on 2026-08-08 drew 36 of
      // its 38 slides as pictures and reported "35 of 38 complete" with per-slide
      // counts up to 253 — numbers describing a chart that was not on the slide.
      shapes: degradedAt !== undefined && i >= degradedAt ? 1 : estimateOfficeShapes(it.scene),
      chart: !!it.tagData,
      skipped: results[i]?.status === "skipped",
      // What this run watched happen — see ExpectedItem.wroteTag.
      wroteTag: results[i]?.tagged,
    }));
    reconcile = await reconcileDeck(
      expected,
      { before, after },
      (slot) => items[slot]?.tagData,
      // Every slide in [before, after) was added by THIS run, so an empty one
      // with no slot tag is our own litter and safe to sweep. The run token
      // rides along regardless: the range is trustworthy here, but a slide the
      // host filed outside it is not, and `runId` is what says so.
      { dropOrphanBlanks: true, run: runId },
    ).catch(() => undefined);
  }
  // Blank readback: find added slides the host kept but left EMPTY. Counted by
  // position, not mapped to items — a scrambled deck (lost/merged/reordered
  // slides, plus retry strays) breaks any positional item mapping, and a blank
  // slide has no tag to identify it anyway. Best-effort: a fault leaves
  // blanksRead false so an empty list is not read as "no blanks".
  //
  // Skipped when the repair pass ran: its snapshot answers the same question
  // from the same settled read, and answers it better — it knows which ITEM a
  // blank slide belonged to, and it has already deleted the empty strays this
  // check would report. Re-running it here would name slides that no longer
  // exist.
  const blanks = reconcile ? blanksFromSnapshots(reconcile) : await findBlankAddedSlides(before, after);
  return {
    run: runId,
    results,
    slidesAdded,
    addsIssued,
    addsLostAtCommit: lastAddsLost,
    blankSlides: blanks.positions,
    blankItems: blanks.items,
    blanksRead: blanks.complete,
    reconcile,
    degradedAt,
    degradeReason,
    totalMs,
  };
}

/**
 * The blank-slide report, taken from the repair pass's own snapshot instead of
 * a second readback: a slide with no content shapes, named by the item its
 * slot tag claims. `complete` is true because the snapshot either read a page
 * or skipped it entirely — a page it could not read contributes no slides, and
 * therefore no false "clean" claim about them.
 */
function blanksFromSnapshots(outcome: ReconcileOutcome): {
  positions: number[];
  items: { position: number; title: string | null }[];
  complete: boolean;
} {
  const deleted = new Set(outcome.plan.actions.filter((a) => a.kind === "delete").map((a) => a.index));
  const blank = outcome.snapshots.filter((s) => !deleted.has(s.index) && s.shapes === 0);
  return {
    positions: blank.map((s) => s.index + 1),
    items: blank.map((s) => ({ position: s.index + 1, title: s.title })),
    complete: true,
  };
}

/**
 * What this tab is, and how long it has been one.
 *
 * Recorded once per round because half the hypotheses this project has
 * entertained are about the ENVIRONMENT — the tab's age most of all, which has
 * been alive as a candidate for ten rounds with nothing measuring it. Every one
 * of these is free (no host round trip) and constant for the round, so it costs
 * one trace line and can never evict anything that matters.
 *
 * Everything is optional because every one of these APIs is absent somewhere:
 * `Office.context.diagnostics` predates nothing but is not in the fake,
 * `performance.memory` is Chromium-only, and a missing value must read as
 * "not available" rather than as a number.
 */
export interface RoundEnvironment {
  /** Host, platform and version as Office itself reports them. */
  host?: string;
  platform?: string;
  officeVersion?: string;
  /** Requirement sets this host admits to. */
  requirementSets: string[];
  /**
   * Milliseconds since this DOCUMENT was created — the tab's age at round
   * start, which is the number "does a long-lived session degrade" needs and
   * has never had. `performance.timeOrigin` is when the page began; a round
   * that starts twenty minutes in says so.
   */
  tabAgeMs?: number;
  /** JS heap in MB, when the browser exposes it. Chromium does; others do not. */
  heapUsedMb?: number;
  heapLimitMb?: number;
  /** Viewport, because the live canvas is the bottleneck and its size is part of that. */
  viewport?: string;
}

/** Read the round's environment. No host round trip — every source is local. */
export function roundEnvironment(): RoundEnvironment {
  // EVERY read here is in a try, including the requirement sets. This function
  // is evaluated as an argument to `trace("round starting", …)`, so anything it
  // throws does not degrade the environment block — it deletes the round-start
  // line entirely, which is the one line that says which deck a round that dies
  // died on. Found by `pane-host-actions.test.ts` on the first run, in exactly
  // that form: eight tests red because a diagnostic threw where no diagnostic
  // had been before.
  let sets: string[] = [];
  try {
    sets = requirementSets();
  } catch {
    /* a host that will not enumerate its API surface still has a round to log */
  }
  const env: RoundEnvironment = { requirementSets: sets };
  try {
    const d = (Office as unknown as { context?: { diagnostics?: Record<string, unknown> } })?.context?.diagnostics;
    if (d) {
      if (typeof d.host === "string") env.host = d.host;
      if (typeof d.platform === "string") env.platform = d.platform;
      if (typeof d.version === "string") env.officeVersion = d.version;
    }
  } catch {
    /* diagnostics is not everywhere, and a missing environment must not cost a round */
  }
  try {
    const perf = globalThis.performance as
      (Performance & { memory?: { usedJSHeapSize: number; jsHeapSizeLimit: number } }) | undefined;
    if (perf && typeof perf.now === "function") env.tabAgeMs = Math.round(perf.now());
    const mem = perf?.memory;
    if (mem) {
      env.heapUsedMb = Math.round(mem.usedJSHeapSize / 1048576);
      env.heapLimitMb = Math.round(mem.jsHeapSizeLimit / 1048576);
    }
  } catch {
    /* same */
  }
  try {
    const w = globalThis as unknown as { innerWidth?: number; innerHeight?: number };
    if (w.innerWidth && w.innerHeight) env.viewport = `${w.innerWidth}x${w.innerHeight}`;
  } catch {
    /* same */
  }
  return env;
}

/** What a host probe is handed: a live context, and a slide it may wreck. */
export interface ProbeContext {
  /** The deck's slide collection, for questions about lookup and counting. */
  slides: PowerPoint.SlideCollection;
  /**
   * The presentation itself, for the few questions that are not about slides.
   *
   * Handed over explicitly rather than reached for through `slides.context`.
   * That property is part of the real proxy contract and the fake does not
   * model it, so a probe that used it answered `unreadable` in CI while
   * claiming to be about slide masters — a fake divergence invented by the
   * question's own plumbing, which is the one thing this file must never do.
   */
  presentation: PowerPoint.Presentation;
  /**
   * The scratch slide, RE-ACQUIRED on every call — never a proxy to hold.
   *
   * A thunk for the same reason `SlideThunk` is one, and this file had already
   * written down why a thousand lines above: the scratch slide was `add()`ed
   * moments ago, and a handle on a freshly-added slide is only good inside the
   * sync that acquired it. The first version of this handed out the proxy
   * resolved by the liveness check below, which every probe then used AFTER
   * that sync.
   *
   * PowerPoint on the web said what that costs. In the 2026-08-04 answer sheet
   * all six questions that read through a proxy of their own were answered, and
   * all eight that wrote through the held one failed — `GeneralException` on the
   * shape add, or a sync that never came back. Eight questions the sheet then
   * reported as host divergences, none of which had actually been asked.
   */
  scratch: () => PowerPoint.Slide;
  scratchId: string;
  /**
   * A slide that was in the deck BEFORE this run — the control for every
   * question about freshness.
   *
   * Undefined on a deck the run has entirely built, which is a real state and
   * not an error: a probe that needs it reports that it had none rather than
   * silently answering about a slide it added. Nothing may WRITE to it. It is
   * someone's own presentation, and a diagnostic that draws on it is one they
   * stop clicking.
   */
  durableSlideId?: string;
  /**
   * A shape this host has already agreed to name, from a chart the self-test
   * drew and tagged — see `namedShape`. Undefined before any chart exists,
   * which is a real state: the first probe pass of a round runs before the
   * battery has drawn anything.
   */
  namedShape?: { slideId: string; shapeId: string };
  sync: () => Promise<void>;
}

/**
 * Thrown when a probe never got as far as its question, with WHICH of the two
 * ways that happened.
 *
 * The distinction is the whole finding, and the first version threw it away. A
 * real PowerPoint on the web answered thirteen of fourteen questions with the
 * same sentence — "the host would not resolve the scratch slide" — which is two
 * completely different diagnoses wearing one string:
 *
 * - `gone`: the host says the slide is not there. Something took it away, or it
 *   never durably existed under that id.
 * - `silent`: the host will not say either way. `isLive` reads `isNullObject`,
 *   which `queueNullCheck` populates by loading a REAL property — so this is
 *   also the symptom of that trick not working on this host, and if it does not
 *   work, every `isLive` guard in this file is answering "not live" about live
 *   objects and quietly refusing to act on them.
 *
 * One word separates "your diagnostic littered the deck" from "the add-in's
 * central existence check is broken here". It is worth carrying.
 */
export class ScratchSlideUnavailable extends Error {
  constructor(readonly why: "gone" | "silent") {
    super(
      why === "gone"
        ? "the host says the scratch slide is gone"
        : "the host would not say whether the scratch slide exists",
    );
    this.name = "ScratchSlideUnavailable";
  }
}

/**
 * Run one host probe against a scratch slide, bounded.
 *
 * Its own context per probe, deliberately: a question about proxy staleness or
 * a wedged sync must not carry its damage into the next question, and the
 * sheet's whole value is that it comes back complete from a host that is
 * misbehaving. Bounded for the same reason — one silent question costs a
 * budget, not the run.
 */
export async function withProbeContext<T>(
  scratchId: string,
  budgetMs: number,
  fn: (ctx: ProbeContext) => Promise<T>,
  durableSlideId?: string,
  /**
   * Skip the liveness check for a question that never touches the slide.
   *
   * The check is the single most likely thing to fail on this host — a fresh
   * slide's id resolves once and then stops — so charging it to a question that
   * does not need a slide turns a real answer into `no-scratch-slide`. See
   * `Probe.noSlideNeeded` for the round that lost one that way.
   */
  slideless = false,
): Promise<T> {
  return boundedRun(
    "asking the host a probe question",
    async (context) => {
      if (!slideless) {
        const scratch = context.presentation.slides.getItemOrNullObject(scratchId);
        queueNullCheck(scratch);
        await context.sync();
        const flag = loadedValue(() => scratch.isNullObject);
        if (flag !== false) throw new ScratchSlideUnavailable(flag === true ? "gone" : "silent");
      }
      // One handle per sync-batch, never the `scratch` proxy the liveness check
      // above already holds — that one is a sync old by the time a probe gets
      // here, which is the whole trap. Per BATCH rather than per call because
      // that is the actual rule: a handle is good inside the sync that acquired
      // it, and several uses within one batch are what production does. Per
      // call would also spend host lookups a real host has been seen to ration.
      let handle: PowerPoint.Slide | null = null;
      return fn({
        slides: context.presentation.slides,
        presentation: context.presentation,
        scratch: () => (handle ??= context.presentation.slides.getItemOrNullObject(scratchId)),
        scratchId,
        durableSlideId,
        // Read at context-build time, so a probe pass later in the round sees a
        // chart the earlier scenarios drew.
        namedShape: namedShape() ?? undefined,
        sync: async () => {
          await context.sync();
          handle = null;
        },
      });
    },
    budgetMs,
  );
}

/** One round of shape adds, and what it cost. */
export interface ShapeRound {
  /** 1-based, in the order the rounds were issued. */
  round: number;
  /** Wall-clock for this round's adds plus the sync that committed them. */
  ms: number;
  /** How many shapes the round queued. Constant by construction — carried so a reader need not assume. */
  shapes: number;
}

/** What a timed series came back with, and why it stopped if it stopped early. */
export interface ShapeRoundSeries {
  rounds: ShapeRound[];
  /** Set when fewer rounds came back than were asked for. */
  cutShort?: string;
}

/**
 * The measurement grid `timeShapeRounds` lays its rectangles out on.
 *
 * Exported so the caller that hands it an origin can check the footprint fits
 * where it is putting it, rather than the two agreeing by coincidence.
 */
export const GRID_COLS = 12;
export const GRID_PITCH = 10;
export const GRID_CELL = 8;

/** How much room `n` shapes need at this pitch. */
export function gridFootprint(n: number): { width: number; height: number } {
  const cols = Math.min(n, GRID_COLS);
  const rows = Math.ceil(n / GRID_COLS);
  return {
    width: Math.max(0, (cols - 1) * GRID_PITCH + GRID_CELL),
    height: Math.max(0, (rows - 1) * GRID_PITCH + GRID_CELL),
  };
}

/**
 * Add shapes to one slide in N timed rounds — either all inside ONE request
 * context, or one context per round.
 *
 * This exists to answer a question three sessions of real-host artefacts could
 * not settle by reasoning: a long run gets slower and eventually wedges, and at
 * least three things could be causing it — the request context accumulating
 * proxies, the DECK growing, or the tab simply having been alive a while. Every
 * artefact this project owns is consistent with all three, because every one of
 * them varies all three at once.
 *
 * Two series taken the same way, differing in exactly one thing, separate them.
 * The comparison that matters is each series' own SLOPE, not the two levels:
 * whichever arm runs second faces a bigger deck and an older tab, so the levels
 * are not comparable and were never meant to be. Within an arm both confounds
 * grow the same way, so a slope difference between the arms is attributable to
 * the one thing that differs — how long a context lives.
 *
 * Deliberately plain rectangles rather than charts. The measurement should be
 * "queue k shapes, sync", the operation every degraded run was doing when it
 * degraded, with no fills, no groups and no tags to make the two arms differ in
 * anything but context lifetime. Each shape is named, in both arms equally, so
 * the deck the experiment leaves behind can be read afterwards.
 *
 * Partial results are the point: a series that wedges at round five returns the
 * four rounds it has and says so. A curve with four points is a finding; an
 * exception is not.
 */
export async function timeShapeRounds(
  slideId: string,
  opts: {
    rounds: number;
    perRound: number;
    oneContext: boolean;
    label: string;
    budgetMs?: number;
    origin?: { left: number; top: number };
  },
): Promise<ShapeRoundSeries> {
  const { rounds, perRound, oneContext, label } = opts;
  const budgetMs = opts.budgetMs ?? READBACK_TIMEOUT_MS;
  // Bottom-left of a 960x540 deck when the caller does not say, which is what
  // this drew before the slot came in. Callers on a real deck pass a slot.
  const origin = opts.origin ?? { left: 20, top: 400 };
  const out: ShapeRound[] = [];
  let cutShort: string | undefined;
  /**
   * Queue one round's shapes.
   *
   * The slide is re-resolved every round even inside the long-lived context,
   * because that is what production does now and what the host demands: only an
   * id crosses a sync, never a handle. So the long arm is not a strawman — it is
   * today's code with its context left open, which is precisely the difference
   * under test.
   */
  const queueRound = (context: PowerPoint.RequestContext, round: number) => {
    const slide = context.presentation.slides.getItemOrNullObject(slideId);
    for (let i = 0; i < perRound; i++) {
      const n = (round - 1) * perRound + i;
      // Small, and out of the way. This used to grid from (20,20) — fine when
      // the experiment took a scratch slide of its own, and not fine since it
      // stopped: it now draws onto a slide the run already owns, and ninety-six
      // squares from the top-left corner sit squarely on that chart's title.
      // The owner opens these decks, so a measurement artefact has to look like
      // one and stay out of the way of what it is measuring beside.
      //
      // 8pt cells on a 10pt pitch: GRID_COLS x GRID_COLS of them fit in
      // 120x120. WHERE that footprint goes is the caller's to decide and is
      // passed in — a hardcoded corner was a guess about the slide, and a guess
      // about the slide is what put a fixed column across a 4:3 chart.
      const shape = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
        left: origin.left + (n % GRID_COLS) * GRID_PITCH,
        top: origin.top + Math.floor(n / GRID_COLS) * GRID_PITCH,
        width: GRID_CELL,
        height: GRID_CELL,
      });
      shape.name = `${label} r${round} #${i}`;
    }
  };
  if (oneContext) {
    try {
      // One deadline for the whole series, because the series IS one context —
      // splitting it would end the context, which is the variable. Rounds land
      // in `out` as they complete, so a deadline that fires still leaves every
      // round that finished before it.
      await boundedRun(
        `timing ${rounds} shape rounds in one context`,
        async (context) => {
          for (let round = 1; round <= rounds; round++) {
            if (isStopRequested()) {
              cutShort = "the run was stopped";
              return;
            }
            const t0 = Date.now();
            queueRound(context, round);
            await context.sync();
            out.push({ round, ms: Date.now() - t0, shapes: perRound });
          }
        },
        budgetMs * rounds,
      );
    } catch (err) {
      cutShort = errorText(err);
    }
  } else {
    for (let round = 1; round <= rounds; round++) {
      if (isStopRequested()) {
        cutShort = "the run was stopped";
        break;
      }
      const t0 = Date.now();
      try {
        await boundedRun(
          "timing one shape round in its own context",
          async (context) => {
            queueRound(context, round);
            await context.sync();
          },
          budgetMs,
        );
      } catch (err) {
        cutShort = errorText(err);
        break;
      }
      out.push({ round, ms: Date.now() - t0, shapes: perRound });
    }
  }
  if (!cutShort && out.length < rounds) cutShort = `only ${out.length} of ${rounds} rounds came back`;
  trace("host", "timed shape rounds", { label, oneContext, got: out.length, of: rounds, cutShort });
  return cutShort ? { rounds: out, cutShort } : { rounds: out };
}

/** Top-level shape counts for slides [start, end), read in one settled sync. */
async function shapeCounts(start: number, end: number): Promise<number[]> {
  return boundedRun(`counting shapes on slides ${start}-${end - 1}`, async (context) => {
    const counts: { value: number }[] = [];
    for (let i = start; i < end; i++) counts.push(context.presentation.slides.getItemAt(i).shapes.getCount());
    await context.sync();
    return counts.map((c) => c.value);
  });
}

/**
 * Backoff before the blank re-read. A struggling host reports transient zeros
 * for hundreds of ms after a shape commit — the first pass may see 0, the
 * settled slide has content. The 200ms wall-clock is under the observed 3%
 * false-blank rate on the real deck; tuneable so tests can pass 0 and skip it.
 */
let BLANK_REREAD_DELAY_MS = 200;

/** Test-only: change the backoff between the blank readback and its re-read. */
export function _setBlankReReadDelayForTest(ms: number): void {
  BLANK_REREAD_DELAY_MS = ms;
}

/**
 * The gap before rasterising a slide that was JUST rasterised.
 *
 * THE ONE FAULT BEHIND EVERY BLIND VISIBILITY GATE. Across 104 archived rounds
 * the correlation is exact — 40 blind rounds carry a rasterise stall, 64 sighted
 * rounds carry none — and the stall trace says the same thing all 40 times:
 *
 *     WHICH CALL STALLED           WHAT THE HOST LAST ANSWERED
 *      34x rasterising a slide      34x rasterising a slide
 *       6x the visibility CONTROL    6x the visibility BEFORE render
 *
 * (Two rows, one event: the labels only became specific recently.) The stall
 * shape adds `issued immediately after the previous answer`. So the host answers
 * the first rasterise of a slide and then hangs — for the full 20s budget, never
 * returning — on a second rasterise of the SAME slide issued straight after it.
 *
 * A successful render takes 941ms at the median and 1466ms at its worst, so a
 * call still outstanding at 20s is hung, not slow. Three seconds is twice the
 * slowest render that has ever come back.
 *
 * NOT A CURE, A CANDIDATE. Nothing upstream describes this shape — the nearest
 * are office-js#5022 (sync hangs after add-then-read) and #6266 (a Mac/Windows
 * rendering difference) — and the only guidance that exists for the family is
 * to space the calls out. The rounds after this shipped are the test, and the
 * baseline to beat is a 38% blind rate.
 *
 * Costs one wait per round, on the one call this gate cannot do without.
 */
/**
 * How many shapes an in-place update writes before it syncs.
 *
 * SIX, because nine is the largest write this host has been MEASURED to take.
 * Round 151 at `UPDATE_SHARE_LIMIT` 0.6 wrote nine shapes per chart, completed
 * 13/13 and ran 31 seconds faster than its control; round 150 at 0.8 wrote
 * eighteen and crashed PowerPoint six times over.
 *
 * Six is UNDER the measured-safe figure rather than at it, and deliberately
 * low enough to bite at 0.6 — a chunk size nothing ever reaches is not a
 * mechanism, it is a comment, and the next round could not tell whether
 * chunking works at all.
 *
 * A HOST-PACING number, like `RASTER_GAP_MS`. Neither is tuned; both are the
 * smallest step observed to work, and both should move only when a round says
 * so.
 */
const IN_PLACE_WRITES_PER_SYNC = 6;

/**
 * Fetch the slot tag value from a slide by position, in a settled sync. Absent
 * when the host lacks Slide.tags (pre-1.3) or the tag write itself was lost.
 */
async function readSlotTag(index: number): Promise<string | null> {
  return ppRun(async (context) => {
    const slide = context.presentation.slides.getItemAt(index) as unknown as {
      tags: { getItemOrNullObject(k: string): { isNullObject: boolean; value: string; load(): void } };
    };
    try {
      const tag = slide.tags.getItemOrNullObject(DEMO_SLOT_TAG);
      tag.load();
      await context.sync();
      if (tag.isNullObject) return null;
      return tag.value;
    } catch {
      return null;
    }
  });
}

/**
 * Find the ADDED slides (indices [before, after)) the host kept but left EMPTY,
 * returned as 1-based deck positions. Paged to stay clear of the web load ceiling.
 * A struggling host can report a transient 0 for a slide whose shapes have not
 * yet reconciled — a settled re-read after `BLANK_REREAD_DELAY_MS` catches this.
 * `complete` is false if any page's read faulted — so callers don't read an
 * empty list as "no blanks" when it really means "not fully measured".
 *
 * Enriched: each confirmed blank's slot tag is read back, so a caller can name
 * the missing chart by title rather than only its deck position.
 */
async function findBlankAddedSlides(
  before: number,
  after: number,
): Promise<{ positions: number[]; items: { position: number; title: string | null }[]; complete: boolean }> {
  const candidates: number[] = [];
  let complete = true;
  for (let start = before; start < after; start += READBACK_PAGE) {
    const end = Math.min(start + READBACK_PAGE, after);
    try {
      const counts = await shapeCounts(start, end);
      counts.forEach((n, k) => {
        if (n === 0) candidates.push(start + k);
      });
    } catch {
      complete = false; // a page we could not read — do not claim it as clean
    }
  }
  if (candidates.length && BLANK_REREAD_DELAY_MS > 0) {
    // Let the host reconcile before re-reading — see BLANK_REREAD_DELAY_MS.
    await new Promise((r) => setTimeout(r, BLANK_REREAD_DELAY_MS));
  }
  const positions: number[] = [];
  for (let start = 0; start < candidates.length; start += READBACK_PAGE) {
    const page = candidates.slice(start, start + READBACK_PAGE);
    try {
      const again = await ppRun(async (context) => {
        const cs = page.map((i) => context.presentation.slides.getItemAt(i).shapes.getCount());
        await context.sync();
        return cs.map((c) => c.value);
      });
      page.forEach((i, k) => {
        if (again[k] === 0) positions.push(i + 1);
      }); // 1-based deck position
    } catch {
      complete = false;
    }
  }
  positions.sort((a, b) => a - b);
  // Name each confirmed blank via its slot tag (best-effort; null if untagged).
  const items: { position: number; title: string | null }[] = [];
  for (const pos of positions) {
    const raw = await readSlotTag(pos - 1);
    let title: string | null = null;
    if (raw) {
      try {
        const parsed = JSON.parse(raw) as { title?: string | null };
        title = parsed.title ?? null;
      } catch {
        /* not our shape of tag — leave title null */
      }
    }
    items.push({ position: pos, title });
  }
  return { positions, items, complete };
}

/**
 * Read the added range back as `SlideSnapshot`s — the settled truth a repair
 * pass reasons over.
 *
 * Three passes, each independently fault-tolerant, because a single sync that
 * touches every shape's tags AND every group's children on a struggling host
 * is exactly the kind of call this whole module exists to survive:
 *
 *  A. names + slot tag per slide — gives the shape count, the banner, whether
 *     a group is present, and which item the slide belongs to.
 *  B. the config tag, queued for every shape on slides that have any. Same
 *     shape of sweep `listChartsInDeck` already does deck-wide.
 *  C. the group's child count, one context per grouped slide, since reaching
 *     `Shape.group` on a host below PowerPointApi 1.8 poisons its whole sync.
 *
 * A pass that faults leaves its field unset rather than guessing: an unread
 * group reports `grouped` with no `groupChildren`, which `planReconcile` reads
 * as "do not touch this slide".
 */
export async function snapshotAddedSlides(before: number, after: number): Promise<SlideSnapshot[]> {
  return (await readAddedSlides(before, after)).snapshots;
}

/**
 * The same read, plus how many slides it could NOT see.
 *
 * A page whose read throws is skipped, which is the safe thing to do — an
 * unseen slide is never deleted. But its slides then simply are not in the
 * result, and an item that lives on one comes back `lost`: indistinguishable,
 * in the run summary, from a slide the host really did drop. "Gantt: lost"
 * when Gantt rendered perfectly is exactly the report that makes someone run
 * the insert again. `DemoReport.blanksRead` already draws this distinction for
 * the blank check; this is the same honesty for the repair pass.
 */
export async function readAddedSlides(
  before: number,
  after: number,
  /**
   * Run passes B and C here, over everything pass A read.
   *
   * False lets a caller locate the span FIRST and enrich only that. Pass A has
   * to stay deck-wide — the span is discoverable only by reading slot tags, and
   * assuming this run's slides sit at the tail is a bug this project has already
   * shipped once (`insertSlidesFromBase64` put them at the FRONT on the first
   * real run). Passes B and C are the expensive ones and none of their answers
   * outside the span can ever be acted on: on a 39-slide deck holding earlier
   * work, that is a tag read and two group-count syncs per slide, spent on
   * charts the repair will never touch.
   */
  enrich = true,
): Promise<{ snapshots: SlideSnapshot[]; unread: number }> {
  const snapshots: SlideSnapshot[] = [];
  let unread = 0;
  for (let start = before; start < after; start += READBACK_PAGE) {
    const end = Math.min(start + READBACK_PAGE, after);
    // A stop ends the readback here, and the pages not reached are counted as
    // UNREAD rather than as clean. That distinction is the whole point: an
    // unseen slide is never deleted by the pass that follows, so a stopped
    // read degrades to "we did not look" instead of "there was nothing there".
    if (isStopRequested()) {
      unread += after - start;
      trace("repair", "readback stopped by the user", { from: start, to: after });
      break;
    }
    let page: SlideSnapshot[];
    try {
      page = await boundedRun(`reading slides ${start}-${end - 1} back`, async (context) => {
        const reads = [];
        for (let i = start; i < end; i++) {
          const slide = context.presentation.slides.getItemAt(i);
          slide.shapes.load("items/name");
          const tags = (
            slide as unknown as {
              tags: { getItemOrNullObject(k: string): { isNullObject: boolean; value: string; load(): void } };
            }
          ).tags;
          let tag: { isNullObject: boolean; value: string; load(): void } | null = null;
          try {
            tag = tags.getItemOrNullObject(DEMO_SLOT_TAG);
            tag.load();
          } catch {
            /* no slide tags on this host — the slide stays unclaimed */
          }
          reads.push({ index: i, shapes: slide.shapes, tag });
        }
        await context.sync();
        return reads.map((r) => {
          const names = r.shapes.items.map((s) => (s as unknown as { name: string }).name);
          const slot = r.tag && !r.tag.isNullObject ? parseSlotTag(r.tag.value) : null;
          return {
            index: r.index,
            slot: slot?.i ?? null,
            title: slot?.title ?? null,
            run: slot?.run ?? null,
            shapes: names.length,
            stamped: names.includes(NOT_COMPLETE_NAME),
            grouped: names.includes(GROUP_NAME) || undefined,
            tagged: false,
          } satisfies SlideSnapshot;
        });
      });
    } catch {
      // A page we cannot read is a page we cannot repair. Skipping it is the
      // safe outcome: an unseen slide is never deleted. It IS counted, so the
      // caller can say "could not read N slides" instead of reporting whatever
      // was on them as lost.
      unread += end - start;
      continue;
    }
    snapshots.push(...page);
  }
  if (enrich) await enrichSnapshots(snapshots);
  trace("repair", "read the deck back", {
    range: [before, after],
    read: snapshots.length,
    unread,
    // `withSlotTag`, not `tagged`. This counts DEMO_SLOT_TAG — the harness's own
    // bookkeeping about which generated item a slide is — and says nothing about
    // whether a chart carries its config. Under the old name it read as the
    // second thing, and a real run log showing `tagged=38` next to a tag pass
    // reporting 31 looked like two reads of one deck disagreeing. They were
    // counting different tags. A number that answers a question nobody asked,
    // under the name of the question everybody asks, is worse than no number.
    withSlotTag: snapshots.filter((s) => s.slot !== null).length,
  });
  return { snapshots, unread };
}

/** The `{ i, title }` envelope `insertDemoDeck` writes, parsed defensively. */
function parseSlotTag(raw: string): { i: number; title: string | null; run: string | null } | null {
  try {
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object") return null;
    const { i, title, run } = parsed as { i?: unknown; title?: unknown; run?: unknown };
    if (typeof i !== "number" || !Number.isInteger(i) || i < 0) return null;
    return {
      i,
      title: typeof title === "string" ? title : null,
      run: typeof run === "string" ? run : null,
    };
  } catch {
    return null;
  }
}

/**
 * A token identifying ONE run, written into every slide that run adds.
 *
 * Slot indices restart at 0 each run and the demo titles are fixed, so nothing
 * else in a slot tag distinguishes this run's Title slide from the one a run an
 * hour ago left in the same deck. See `SlideSnapshot.run` for what a repair
 * pass does when it cannot tell them apart.
 */
export function newRunId(): string {
  return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/** Passes B and C over a set of snapshots: are they tagged, and how big are their groups. */
export async function enrichSnapshots(snapshots: SlideSnapshot[]): Promise<void> {
  await markTaggedSlides(snapshots);
  await countGroupChildren(snapshots);
}

/** Pass B: does any shape on the slide carry a config tag (i.e. re-editable). */
async function markTaggedSlides(snapshots: SlideSnapshot[]): Promise<void> {
  if (!supports("1.3")) return;
  // Slides whose tag state this pass could not establish, for one more try.
  let undetermined = snapshots;
  for (let attempt = 0; attempt < 2 && undetermined.length; attempt++) {
    undetermined = await tagPass(undetermined, attempt);
  }
  // Still unknown after a second look. NOT "untagged": see `SlideSnapshot.tagRead`.
  for (const s of undetermined) s.tagRead = false;
  if (undetermined.length)
    trace("repair", "tag state undetermined after re-read", {
      slides: undetermined.length,
      indexes: undetermined.map((s) => s.index),
    });
}

/**
 * One sweep of the tag readback. Returns the slides it could NOT determine.
 *
 * The host has been observed answering this read with collections far shorter
 * than the ones pass A had just counted: on a real 38-slide run, page 2 asked
 * about 19 slides carrying 19 shapes and saw 3. Every shape it did see was
 * interrogated correctly, so the tag lookups are sound — it is the shape
 * collection that arrives hollow.
 *
 * Read naively, a hollow collection has no shapes, therefore no tags,
 * therefore "this chart is not re-editable" — and the repair then rewrites 14
 * tags that were already correct. Pass A's count is the check that catches it:
 * a slide that had shapes a moment ago and reports none now has not been read,
 * whatever else is true.
 */
/**
 * The slide indices in a page that came back with no config tag, capped.
 *
 * Pure and exported so the cap and the overflow marker can be tested without a
 * PowerPoint: the interesting case is a page where EVERY slide is untagged, and
 * reaching that through the fake costs a whole hostile-host run.
 */
export function untaggedIndices(
  page: { index: number }[],
  hit: Set<number>,
  cap = UNTAGGED_NAMED,
): (number | string)[] {
  const missing = page.filter((s) => !hit.has(s.index)).map((s) => s.index);
  return missing.length > cap ? [...missing.slice(0, cap), `…+${missing.length - cap} more`] : missing;
}

/** How many untagged slide indices a single trace line names. See `untaggedIndices`. */
const UNTAGGED_NAMED = 12;

async function tagPass(snapshots: SlideSnapshot[], attempt: number): Promise<SlideSnapshot[]> {
  const undetermined: SlideSnapshot[] = [];
  for (let start = 0; start < snapshots.length; start += READBACK_PAGE) {
    const page = snapshots.slice(start, start + READBACK_PAGE).filter((s) => s.shapes > 0);
    if (!page.length) continue;
    // Stopped: every page not reached is undetermined, which is what a page
    // that threw already reports. "We did not check" and "checked, no tag" are
    // different answers and the repair plan acts on them differently.
    if (isStopRequested()) {
      undetermined.push(...snapshots.slice(start).filter((s) => s.shapes > 0));
      trace("repair", "tag pass stopped by the user", { from: start });
      break;
    }
    try {
      const result = await boundedRun(
        `reading chart tags on slides ${page[0]?.index}-${page[page.length - 1]?.index}`,
        async (context) => {
          const perSlide = page.map((s) => {
            const shapes = context.presentation.slides.getItemAt(s.index).shapes;
            shapes.load("items/id,items/type");
            return { want: s, shapes };
          });
          await context.sync();
          const lookups = perSlide.map((p) => {
            // Read the collection ONCE. Asking twice is a second round-trip's
            // worth of answer from a host that has already been observed giving
            // two different ones, and the count below has to describe the same
            // shapes the tags were taken from.
            const items = p.shapes.items;
            return {
              want: p.want,
              seen: items.length,
              // Not a placeholder's: see `isPlaceholderShape`. One rejects the whole
              // sync of a tag read addressed to it, and the page came back
              // undetermined where it carries a chart.
              tags: items
                .filter((shape) => !isPlaceholderShape(shape))
                .map((shape) => {
                  const t = shape.tags.getItemOrNullObject(CHART_TAG);
                  t.load("value");
                  return t;
                }),
            };
          });
          await context.sync();
          const hit = new Set<number>();
          const short: SlideSnapshot[] = [];
          let shapesSeen = 0;
          for (const l of lookups) {
            shapesSeen += l.seen;
            if (l.tags.some((t) => !t.isNullObject && !!t.value)) hit.add(l.want.index);
            // Fewer shapes than pass A counted: this slide was not read, so it
            // has told us nothing about its tags either way.
            else if (l.seen < l.want.shapes) short.push(l.want);
            for (const t of l.tags) untrack(t);
          }
          return { hit, short, shapesSeen };
        },
      );
      for (const s of page) if (result.hit.has(s.index)) s.tagged = true;
      undetermined.push(...result.short);
      trace("repair", "tag pass over a page", {
        attempt,
        from: page[0]?.index,
        to: page[page.length - 1]?.index,
        slides: page.length,
        shapesExpected: page.reduce((n, s) => n + s.shapes, 0),
        shapesSeen: result.shapesSeen,
        tagsFound: result.hit.size,
        undetermined: result.short.length,
        // WHICH slides came back without a config, not just how many.
        //
        // `tagsFound=14 slides=18` leaves a subtraction and no way to settle it:
        // four slides with no chart tag are either four harness pages that never
        // had one, or four charts that lost theirs, and those want opposite
        // responses. A reader can only tell by opening the deck and counting —
        // which is what this line saves, because a title page and a broken chart
        // do not look alike once you know which slide to look at.
        //
        // Capped, because this runs per page on a deck that can be hundreds of
        // slides and the whole list would bury the run log it shares.
        withoutTag: untaggedIndices(page, result.hit),
      });
    } catch {
      // A page that threw told us nothing at all — every slide on it is
      // undetermined, not untagged.
      undetermined.push(...page);
    }
  }
  return undetermined;
}

/**
 * Pass C: how many shapes are inside each slide's SSF Charts group.
 *
 * PAGED, like passes A and B, and it was the one pass that was not. It opened
 * its own context with two syncs for EVERY grouped slide, which made it the
 * most expensive thing the repair does and made `READBACK_TIMEOUT_MS`
 * meaningless in aggregate: the budget is per slide, so sixty grouped slides is
 * ninety minutes of rope with a full ninety seconds left at every step. On a
 * real 38-slide run this pass accounted for a 49-second gap in the log — 43% of
 * the post-insert wall clock — immediately before the tab died.
 *
 * `getCount` is a scalar rather than a load, so the >50-item ceiling
 * (office-js#4272) that sizes `READBACK_PAGE` does not apply to the counts
 * themselves; the `items/name` loads are what the page size is for.
 *
 * A page whose sync faults falls back to one slide at a time, so a single bad
 * slide costs its own measurement rather than the whole page's. Every failure
 * is swallowed either way — `Shape.group` needs PowerPointApi 1.8, and reaching
 * for it on an older host rejects the sync it was queued in.
 */
async function countGroupChildren(snapshots: SlideSnapshot[]): Promise<void> {
  if (!supports("1.8")) return;
  // Leaves groupChildren unset for anything not measured, which planReconcile
  // already treats as "unmeasured" — see its unmeasured rule. Never as "empty".
  const wanted = snapshots.filter((s) => s.grouped);
  for (let from = 0; from < wanted.length; from += READBACK_PAGE) {
    if (isStopRequested()) break;
    const page = wanted.slice(from, from + READBACK_PAGE);
    try {
      await countGroupChildrenPage(page);
      // THE PAGE ANSWERED AND A SLIDE STILL HAS NO COUNT. The group was not in
      // the listing it came back with (a hollow or nameless collection), or its
      // count did not load. As unmeasured as a fault, and it was the one way
      // through here that said nothing. See `keptTwins` for what it costs.
      const silent = page.filter((s) => s.groupChildren === undefined);
      if (silent.length)
        trace("repair", "group children left unmeasured", {
          of: page.length,
          answered: true,
          slides: silent.map((s) => `#${s.index}${s.slot === null ? "" : ` (slot ${s.slot})`}: no count came back`),
        });
    } catch {
      // The page's sync faulted, which says nothing about any individual slide
      // on it. Retry one at a time so one unreadable group does not cost the
      // other nineteen their measurement — and a measurement missing here is
      // what makes the repair pass "fix" a chart that was never broken.
      //
      // NAMED WHEN IT FAILS, and it used to be `.catch(() => {})`. The sentence
      // above is the reason: an unmeasured slide is the input the repair pass can
      // act wrongly on, so which slides went unmeasured is exactly the fact the
      // archive needs. Swallowing stays right — one unreadable group must not
      // stop the sweep — but swallowing silently left `planReconcile` reasoning
      // from an absence nobody could explain afterwards.
      //
      // ONE LINE FOR THE PAGE, not one per slide. A whole page faulting usually
      // means all twenty retries fault too, and twenty trace lines for one
      // mechanism is how a run log stops being read.
      const unmeasured: string[] = [];
      for (const s of page) {
        if (isStopRequested()) break;
        await countGroupChildrenPage([s]).catch((err: unknown) => {
          // BY DECK INDEX, because that is what a snapshot carries and what
          // `planReconcile` keys on — there is no slide id in a `SlideSnapshot`.
          // The slot tag rides along when there is one, since index alone moves
          // if the deck is reordered before anybody reads this.
          unmeasured.push(`#${s.index}${s.slot === null ? "" : ` (slot ${s.slot})`}: ${errorText(err)}`);
        });
      }
      if (unmeasured.length) {
        trace("repair", "group children left unmeasured", { of: page.length, slides: unmeasured });
      }
    }
  }
}

/** One page of pass C: every group's child count in a single context. */
async function countGroupChildrenPage(page: SlideSnapshot[]): Promise<void> {
  const from = page[0]?.index ?? 0;
  const to = page[page.length - 1]?.index ?? from;
  const counts = await boundedRun(`counting chart groups on slides ${from + 1}-${to + 1}`, async (context) => {
    const shapes = page.map((s) => context.presentation.slides.getItemAt(s.index).shapes);
    for (const c of shapes) c.load("items/name");
    await context.sync();
    const queued = shapes.map((c) => {
      const items = loadedItems(c);
      const group = items?.find((sh) => loadedValue(() => (sh as unknown as { name: string }).name) === GROUP_NAME);
      if (!group) return undefined;
      try {
        return (group as unknown as { group: { shapes: { getCount(): { value: number } } } }).group.shapes.getCount();
      } catch {
        return undefined;
      }
    });
    await context.sync();
    return queued.map((c) => (c ? loadedValue(() => c.value) : undefined));
  });
  counts.forEach((n, i) => {
    if (typeof n === "number") page[i].groupChildren = n;
  });
}

/** Delete the NOT COMPLETE banner from a slide. False when there is none. */
async function deleteStamp(slideIndex: number): Promise<boolean> {
  try {
    return await boundedRun(`removing the banner from slide ${slideIndex + 1}`, async (context) => {
      type Named = { name: string; delete(): void };
      const shapes = context.presentation.slides.getItemAt(slideIndex).shapes as unknown as {
        items: (Named & { group?: { shapes: { items: Named[]; load(p: string): void } } })[];
        load(p: string): void;
      };
      shapes.load("items/name");
      await context.sync();
      const stamp = shapes.items.find((s) => s.name === NOT_COMPLETE_NAME);
      if (stamp) {
        stamp.delete();
        await context.sync();
        return true;
      }
      // Not on the slide — look inside the chart's group, where an older
      // rescue may have swept it before that code learned to leave the stamp
      // out. Deleting one member leaves the group itself intact.
      const group = shapes.items.find((s) => s.name === GROUP_NAME);
      const inner = group?.group?.shapes;
      if (!inner) return false;
      inner.load("items/name");
      await context.sync();
      const buried = inner.items.find((s) => s.name === NOT_COMPLETE_NAME);
      if (!buried) return false;
      buried.delete();
      await context.sync();
      return true;
    });
  } catch {
    return false;
  }
}

/**
 * Delete one slide by index, in its own settled context — after checking it is
 * still the slide the plan profiled.
 *
 * A plan is a list of positions, decided from a readback taken some round-trips
 * ago. Positions are not identities: the pane does not lock the deck while a
 * repair runs, and nothing stops the user reordering or deleting slides in
 * PowerPoint's own UI between two of the pass's awaited calls. Every other
 * repair re-checks before it acts (`deleteStamp` matches the shape's name);
 * this one, the only irreversible one, took the index on faith.
 *
 * So re-read the slot tag and the shape count and compare them with what was
 * profiled. A mismatch refuses the delete — reported as a step the host would
 * not do, which is exactly what it is from the user's side.
 */
async function deleteSlide(index: number, expect?: SlideSnapshot): Promise<boolean> {
  try {
    return await boundedRun(`removing slide ${index + 1}`, async (context) => {
      const slide = context.presentation.slides.getItemAt(index);
      if (expect) {
        const shapes = slide.shapes;
        shapes.load("items/name");
        const tag = supports("1.3")
          ? ((
              slide as unknown as {
                tags: {
                  getItemOrNullObject(k: string): { isNullObject: boolean; value: string; load(p?: string): void };
                };
              }
            ).tags.getItemOrNullObject(DEMO_SLOT_TAG) ?? null)
          : null;
        // LOAD it, do not merely resolve it. A getItemOrNullObject proxy nobody
        // loads takes no part in the sync, so `isNullObject` is never populated
        // and reading it throws PropertyNotLoaded — the same trap that made
        // editing an ungrouped chart impossible (see CHART_PARTS_TAG).
        //
        // Here the throw lands inside this function's own catch, so the failure
        // was silent and total: every guarded delete refused, every time, on any
        // host that actually enforces the load. The repair pass could then never
        // remove a duplicate slide it had correctly identified — it reported the
        // step as one the host would not do, and the duplicates stayed.
        //
        // The cast is why this survived: the inline type it was given had no
        // `load` on it, so calling it would not have compiled and its absence
        // read as deliberate. The type now carries `load`.
        tag?.load("value");
        await context.sync();
        const slot = tag && !tag.isNullObject ? parseSlotTag(tag.value) : null;
        // The identity that made this slide deletable in the first place.
        if ((slot?.i ?? null) !== expect.slot || (slot?.run ?? null) !== (expect.run ?? null)) return false;
        // …and that it still holds what it held. A slide that gained shapes
        // since the readback is one somebody has been working on.
        if (shapes.items.length !== expect.shapes) return false;
      }
      (slide as unknown as { delete(): void }).delete();
      await context.sync();
      return true;
    });
  } catch {
    return false;
  }
}

/** What a repair actually managed to do. */
export interface ReconcileOutcome {
  /** The deck as it was READ, before any repair — the run's raw evidence. */
  snapshots: SlideSnapshot[];
  plan: ReconcilePlan;
  /** Banners removed, charts re-grouped, slides deleted — all confirmed. */
  applied: { unstamped: number; regrouped: number; deleted: number };
  /** Actions the host refused. The plan is re-runnable; nothing is corrupted. */
  refused: number;
  /**
   * Slides in range the readback could not see at all. Anything on them is
   * reported `lost` for want of evidence, so a non-zero count here is the
   * difference between "the host dropped it" and "we could not look".
   */
  unread?: number;
}

/**
 * Apply a plan. Deletes run last and in descending index order — a plan is
 * written against the deck as it was READ, and removing slide 5 renumbers
 * every slide after it. `planReconcile` guarantees that ordering; this relies
 * on it and would otherwise delete the wrong slides.
 *
 * Every step is best-effort and independent: a refused delete does not stop
 * the next unstamp. Re-running the pass is always safe, which is what makes it
 * usable as a button.
 */
export async function applyReconcilePlan(
  plan: ReconcilePlan,
  tagFor: (slot: number) => string | undefined,
  origin: { left: number; top: number } = { left: 60, top: 90 },
  snapshots: SlideSnapshot[] = [],
): Promise<ReconcileOutcome> {
  const applied = { unstamped: 0, regrouped: 0, deleted: 0 };
  let refused = 0;
  for (const action of plan.actions) {
    // Between actions, never inside one. Every action so far has committed and
    // the rest have not been touched — the same boundary the draw loop stops
    // at, and the only one where a repair pass that DELETES slides can be
    // interrupted without leaving the deck half-repaired.
    if (isStopRequested()) {
      trace("repair", "repair pass stopped by the user", { applied: { ...applied }, remaining: plan.actions.length });
      break;
    }
    trace("repair", `applying ${action.kind}`, { index: action.index, slot: action.slot, reason: action.reason });
    if (action.kind === "unstamp") {
      if (await deleteStamp(action.index)) applied.unstamped++;
      else refused++;
    } else if (action.kind === "regroup") {
      if (await rescueGroupAndTag(action.index, tagFor(action.slot), origin)) applied.regrouped++;
      else refused++;
    } else if (action.kind === "retag") {
      if (await retagSlideChart(action.index, tagFor(action.slot))) applied.regrouped++;
      else refused++;
    } else {
      // Deletes are checked against the snapshot that authorised them. The
      // snapshots are optional, so a caller that passes none still gets the
      // old unchecked behaviour rather than a repair that silently does
      // nothing.
      if (
        await deleteSlide(
          action.index,
          snapshots.find((s) => s.index === action.index),
        )
      )
        applied.deleted++;
      else refused++;
    }
  }
  return { snapshots, plan, applied, refused };
}

/**
 * The whole repair: read the deck back, decide, act.
 *
 * Called at the end of a demo run — when the host has finally stopped moving,
 * which is the only moment any of this can be measured — and again, on demand,
 * by the pane's repair action, which is how a deck damaged by an EARLIER run
 * gets fixed without re-inserting anything.
 */
export async function reconcileDeck(
  expected: ExpectedItem[],
  range: { before: number; after: number },
  tagFor: (slot: number) => string | undefined,
  opts: ReconcileOptions = {},
): Promise<ReconcileOutcome> {
  let read = await readAddedSlides(range.before, range.after);
  /**
   * NO SLIDE SHOWS ITS SLOT TAG IS NOT "NO SLIDE CLAIMS A SLOT".
   *
   * The readback asks each slide for its slot tag once, and a null answer reads as
   * "unclaimed" — the same word for a slide that carries none and for one whose
   * tag the host has not published yet. Rounds 487 and 500 read four slides this
   * way (`read 4, withSlotTag 0`): no claims, so no duplicates, so nothing was
   * deleted and the pass reported four slides kept where the same build, minutes
   * later, read all four tags and deleted two. Across 469 passes the archive has
   * not one read-back with slides and no slot tags, so when the run just inserted
   * slides it expects to find claimed and sees none, it asks once more after the
   * settle the count read already uses, and keeps the second answer only if it
   * sees a claim. A slide that really carries no tag costs one wait, and the safe
   * outcome stays the safe one: an unclaimed slide is never deleted.
   */
  if (slotTagsLookUnpublished(read.snapshots, expected)) {
    trace("repair", "no slide shows its slot tag yet — re-reading after a settle", {
      range: [range.before, range.after],
      read: read.snapshots.length,
      expected: expected.length,
      settleMs: COUNT_SETTLE_MS,
    });
    await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
    const again = await readAddedSlides(range.before, range.after);
    const claimed = again.snapshots.filter((s) => s.slot !== null).length;
    trace("repair", "the slot tags after a settle", { read: again.snapshots.length, withSlotTag: claimed });
    if (claimed > 0) read = again;
  }
  const plan = planReconcile(read.snapshots, expected, opts);
  // Silent on a healthy pass: every slide in this range was added by the
  // caller's own run, so one carrying a slot tag the run does not claim is the
  // anomaly itself. See `refusedClaims` for the failure that had no record.
  const refused = refusedClaims(read.snapshots, expected, opts);
  if (refused.length)
    trace("repair", "slides in the range carry a slot tag this run does not claim", {
      range: [range.before, range.after],
      run: opts.run ?? null,
      refused: refused.slice(0, 8),
      ...(refused.length > 8 ? { more: refused.length - 8 } : {}),
    });
  // The other half: twins that WERE claimed and were kept rather than deleted,
  // with the facts the evidence rule read. Silent unless the plan kept one.
  const kept = keptTwins(read.snapshots, expected, opts);
  if (kept.length)
    trace("repair", "kept a twin as evidence instead of deleting it", {
      twins: kept.slice(0, 8),
      ...(kept.length > 8 ? { more: kept.length - 8 } : {}),
    });
  return { ...(await applyReconcilePlan(plan, tagFor, { left: 60, top: 90 }, read.snapshots)), unread: read.unread };
}

/**
 * How long one demo item may take before the run stops trusting the host.
 *
 * Healthy items in this project's real runs land in 2-9 seconds. Sick ones
 * take 65-125. Thirty sits well clear of both, so this fires on a host that
 * is genuinely struggling rather than on one that is merely busy.
 */
const SICK_ITEM_MS = 30_000;

/**
 * Write the host's identity and capabilities into the trace.
 *
 * Called once when tracing starts. Every investigation in this project has
 * begun by guessing at these — which requirement sets the host admits to,
 * whether the one-call insert was even available — and guessing wrong at
 * least once. They cost one line each and answer the first three questions
 * anyone asks of a log.
 */
export function traceEnvironment(build: string): void {
  const d = (() => {
    try {
      return Office.context?.diagnostics;
    } catch {
      return undefined;
    }
  })();
  // Anything the deck-style read concluded BEFORE tracing was on. See
  // `replayDeckStyleVerdict` — without this the round file cannot see it at all.
  replayDeckStyleVerdict();
  trace("host", "environment", {
    build,
    host: d?.host,
    platform: d?.platform,
    version: d?.version,
    // Whether the host will tell us what it actually ran. See `enableExtendedErrorLogging`.
    extendedErrors: enableExtendedErrorLogging(),
    // Every published set, not only the ones this add-in gates on. A log that
    // reports "1.5, 1.8" leaves a reader unable to tell a host that stops at
    // 1.5 from one that has 1.9 and simply is not asked — and the gap between
    // "what the host has" and "what we use" is where the next `setSelectedShapes`
    // is hiding. It cost months to find that one, and the log could have said.
    requirementSets: requirementSets(),
    canInsertSlidesFromBase64: canInsertSlidesFromBase64(),
    canInsertPicture: canInsertPicture(),
  });
  // Asynchronous, so it lands as its own trace line rather than holding up the
  // one above — and the SOURCE goes in it, because "960x540" read off PageSetup
  // and "960x540" assumed because nothing answered are the same two numbers
  // with completely different weight behind them. A run log that cannot tell
  // them apart cannot explain a mis-placed chart.
  void slideSize()
    .then((s) => trace("host", "slide size", { ...s }))
    // SAY SO WHEN IT DOES NOT ANSWER, and this was `.catch(() => {})`. The
    // paragraph above is the argument against that: the source of the number is
    // load-bearing because a run log that cannot tell a read size from an assumed
    // one cannot explain a mis-placed chart. An absent line is the worst of the
    // three states — it does not even say which of the other two it would have
    // been — and absent is exactly what a swallowed rejection leaves.
    //
    // No recursion risk: `trace` does not reach the host, so a failing
    // `slideSize` cannot make this line fail in turn.
    .catch((err: unknown) => trace("host", "slide size unavailable", { error: errorText(err) }));
}

/**
 * Ask Office.js to record the statements it actually sent, not a summary.
 *
 * Every `debugInfo` in every real-host log this project owns ends the same way:
 * `"fullStatements":["Please enable config.extendedErrorLogging to see full
 * statements."]`. What survives without it is `surroundingStatements`, a
 * pretty-printed excerpt — and that excerpt is not enough to answer the
 * question the last four rounds have turned on.
 *
 * The question, concretely. Office.js rewrites a resolved
 * `getItemOrNullObject(id)` proxy's object path to `getItem(id)`, so a
 * statement reading `slides.getItem(...)` normally means "a handle held across
 * a sync" — the thing this whole file is built to avoid. But run 9 printed
 * exactly that for `settleAndTagChart`, whose slide and shape are both resolved
 * fresh inside a first sync of their own, which cannot have been rewritten.
 * Either the printer collapses the two forms under some condition, or that
 * batch was not the one it appeared to be. Both readings fit; neither can be
 * argued to a conclusion from an excerpt, and one of them says the settle is
 * repairable while the other says it never ran.
 *
 * So: stop reasoning, and make the host answer. `fullStatements` names the real
 * call. It costs one assignment and, bounded by `trimDebugInfo`, a few lines
 * per error in the log.
 *
 * Returns what happened, for the environment line — an older host without
 * `OfficeExtension.config` is a perfectly ordinary outcome, and a reader
 * looking at a log with no full statements in it should be able to tell "the
 * host would not" from "nobody asked".
 */
export function enableExtendedErrorLogging(): boolean {
  try {
    const cfg = (globalThis as { OfficeExtension?: { config?: { extendedErrorLogging?: boolean } } }).OfficeExtension
      ?.config;
    if (!cfg) return false;
    cfg.extendedErrorLogging = true;
    return cfg.extendedErrorLogging === true;
  } catch {
    return false;
  }
}

/**
 * The options one chart's redraw is drawn with: the caller's own, and the four
 * things only the batch knows. One reader for the first attempt and for the
 * redraw that keeps a resized chart's size, which has a different scene to
 * fingerprint and the same frame to land on.
 */
function redrawOptions(it: { scene: Scene; target: EditTarget; opts?: InsertOptions }, frame: Frame): InsertOptions {
  return {
    ...it.opts,
    // Which slide this redraw is aimed at. Read ONLY by the per-slide shape
    // counter in the trace — the slide itself comes from the redraw loop's
    // `getSlide`, and must go on doing so: `getTargetSlide`, the other reader
    // of this field, resolves by `slides.getItem(id)`, which this host refuses
    // for any slide a run has just added.
    //
    // Absent until now, so the counter pooled every chart in a deck-wide
    // rescale under one `(visible)` key and reported 260 shapes on a slide
    // that held 24.
    slideId: it.target.slideId,
    // What this redraw will have drawn, for the NEXT update to diff against.
    sceneTag: sceneFingerprint(it.scene),
    // The recorded frame origin, shifted by however far the user has dragged
    // the chart since it was tagged (livePos - anchor). Untouched, that delta
    // is zero and the chart re-renders exactly where it is; dragged, it
    // follows the drag. Measured against the LIVE shape (`at`), never the
    // caller's snapshot — the pane holds one EditTarget from when the chart
    // was loaded and reuses it for every update, so a snapshot-based delta
    // reports no movement and puts a dragged chart back. Charts with no
    // usable origin tag fall back to the shape's own position.
    left: frame.left,
    top: frame.top,
    altText: it.scene.desc,
    altTitle: it.scene.title,
  };
}

/**
 * The smallest chart a redraw will adopt from a resize: the pane's own minimum
 * for its Width and Height fields (`syncSizeFromInputs` in `app.ts`). A hand
 * resize below it is a thumbnail the layout has nothing sensible to draw in, and
 * the redraw keeps the config's size as before.
 */
const KEPT_MIN_WIDTH = 80;
const KEPT_MIN_HEIGHT = 60;

/**
 * THE REDRAW THAT KEEPS THE PERSON'S SIZE.
 *
 * `tryInPlaceUpdate` declines to write geometry onto a chart the person has
 * resized (r2-2), and the redraw that followed drew it again at the size the
 * config gives it: the chart snapped back to the size it was DRAWN at, on any
 * edit that moved a bar, and Ctrl+Z was the only way to the person's. The
 * decision is that an edit after a resize keeps the resize. So the redraw is
 * built at the size the shapes had.
 *
 * `scale` is the factor the person stretched the rects by, and every member
 * scales by the same one, so it is also the factor for the config's frame: the
 * chart is laid out afresh at `width * x` by `height * y`. The group's box lands
 * within a few points of the one the person made, not on it, because the ink
 * margin does not scale; and the layout is a re-layout and not a stretch, so
 * fonts keep their size, as they do when PowerPoint resizes a group.
 *
 * Measured by the caller's resolve sync, which already loads every member's width
 * and height: nothing is read from the host here, and the common path (a chart
 * nobody resized, which never gets a `scale`) is untouched.
 *
 * ── THE ADOPTED SIZE IS WRITTEN INTO THE CONFIG TAG, and it has to be ─────────
 * The config is the source of truth for what the shapes are: the next update
 * rebuilds the scene from the stored config and checks it against the stored
 * fingerprint before it trusts the shapes. A redraw at the person's size that
 * left the old width in the tag would store a fingerprint no rebuild of that tag
 * reproduces, and every later edit would decline the in-place path for good. So
 * the config that is drawn is the config that is stored, and it carries the size.
 *
 * ── AND IT IS ONLY TAKEN WHEN THE CALLER HAS NOT ASKED FOR ANOTHER ────────────
 * A scene whose canvas is not the stored one's was built at a size somebody
 * chose (the pane's Width field), and that choice beats a measurement. The
 * caller's scene must also be what its own config builds: this rebuilds from
 * `tagData`, so a caller that hands a scene its config does not produce would
 * have the chart drawn from something it never made. Both mean `null`, which is
 * "draw what you were given", as before. So does a picture update, whose raster
 * was taken at the old size and would be stretched by a larger scene.
 *
 * The caller learns the size through `EditTarget.size`.
 */
export function keepResizedSize(
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions },
  seen: SeenOnTheSlide,
): { it: typeof it; size: { width: number; height: number } } | null {
  const { prev, scale } = seen;
  const tagData = it.opts?.tagData;
  if (!prev || !scale || !tagData || it.opts?.pictureBase64) return null;
  if (it.scene.width !== prev.width || it.scene.height !== prev.height) return null;
  // Tenths of a point: the host reads sizes back to about that, and a width of
  // 959.99999 in the config the person sees in the pane is noise.
  const fit = (side: number, factor: number) =>
    factor === 1 ? side : clampDim(Math.round(side * factor * 10) / 10, side);
  try {
    const asked = JSON.parse(tagData) as ChartConfig;
    if (sceneFingerprint(buildChart(asked)) !== sceneFingerprint(it.scene)) return null;
    const size = { width: fit(prev.width, scale.x), height: fit(prev.height, scale.y) };
    if (size.width < KEPT_MIN_WIDTH || size.height < KEPT_MIN_HEIGHT) return null;
    const kept = { ...asked, ...size };
    trace("draw", "redrawing at the size the user gave the chart", {
      drawn: [prev.width, prev.height],
      kept: [size.width, size.height],
      scale: { x: scale.x, y: scale.y },
      samples: scale.samples,
      // Whose size it was: the members' (what `samples` counts) or, for a host
      // whose members said nothing about size, the group's own box.
      via: scale.via ?? "members",
    });
    return { it: { ...it, scene: buildChart(kept), opts: { ...it.opts, tagData: JSON.stringify(kept) } }, size };
  } catch {
    return null;
  }
}

/** A bounded sync, its milliseconds pushed onto `into`: the in-place update's `syncMs`. */
async function timedSync(context: PowerPoint.RequestContext, what: string, into: number[]): Promise<void> {
  const at = Date.now();
  await boundedSync(context, what);
  into.push(Date.now() - at);
}

async function tryInPlaceUpdate(
  context: PowerPoint.RequestContext,
  entry: {
    it: { scene: Scene; target: EditTarget; opts?: InsertOptions };
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    /** A grouped chart's members, read in the resolve sync. See `queueGroupMembers`. */
    groupMembers?: PowerPoint.ShapeScopedCollection;
    /** The config and scene-fingerprint tags, read in the same sync. */
    wasConfig?: PowerPoint.Tag;
    wasScene?: PowerPoint.Tag;
  },
  opts: InsertOptions,
  seen: SeenOnTheSlide,
): Promise<EditTarget | false> {
  const { it, old, groupMembers } = entry;
  const tags = {
    config: entry.wasConfig && tagValue(entry.wasConfig),
    scene: entry.wasScene && tagValue(entry.wasScene),
  };
  let parts = entry.parts;
  // HOW MANY SYNCS THIS UPDATE ISSUES, counted here rather than read from
  // `syncsPerContext` — and the reason is a correction to the commit before this
  // one.
  //
  // That commit emitted `syncsOf(context)` on this line to split the first-chart
  // cost two ways: more syncs, or slower syncs. Round 202 came back with
  // `syncs: 0, contextSyncs: 0` on all eight charts — a 37-second update that
  // issues no syncs is not a finding, it is a broken gauge, and ZERO THERE
  // MEANT NOT MEASURED.
  //
  // The cause is that this function syncs through `step(…, () => context.sync())`
  // directly, and only `boundedSync` increments the WeakMap. The docstring on
  // `syncsPerContext` says "Every sync in this file goes through boundedSync,
  // which is what makes one counter enough" — there are 27 `boundedSync` call
  // sites and 74 direct `context.sync()` calls, so about three quarters of this
  // file's syncs have never been counted, this path among them.
  //
  // A local count cannot go blind the same way: it is incremented beside the
  // calls it counts.
  //
  // `syncsPerContext` was built for exactly this question and has only ever
  // been emitted on the GROUPING path (three sites), never here — while the
  // comment that introduced it is about this scenario: "same scale across the
  // deck degrades chart by chart inside a single context … that is the shape of
  // a context wearing out, and updateChartsInSlides was deliberately made ONE
  // context flat in N, so this project's own perf work is the suspect."
  //
  // The timing added in 05a27fd says the first chart of a run costs ~20s more
  // than the fit predicts while every later chart lands on it, and that three
  // explanations are already dead: not the slide (charts 1-3 share one and only
  // the first is dear), not a post-scan cold start, and not a per-pane warmup
  // (the round's first update is a cheap solo one, 95s earlier).
  //
  // What it cannot say is WHY, and there are two shapes: the first update
  // issues MORE SYNCS, or it issues the same number and they are SLOWER. One is
  // our batching, the other is the host. These two numbers separate them.
  let syncsHere = 0;
  // EACH SYNC'S OWN DURATION, because the average cannot tell two different
  // worlds apart and they want opposite fixes.
  //
  // Round 203 measured the first chart of a run at 4 syncs and 10959ms each,
  // against 4 syncs and ~5100ms for every later chart — same count, slower
  // syncs, so the cost is host-side rather than our batching. But 10959 is a
  // MEAN over four. One slow sync of ~28.5s with three normal ones averages to
  // exactly the same number as four uniformly slow ones.
  //
  // If it is one, a cheap warm-up sync before the run might absorb it for the
  // price of a 5ms round-trip. If it is all four, a warm-up buys nothing and
  // the fix is elsewhere. Proposing either from the mean would be the defect
  // this file keeps recording: a number asserted about a population it does
  // not describe.
  const syncMs: number[] = [];
  // AND THE CONTEXT'S WEAR, which is a real number again as of this commit.
  //
  // It was removed one commit ago for reading 0 on every chart of a 37-second
  // update: this path synced through `step(…, () => context.sync())` and only
  // `boundedSync` increments the WeakMap, so the counter could not see it. The
  // five labelled sites in this file now go through `boundedSync`, these two
  // among them, so the count is live on exactly the path the counter was
  // written to measure.
  //
  // `updateChartsInSlides` holds ONE context across all N charts, so this rises
  // chart by chart within a run — which is the decay curve its own docstring
  // describes and nothing has ever been able to plot.
  const syncsAtStart = syncsOf(context);
  // WHAT THIS PATH COSTS, which nothing has ever recorded.
  //
  // `same scale across the deck` is the most expensive scenario in the round —
  // 166s median, 38% of it — and it runs entirely through here: eight charts,
  // eight `updated only the shapes that changed` lines, and NOT ONE `batch
  // issued`. So the draw path's batch timings, which this repo now pools across
  // 2,900 samples, do not cover the product's largest latency cost at all.
  //
  // The comment on the trace below is right that a computed "saving" must not be
  // printed as data. Elapsed time is not a computed saving — it is the
  // measurement that comment is asking for, and it is what `UPDATE_SHARE_LIMIT`
  // needs to stop being, in its own words, untuned.
  const startedAt = Date.now();
  // Say WHY, every time it declines.
  //
  // The first real round on a build carrying this path produced not one line —
  // no success, no refusal — which is indistinguishable from the code not being
  // there at all, and left the reason to be reasoned out from grouping traces
  // and a deck inventory. That is the sixth failure-only field this repo has
  // built, and the first one written by the same session that wrote the rule
  // down. The reasons are not interchangeable: "this chart is grouped, so there
  // is no node-to-shape mapping" is a fact about the design, "the host would not
  // read the shape ids back" is a fact about the host, and "the fingerprint did
  // not match" means an engine change is being handled correctly. Three
  // different next steps, one silent `return false`.
  const no = (why: string, extra?: Record<string, unknown>): false => {
    // `seen.host` is set once the shapes have been read; a decline before that
    // has nothing from the host to add.
    trace("draw", "not updating in place — redrawing instead", {
      why,
      ...extra,
      ...(seen.host && { host: seen.host }),
    });
    return false;
  };
  if (!it.opts?.tagData) return no("this update carries no config to write");
  // A picture is not in the scene, so the scene cannot decide this update.
  //
  // `render: "image"` on the config does NOT produce a picture — the renderer
  // takes that path only when handed `pictureBase64` — so collapsing a chart to
  // a picture builds the SAME scene it already has. The differ compared 24
  // nodes to 24 identical nodes, answered "nothing changed", wrote nothing, and
  // reported success. Round `89675b6` is the case: `updated only the shapes
  // that changed {changed: 0, of: 24}` on the collapse, and the slide still
  // held its 24 native shapes afterwards.
  //
  // Costly beyond the self-test, because the auto-picture fallback is what the
  // add-in reaches for when this host has ALREADY failed to draw shapes — so
  // the one path that exists to rescue a struggling host was the one being
  // skipped, silently, with a success reported to the user.
  //
  // Refused rather than taught to handle it: the fast path writes a closed set
  // of `rect` and `text` properties, and a picture fill is neither.
  if (it.opts.pictureBase64) return no("this update draws a picture, which is not in the scene the differ compares");
  if (!tags.config) return no("the chart carries no stored config to diff against");
  // Grouped charts land here: their shapes are inside the group and the parts
  // tag does not list them, so there is nothing to write to. Named separately
  // from a missing fingerprint because it is permanent for that chart, not a
  // one-off.
  // NO PARTS TAG IS NOT NO PARTS. A grouped chart never gets a tag — its shapes
  // live inside the group — so read them off the group instead. This is the one
  // reason the in-place update never ran: 18 of 21 charts in round 142 were
  // grouped, and every one of them was refused here.
  //
  // The one-for-one check below is unchanged and is what makes this safe: a
  // group whose members do not line up with the scene is refused exactly as a
  // short parts tag already is.
  //
  // AND THE ANCHOR COMES WITH THEM. For a parts-list chart the tagged shape IS
  // node 0; for a grouped chart the tagged shape is the GROUP and node 0 is the
  // group's first member. Using the group as node 0 wrote the anchor's
  // properties onto the group itself — see `anchorShape` below.
  let anchor: PowerPoint.Shape | undefined;
  if (!parts.length) {
    const members = groupMembersInOrder(groupMembers);
    if (members.length) [anchor, ...parts] = members;
  }
  if (!parts.length)
    return no("the chart has no parts list and no readable group members, so its nodes cannot be mapped to shapes", {
      // WHAT WAS OBSERVED, not only what was concluded. This decline has fired
      // exactly once per round since round 151 — deterministic, reproducible,
      // and completely undiagnosable, because the trace carried the sentence and
      // nothing else. Twelve rounds of a known defect with no evidence attached
      // to any of them.
      //
      // `groupMembersInOrder` returns `[]` for three different reasons and this
      // is where they have to be told apart: the resolve sync queued no member
      // collection at all (`collection: "absent"` — the chart was not read as
      // grouped), the host would not load the collection's items
      // (`members: null`), or it loaded and held fewer than two
      // (`members: 0` or `1`, which cannot be a chart). Three different next
      // steps, one silent sentence.
      collection: groupMembers ? "queued" : "absent",
      members: groupMembers ? (loadedValue(() => groupMembers.items)?.length ?? null) : null,
      nodes: it.scene.nodes.length,
      slideId: it.target.slideId,
      shapeId: it.target.shapeId,
    });
  // States the CONDITION, not a story about how it arose. This said "it was
  // drawn by an older build" for six rounds about charts the current build had
  // just drawn — the deck writer had never stamped the tag — and the journal
  // repeated the framing back. A refusal cannot know why the tag is missing.
  if (!tags.scene) return no("the chart carries no scene fingerprint to compare against");
  let prev: Scene;
  try {
    prev = buildChart(JSON.parse(tags.config) as ChartConfig);
  } catch {
    return no("the stored config will not parse");
  }
  // The shapes have to line up with the nodes ONE FOR ONE, because that is how
  // they are found: the anchor is node 0 and the parts tag lists the rest in
  // drawing order. A chart whose parts tag is short — one the host would not
  // read back when it was drawn — has no usable mapping at all.
  if (prev.nodes.length !== parts.length + 1)
    return no("the parts list does not match the scene one for one", {
      parts: parts.length + 1,
      nodes: prev.nodes.length,
    });
  if (sceneFingerprint(prev) !== tags.scene)
    return no("the stored config no longer renders to the scene that was drawn");
  // `anchor` for a grouped chart, `old` for a parts-list chart, where the tagged
  // shape IS node 0. Getting this wrong does not refuse — it writes node 0 onto
  // the wrong object — so it is chosen once, here, and not re-derived.
  const anchorShape = anchor ?? old;
  const shapes = [anchorShape, ...parts];
  const liveShapes = shapes.map((s) => ({
    name: loadedValue(() => s.name),
    width: loadedValue(() => s.width),
    height: loadedValue(() => s.height),
  }));
  // HOW FAR THE PERSON HAS STRETCHED THE CHART, measured HERE and not at the
  // size check below, because that check is reached by only one of the ways this
  // function says no. A new category, a second series or a switched kind is
  // declined as "not node-compatible" or "too much changed" before any size is
  // looked at, and those are the edits people make most — so reading the factor
  // only where the size check refuses would keep the resize for a value change
  // and lose it for an added row. The mapping is vouched for by this point (one
  // for one, and the fingerprint says the rebuilt scene is the drawn one), and
  // nothing has been written yet, so the shapes are exactly as the person left
  // them. Handed back to the caller, which owns the redraw: see
  // `keepResizedSize`. Pure arithmetic over values already loaded.
  seen.prev = prev;
  seen.host = hostEvidence(prev, anchor ? old : undefined, shapes);
  // THE GROUP'S OWN BOX, but only for a host whose members said nothing about
  // size (see `groupScaleIfMembersSilent`). The tagged shape is the group exactly
  // when `anchor` came out of it.
  const byGroup = groupScaleIfMembersSilent(prev, anchor ? old : undefined, liveShapes);
  seen.scale = liveScaleOfScene(prev, liveShapes) ?? byGroup ?? undefined;
  const plan = planSceneUpdate(prev, it.scene);
  if (!plan) return no("the two scenes are not node-compatible");
  if (!worthUpdating(plan, it.scene.nodes.length))
    return no("too much of the chart changed to be worth writing shape by shape", {
      changed: plan.changed.length,
      of: it.scene.nodes.length,
    });
  // Only shapes the host CONFIRMED. `isLive` is the same test the delete path
  // uses before touching anything, and for the same reason: writing to a shape
  // the host would not answer for is how an update comes to edit something that
  // is not ours.
  // A grouped chart's shapes ALL came out of the group's collection, so they are
  // confirmed by having an id; an id-resolved parts list is confirmed by not
  // being a null object. Using the null-object test on a collection item refuses
  // every write to a grouped chart, which is how this was first written.
  const confirmed = anchor ? isConfirmedMember : isLive;
  if (plan.changed.some((n) => !confirmed(shapes[n])))
    return no("the host would not confirm every shape that had to change", { changed: plan.changed.length });
  // WHAT IS ACTUALLY ON THE SLIDE, asked of the shapes. Everything above vouches
  // for the scenes and the tags and for nothing a person can change by hand: the
  // member count survives a child brought to the front, a bar renamed in the
  // Selection Pane and a corner drag alike. `writesGeometry` because a resize
  // only does damage to a shape whose geometry is written — a retitle, a recolour
  // or a font change leaves a stretched chart consistently stretched, and
  // redrawing for it would throw the person's resize away for nothing.
  const writesGeometry = plan.parts.some((p) => p.includes("box"));
  const read = checkShapesAgainstScene(prev, liveShapes, { sizes: writesGeometry });
  if (read.off)
    return no(
      read.off.what === "name"
        ? "a shape carries another node's name, so the group was reordered and its order no longer maps to the scene"
        : "the chart was resized since it was drawn, so writing its changed shapes at the stored config's size would mix two scales",
      { at: read.off.index, node: read.off.node, expected: read.off.expected, found: read.off.found },
    );
  if (byGroup && writesGeometry)
    return no(
      "the chart was resized since it was drawn — its members did not say how big they are, so the group's own box did, and writing its changed shapes at the stored config's size would mix two scales",
      { scale: { x: byGroup.x, y: byGroup.y } },
    );
  const { dx, dy } = frameOrigin(opts);
  // Whether this edit can have moved the corner the origin tag is measured from.
  // That corner is the tagged shape's own left/top: the GROUP's for a grouped
  // chart, which is the bounding box of its members, and node 0's otherwise.
  const cornerMayMove =
    !!it.target.origin &&
    (anchor ? writesGeometry : plan.changed.some((n, k) => n === 0 && plan.parts[k].includes("box")));
  let landed: EditTarget = it.target;
  try {
    // IN CHUNKS, because what this host refuses is size, not share.
    //
    // `UPDATE_SHARE_LIMIT` is a proxy: it caps how much of a chart may change,
    // to keep the write small. Round 150 showed what happens when the proxy is
    // loosened without the thing it stands for changing — eight charts writing
    // eighteen shapes apiece crashed PowerPoint on all seven attempts, at
    // 255-284s. Nine shapes apiece, at 0.6, is measured safe and 31s faster.
    //
    // This project solved the same problem once before by chunking rather than
    // by a threshold: the demo deck renders one `PowerPoint.run` PER SLIDE
    // because four dense charts piled 400-500 shapes into one context (#112).
    // So bound the write directly, and let the share limit stop being the thing
    // holding the host up.
    //
    // A PARTIAL WRITE IS SAFE HERE, and only because of where this sits. A
    // chunk that throws leaves the chart half-updated and returns false, and
    // the caller's next move is the redraw — which deletes every one of those
    // shapes and draws the whole chart again. Nothing has been deleted at this
    // point, which is the same reason the whole attempt is made before the
    // delete rather than after it.
    //
    // THE TAGS RIDE THE LAST CHUNK when nothing is read back after them (the corner
    // cannot have moved, so `cornerMayMove` is false): they are queued behind that
    // chunk's writes in the same sync, one sync fewer per retitle or recolour. That
    // leans on the host running a batch's commands IN ORDER, so a write that fails
    // stops the tags queued after it and the redraw below starts clean. Unverified on
    // a real host (no round has been run); the fake applies commands as they are
    // queued and cannot show it.
    const tagsRideLast = !cornerMayMove && plan.changed.length > 0;
    const tagData = it.opts.tagData;
    const queueTags = () => {
      old.tags.add(CHART_TAG, tagData);
      old.tags.add(CHART_SCENE_TAG, sceneFingerprint(it.scene));
      applyAltText(old, opts);
    };
    for (let i = 0; i < plan.changed.length; i += IN_PLACE_WRITES_PER_SYNC) {
      for (let k = i; k < Math.min(i + IN_PLACE_WRITES_PER_SYNC, plan.changed.length); k++)
        applyNodeInPlace(shapes[plan.changed[k]], it.scene.nodes[plan.changed[k]], dx, dy, opts, plan.parts[k]);
      if (tagsRideLast && i + IN_PLACE_WRITES_PER_SYNC >= plan.changed.length) queueTags();
      syncsHere++;
      await timedSync(context, "updating the shapes a chart actually changed", syncMs);
    }
    // The tags LAST: after the shapes they describe, in their own sync, or (see
    // `tagsRideLast`) queued behind the last chunk's writes. They are what makes the
    // chart re-editable, so committing them before those shapes would leave a chart
    // whose config claims an edit its shapes have not taken.
    // THE ALT TEXT IS PART OF WHAT THE EDIT CHANGED, and neither the differ nor
    // the fingerprint can say so: `Scene.title` and `Scene.desc` are not nodes.
    // A retitle or a renamed category is a correct in-place write that left the
    // chart announcing its old title and old categories to a screen reader, while
    // the redraw route rewrites both. Unconditional, as the redraw is, and queued
    // after the tags. Gated and wrapped inside `applyAltText`, for the reason
    // given there.
    if (!tagsRideLast) queueTags();
    // Read in THIS sync, which runs after every geometry write has committed, so
    // the group's box is the one the edit left rather than the one before it.
    if (cornerMayMove) old.load("left,top");
    if (!tagsRideLast) {
      syncsHere++;
      await timedSync(context, "writing the chart's tags after an in-place update", syncMs);
    }
    if (cornerMayMove) {
      const moved = cornerAfterEdit(it.target, old, dx, dy);
      if (moved === "unreadable")
        return no(
          "the host would not say where the chart's corner is after the edit, so its origin tag cannot be kept true",
        );
      if (moved) {
        // Only when the corner really moved (the tag is otherwise untouched: it is
        // stable while nobody moves the chart, and a pure drag needs no rewrite
        // because `frameOriginAt` already follows it). Its own sync, after the
        // config and fingerprint, for the reason they are after the shapes.
        old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([dx, dy, moved.left, moved.top]));
        syncsHere++;
        await timedSync(context, "writing the chart's origin tag after an in-place update", syncMs);
        landed = moved;
      }
    }
  } catch (err) {
    trace("draw", "in-place update refused — redrawing instead", {
      changed: plan.changed.length,
      of: it.scene.nodes.length,
      error: errorText(err),
      host: seen.host,
    });
    return false;
  }
  // `changed` and `of` ONLY. This used to also report
  // `saved: nodes * 2 - changed`, a cost model asserting that a redraw costs two
  // host calls per node and an in-place write one call per changed node.
  //
  // The host's own statement list refutes the second half. Writing ONE node
  // emitted roughly twenty statements — left, top, width, height, fill,
  // fill.clear, lineFormat, textFrame, textRange, text, wordWrap, four font
  // properties, paragraphFormat, name, tags — so "1 call" was never true, and
  // nothing ever measured the first half either. Taken at face value the
  // formula says an in-place update is cheaper whenever `changed < 2 * total`,
  // which is ALWAYS, and that contradicts `UPDATE_SHARE_LIMIT` sitting beside
  // it — itself documented as untuned. Two unmeasured numbers disagreeing.
  //
  // A benefit nobody measured should not be printed as data. `changed` of `of`
  // is the measurement; anyone reading "1 of 24" can see the saving without
  // being told a number for it.
  /**
   * `syncs` HERE MEANS THIS CHART'S SYNCS, and `syncs` on the deck-scan lines
   * means the ROUND'S RUNNING TOTAL. One key, two quantities.
   *
   * Nothing is wrong with either number; the collision is. A query that takes
   * the last `syncs=` in a crash record mixes them and comes out bimodal —
   * median 2, p75 1900 — which is two populations, not a distribution. That
   * cost two wrong readings on 2026-09-09 before the third one scoped to the
   * message and got the answer.
   *
   * ANY QUERY ON THIS KEY MUST SCOPE TO THE MESSAGE. Renaming this one would be
   * cleaner and is deliberately not done: 400 archived rounds carry it, and a
   * rename buys tidiness at the price of comparing them.
   */
  trace("draw", "updated only the shapes that changed", {
    changed: plan.changed.length,
    of: it.scene.nodes.length,
    // Measured, not inferred. `changed` of `of` says how much work was skipped;
    // this says what the work that remained actually took. Together they are the
    // only numbers from which the threshold above could ever be tuned.
    ms: Date.now() - startedAt,
    // WHICH SLIDE, because without it one open question cannot be answered by any
    // number of rounds.
    //
    // Round 198 timed `same scale across the deck` and chart 1/8 cost 39355ms
    // against ~18000ms for charts 4/8-8/8 at identical `changed` and `of` — about
    // 21s of excess on the first chart of a run. Two explanations survive its own
    // data. "The first update after a deck scan is cold" is NOT one of them: the
    // three single-chart updates elsewhere in that round began 1020ms, 581ms and
    // 3243ms after a scan — nearer one than chart 1/8 was — and every one landed
    // on the fit with no excess at all.
    //
    // What is left is position in the run, which the `chart` field above already
    // carries, and THE SLIDE ITSELF: a chart on a slide holding more shapes costs
    // more to touch, which this file measures elsewhere at 4.7x. Without the id
    // those two are indistinguishable however long the loop runs.
    slideId: it.target.slideId,
    // How many syncs THIS update issued. With `IN_PLACE_WRITES_PER_SYNC` at 6,
    // a chart changing 18 shapes should always issue 3 write syncs plus 1 for
    // the tags — first chart or not — so if the first chart is dearer at the
    // same count, its syncs are SLOWER rather than more numerous.
    //
    // `contextSyncs` is deliberately gone rather than shipped reading 0: the
    // global counter cannot see this path at all, and a field that is always
    // zero is read as a measurement of zero.
    syncs: syncsHere,
    // How many syncs the shared context had already spent before this chart.
    // Counted locally as well, so a future blindness in the WeakMap shows up as
    // a DISAGREEMENT between the two rather than as a quiet zero.
    contextSyncs: syncsAtStart,
    // In order. The last one carries the tags — the config's, or the origin tag's
    // when the edit moved the chart's corner; with `tagsRideLast` it is the last
    // shape chunk — and the ones before it are the shape writes, `IN_PLACE_WRITES_PER_SYNC` at a time.
    syncMs,
    // WHAT THE SHAPES WERE ASKED BEFORE ANYTHING WAS WRITTEN. `checkShapesAgainstScene`
    // returns no disagreement both when every shape agreed and when the host
    // answered for none of them, and a success line that cannot tell those apart
    // would read a host that never answers as a host that always agrees. These
    // are the counts compared: 24 names on a 24-node chart is a checked mapping,
    // 0 is an unchecked one.
    checked: { names: read.names, sizes: read.sizes },
    // AND WHAT THE HOST ACTUALLY RETURNED, because `checked` cannot say why it
    // counted nothing. Zero names is a chart the deck builder drew (default
    // names are no evidence), a host that withheld them, or a read that threw;
    // zero sizes is an edit that wrote no geometry and so never asked. The raw
    // readings, and how many of the shapes answered each, tell those apart.
    host: seen.host,
  });
  return landed;
}

/**
 * The style this DECK carries, or null when it carries none.
 *
 * The style file otherwise lives in `localStorage`, which follows the browser
 * rather than the presentation — so a branded deck sent to a colleague drew
 * with their defaults, and every chart they added drifted further. A
 * presentation-scoped custom XML part travels with the file, which is what the
 * sharing case needs and what a shape tag cannot do at deck scope.
 *
 * Requires PowerPointApi 1.7 (`customXmlParts`). Returns null on an older host,
 * on a deck with no part of ours, and on any refusal — every caller treats null
 * as "this deck says nothing", which leaves the user's own style in force. It
 * never throws: a style is a preference, and losing one must not stop a draw.
 */
export async function readDeckStyle(): Promise<DeckStyle | null> {
  return (await readDeckStyleWithReason()).style;
}

/**
 * The same read, saying WHY it came back with nothing.
 *
 * `null` meant three different things and one of them is a lie. A deck that
 * carries no style, a host too old to store one, and a read that FAILED all
 * arrived as the same value — and `style-from-deck` awaits this, so a failed
 * read told the user "This deck carries no style — using yours" about a deck
 * that may well carry one.
 *
 * ROUND 089 IS WHY THIS EXISTS, on the day #583 merged: `reading the deck's
 * style` hung for the full 90s budget on the real host — a trace signature never
 * seen in the 64 rounds before it. The host was NOT wedged: it answered
 * `listing the deck's slides` in 44ms, 89 seconds into this call's own wait.
 * One call stuck, the host fine — see `stallShape`. The pane-load caller is
 * fired and forgotten and was unharmed; the button would have reported an
 * absence it had not established.
 *
 * `unreadable` covers the throw and the timeout. A host too old to have the API
 * is NOT unreadable — that deck genuinely carries no style, and saying so is
 * accurate rather than evasive.
 *
 * IT DOES NOT COVER A DECK HOLDING TWO PARTS, and this comment claimed it did
 * for one day. `@types/office-js` is explicit that `getOnlyItemOrNullObject`
 * returns null for anything other than exactly one item — it is `getOnlyItem`
 * that raises `GeneralException` on "no items or more than one". So a deck that
 * has somehow accumulated two styles reads here as carrying NONE, quietly, and
 * no branch in this function can tell that apart from an unbranded deck. The
 * test fake used to throw for that case and the claim was written from the fake.
 * `writeDeckStyle`'s delete-then-add is what keeps the state from arising.
 */
/**
 * ONE CHEAPER QUESTION, asked only once the real read has already failed.
 *
 * Rounds 089 and 090 both show `reading the deck's style` using its whole budget
 * and never answering, and the round file cannot say WHICH part of it hung: the
 * namespace lookup, `getOnlyItemOrNullObject`, the `load`, and `getXml` are all
 * queued into ONE batch, so one sync covers all four and the trace can only
 * report the sync.
 *
 * `getCount()` on the same scoped collection needs the namespace lookup and
 * nothing else. So:
 *
 *   it answers    -> the collection is reachable and the fault is in
 *                    getOnlyItemOrNullObject / load / getXml
 *   it also hangs -> the whole customXmlParts surface is unreachable here, and
 *                    #583 cannot work on this host at all
 *
 * Either way the next round decides it, which two rounds so far could not.
 *
 * Costs nothing on a healthy pane: it runs only after a failure, on its own
 * short budget, and it can never throw out of here — a diagnostic that breaks
 * the path it is diagnosing is worse than no diagnostic.
 */
let deckStyleVerdict: { message: string; data: Record<string, unknown> } | null = null;

/**
 * What the deck-style read last concluded, replayed when a round begins.
 *
 * THE READ HAPPENS BEFORE THE ROUND DOES. It fires from `Office.onReady`, and
 * once its budget dropped from 90s to 10s its failure — and this probe's whole
 * answer — landed during the driver's setup, BEFORE tracing is on. Round 091 is
 * the proof: not one deck-style line in 529 entries, on a build where the probe
 * exists, and the staked prediction came back `undetermined  neither line
 * appeared`.
 *
 * That is a fix making its own subject invisible, which is worth more care than
 * the fix was. So the conclusion is remembered and re-emitted verbatim at round
 * start, where the archive can see it and the ledger can judge it.
 */
export function replayDeckStyleVerdict(): void {
  if (!deckStyleVerdict) return;
  trace("deck-style", deckStyleVerdict.message, { ...deckStyleVerdict.data, observedBeforeTheRound: true });
}

/** Test-only: forget what the last read concluded. */
export function _resetDeckStyleVerdictForTest(): void {
  deckStyleVerdict = null;
}

async function probeWhyDeckStyleFailed(failedAt: string): Promise<void> {
  try {
    await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: { getByNamespace(ns: string): { getCount(): { value: number } } };
        }
      ).customXmlParts;
      const count = parts.getByNamespace(DECK_STYLE_NS).getCount();
      await boundedSync(context, "counting the deck's style parts", deckStyleTimeoutMs());
      deckStyleVerdict = {
        message: "the namespace IS reachable — the fault is further in",
        data: {
          parts: count.value,
          // WHICH CALL, READ OFF THE FAILURE — not asserted. This field used to
          // be the fixed string "getOnlyItemOrNullObject/load/getXml is what
          // hung". That was true while the read was ONE batch, and became a LIE
          // the moment the read gained a `getCount` of its own: round 098 still
          // printed it on a build where the count runs first, so the sentence no
          // longer described anything the instrument had observed.
          //
          // A conclusion hardcoded into an instrument is not evidence, and this
          // one was mine.
          failedAt,
        },
      };
      trace("deck-style", deckStyleVerdict.message, deckStyleVerdict.data);
    });
  } catch (err) {
    deckStyleVerdict = {
      message: "the namespace is unreachable too",
      data: {
        failedAt,
        error: errorText(err),
        meaning: "the whole customXmlParts surface is not answering on this host, not one call in it",
      },
    };
    trace("deck-style", deckStyleVerdict.message, deckStyleVerdict.data);
  }
}

/**
 * Spend the bad first custom-XML call, on purpose, before anything needs one.
 *
 * SEVEN ROUNDS SAY THE FIRST `customXmlParts` CALL AFTER A PANE LOADS FAILS AND
 * THE SECOND WORKS. The diagnostic probe is the proof and always has been: it is
 * the SECOND call, in a fresh context, and it has answered on every round it ran
 * — including round 104, where the read failed at `counting the deck's style
 * parts` and the probe counted the same namespace successfully moments later.
 *
 * The obvious fix — retry inside the read — was tried in #602 and the rounds
 * took it back in #603: two rounds either side of that commit, and the probe
 * went from answering every time to failing. The read's own retry SPENT the good
 * second call and left the probe third.
 *
 * So the bad call is spent here instead, where nothing is waiting on the answer
 * and nothing else is measuring it. One cheap `getCount` whose result is thrown
 * away, before the real read is issued — which makes the real read the second
 * call, the one this host answers.
 *
 * It cannot throw: failing is what it is FOR. On a host without the bug it costs
 * one cheap count at pane load and changes nothing else.
 */
export async function warmCustomXmlSurface(): Promise<void> {
  if (!supports("1.7")) return;
  try {
    await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: { getByNamespace(ns: string): { getCount(): { value: number } } };
        }
      ).customXmlParts;
      parts.getByNamespace(DECK_STYLE_NS).getCount();
      await boundedSync(context, "warming the custom XML surface", deckStyleTimeoutMs());
    });
  } catch {
    /* EXPECTED. This call exists to be the one that fails. */
  }
}

export async function readDeckStyleWithReason(): Promise<{ style: DeckStyle | null; unreadable: boolean }> {
  if (!supports("1.7")) return { style: null, unreadable: false };
  // TWICE, BECAUSE THE FIRST CUSTOM-XML CALL AFTER A PANE LOADS DOES NOT WORK.
  //
  // Six rounds say so and the diagnostic probe has been demonstrating the cure
  // the whole time without anyone noticing — it opens a FRESH context and asks
  // the same question, and it has answered every single time it ran:
  //
  //   089, 090  first call = getOnlyItemOrNullObject+load+getXml   hung, 90s
  //   096, 097  same                                               hung, 10s
  //   098, 100  first call = getCount (after counting first)       sync resolved,
  //                                                                value NOT loaded
  //   the probe (always the SECOND call)                           answered, always
  //   manual clicks with the pane long up (round 092)              428ms
  //
  // The failure changes shape with whatever the first call happens to be, which
  // is why it read as two different bugs: a hang while the first call was the
  // item read, and `The value of the result object has not been loaded yet` once
  // counting moved to the front. Same fault, different victim.
  //
  // So this is not a timeout to be tuned. It is one bad call at pane start, and
  // the answer is to spend it: attempt, and on any failure attempt once more in
  // a new context. `attempt()` is the whole read, so the retry re-runs the
  // count-first guard too.
  // REVERTED 2026-08-20, ON THE EVIDENCE THE RETRY ITSELF PRODUCED.
  //
  // The retry shipped in #602 and the very next pair took it back. Two rounds on
  // each side of that one commit, and nothing else changed:
  //
  //     096-099  pre-retry            probe: the namespace IS reachable
  //     100, 101 count-first, no retry probe: the namespace IS reachable
  //     102, 103 WITH the retry        probe: the namespace is UNREACHABLE too
  //
  // The probe had answered on every round it ever ran — that was the whole
  // evidence for "the second call works" — and it stopped answering the moment
  // the read started making two calls of its own before it. The plain reading is
  // that the read's retry SPENDS the good second call, and the probe, now third,
  // gets the same nothing the first one did. A trace line appearing where none
  // did is one of the two readings this project treats as real, and this one has
  // a pair on each side.
  //
  // So the read attempts ONCE. The retry is not merely "not a cure": on this
  // host it moved the failure from one call to the whole surface, and on the
  // interactive path it made a person wait two budgets instead of one before
  // being told.
  //
  // What survives from #602 is the diagnosis it was built on — the first
  // customXmlParts call after a pane loads is the one that fails — and the
  // instrument honest enough to show the retry backfiring. Spending the bad call
  // is still the right shape; doing it INSIDE this read is not, because the read
  // is what the probe measures. Somewhere earlier in pane start, once, is the
  // version worth trying next.
  return await attemptDeckStyleRead();
}

async function attemptDeckStyleRead(): Promise<{ style: DeckStyle | null; unreadable: boolean }> {
  try {
    return await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: {
            getByNamespace(ns: string): {
              getCount(): { value: number };
              getOnlyItemOrNullObject(): PowerPoint.CustomXmlPart;
            };
          };
        }
      ).customXmlParts;
      const scoped = parts.getByNamespace(DECK_STYLE_NS);
      // COUNT FIRST, AND DO NOT ASK FOR AN ITEM THAT IS NOT THERE.
      //
      // Rounds 096 and 097 — a pair on one build — both recorded the same thing
      // through the failure probe: `getByNamespace(...).getCount()` ANSWERS,
      // reports `parts: 0`, and it is `getOnlyItemOrNullObject` / `load` /
      // `getXml` that then never returns. So the call that hangs on this host is
      // the one asking for the only item of an EMPTY collection — which is the
      // state every unbranded deck is in, i.e. every pane load in the wild.
      //
      // The empty case now never reaches that call. It costs one extra round
      // trip on a deck that DOES carry a style, and buys not hanging on a deck
      // that does not. The old comment argued the other way ("splitting them
      // costs a round trip on every pane load") — correct about the cost, and it
      // was paying it against a call that could hang for the whole budget.
      //
      // More than one part reads as "no style", which is the documented contract
      // for `getOnlyItemOrNullObject` (`@types/office-js`: exactly one item, or
      // null) and now does not depend on it: the count settles it here.
      const count = scoped.getCount();
      await boundedSync(context, "counting the deck's style parts", deckStyleTimeoutMs());
      // SUCCESS IS RECORDED TOO, and it has to be. The probe writes only when
      // the read FAILS, so an empty `deck-style` scope in a round file could mean
      // the read answered — or that it never ran at all. Round 106 landed exactly
      // there: zero entries, the staked claim `held`, and no way to tell a cure
      // from silence.
      //
      // That is this project's own house defect pointed the other way: absence
      // of a failure line read as evidence of success. So the read says when it
      // worked, and the round carries a positive statement instead of a gap.
      deckStyleVerdict = {
        message: "the deck-style read answered",
        data: { parts: count.value, at: "counting the deck's style parts" },
      };
      if (count.value !== 1) return { style: null, unreadable: false };
      const part = scoped.getOnlyItemOrNullObject();
      part.load("id");
      const xml = part.getXml();
      await boundedSync(context, "reading the deck's style", deckStyleTimeoutMs());
      if ((part as unknown as { isNullObject?: boolean }).isNullObject) return { style: null, unreadable: false };
      return { style: styleFromXml(xml.value), unreadable: false };
    });
  } catch (err) {
    // A deck holding SEVERAL parts in our namespace lands here too:
    // `getOnlyItemOrNullObject` refuses rather than picking one, and picking one
    // is exactly what nothing here should do — two answers to "what is this
    // deck's style" is a question for a person.
    //
    // And so does the timeout rounds 089 and 090 recorded. Both are "we cannot
    // tell you", which is the one thing this used to be unable to say.
    // The operation the bounded sync names, so the probe reports WHICH call
    // failed instead of asserting one. `boundedSync` puts it in the message as
    // `at=<what>`; anything else is passed through verbatim rather than guessed.
    const at = /at=([^|]+)/.exec(errorText(err))?.[1]?.trim() ?? errorText(err).slice(0, 80);
    await probeWhyDeckStyleFailed(at);
    return { style: null, unreadable: true };
  }
}

/**
 * Write this deck's style, or clear it when handed nothing.
 *
 * Replaces the existing part rather than adding a second, because
 * `getByNamespace(...).getOnlyItemOrNullObject()` — the read above — refuses a
 * collection holding two, and a deck that has quietly accumulated three styles
 * has no style at all.
 *
 * Returns false when the host is below PowerPointApi 1.7 or refuses the write,
 * so the pane can say the deck was not updated rather than implying it was.
 */
export async function writeDeckStyle(style: DeckStyle | null): Promise<boolean> {
  if (!supports("1.7")) return false;
  try {
    return await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: {
            getByNamespace(ns: string): { items: PowerPoint.CustomXmlPart[]; load(p: string): void };
            add(xml: string): PowerPoint.CustomXmlPart;
          };
        }
      ).customXmlParts;
      const scoped = parts.getByNamespace(DECK_STYLE_NS);
      scoped.load("items/id");
      await boundedSync(context, "reading the deck's style parts", READBACK_TIMEOUT_MS);
      // Every one of them, not just the first: a deck that already carries two
      // is a deck the read above cannot answer for, and leaving one behind
      // would keep it that way.
      for (const p of scoped.items) p.delete();
      if (!isEmptyStyle(style)) parts.add(styleToXml(style as DeckStyle));
      await boundedSync(context, "writing the deck's style", READBACK_TIMEOUT_MS);
      return true;
    });
  } catch {
    return false;
  }
}

/**
 * Read the presentation's theme accent colors (Accent1-6) from the current
 * slide's color scheme — the deck's actual corporate palette. Requires
 * PowerPointApi 1.10 (ThemeColorScheme); returns null on older hosts.
 */
export async function loadThemePalette(): Promise<string[] | null> {
  try {
    // Bounded, on the selection budget: it reads off the selected slide and is
    // one sync. On bare `ppRun` it had no deadline, so a quiet host left the
    // Use deck theme click with no answer and no feedback.
    return await boundedRun(
      "reading the deck's theme colours",
      async (context) => {
        const slide = context.presentation.getSelectedSlides().getItemAt(0);
        const scheme = (slide as unknown as { themeColorScheme: { getThemeColor(c: string): { value: string } } })
          .themeColorScheme;
        const accents = ["Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6"].map((a) =>
          scheme.getThemeColor(a),
        );
        await context.sync();
        const palette = accents
          .map((r) => r.value)
          .filter(Boolean)
          .map((c) => (c.startsWith("#") ? c : `#${c}`).toLowerCase());
        return palette.length >= 3 ? palette : null;
      },
      SELECTION_TIMEOUT_MS,
    );
  } catch {
    return null; // no selection, a host below PowerPointApi 1.10, or one that did not answer
  }
}
