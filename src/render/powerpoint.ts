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
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace, traceAbout } from "../core/trace";
import { loadedItems, loadedValue, queueNullCheck, untrack } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { DECK_STYLE_NS, type DeckStyle, isEmptyStyle, styleFromXml, styleToXml } from "../core/deck-style";
import type { InsertOptions, SlideThunk } from "./render-types";
import { ppRun } from "./host-run";
import { addSlides, blankLayoutTarget, lastAddsLost, resetAddsLost, slideCount } from "./deck-slides";
import {
  canInsertPicture,
  canInsertSlidesFromBase64,
  requirementSets,
  slotTagsLookUnpublished,
  supports,
} from "./host-support";
import { CHART_TAG, DEMO_SLOT_TAG, GROUP_NAME, isPlaceholderShape } from "./chart-tags";
import { needsPreGroupRefresh, renderShapesChunked, SHAPES_PER_SYNC_OFFSCREEN } from "./render-shapes";
import { groupAndTagAll } from "./group-tag";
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
import { isStopRequested } from "./run-stop";
import { hostFrictionCounts } from "./run-state";
import { namedShape } from "./named-shape";
import {
  COUNT_SETTLE_MS,
  deckStyleTimeoutMs,
  READBACK_PAGE,
  READBACK_TIMEOUT_MS,
  SELECTION_TIMEOUT_MS,
} from "./host-timing";
import { rescueGroupAndTag, retagSlideChart } from "./settle";
import { slideSize } from "./slide-size";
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
export { insertSceneIntoSlide, addSlideForChart, insertAgendaSlides } from "./insert-chart";
export {
  updateChartInSlide,
  targetWithNoTagResult,
  deleteShapesById,
  updateChartsInSlides,
  afterSettle,
} from "./update-chart";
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
export { keepResizedSize } from "./in-place";
export { applyNodeInPlace } from "./shape-draw";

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
