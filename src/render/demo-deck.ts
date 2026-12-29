/**
 * The demo deck: one chart per slide, stamped, drawn, grouped and reconciled.
 */
import { READBACK_TIMEOUT_MS } from "./host-timing";
import { say } from "./said";
import { type ExpectedItem, NOT_COMPLETE_NAME } from "../core/reconcile";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace, traceAbout } from "../core/trace";
import type { InsertOptions, SlideThunk } from "./render-types";
import { ppRun } from "./host-run";
import { findBlankAddedSlides, newRunId, reconcileDeck, type ReconcileOutcome } from "./deck-reconcile";
import { addSlides, blankLayoutTarget, lastAddsLost, resetAddsLost, slideCount } from "./deck-slides";
import { supports } from "./host-support";
import { DEMO_SLOT_TAG } from "./chart-tags";
import { needsPreGroupRefresh, renderShapesChunked } from "./render-shapes";
import { groupAndTagAll } from "./group-tag";
import {
  deadlinesFired,
  enterActiveRun,
  lastLateSync,
  lastLateSyncOwner,
  lastLateSyncSeq,
  waitForLateSync,
  boundedSync,
} from "./host-deadline";
import { isStopped, isStopRequested } from "./run-stop";
import { hostFrictionCounts } from "./run-state";

/**
 * A chart above this many native shapes goes in as a picture instead: on PowerPoint web it may not finish inside the batch timeout,
 * and trying wastes ~45s. The densest charts (a filled area is one line per edge) run 100-200 shapes; the rest are well under.
 *
 * 105 admits the chart kinds measured to draw. `a big chart on a slide of its own` draws a WAFFLE of ~103 shapes, which failed 10 of
 * 12 times before the two-master fix and 1 of 35 after, so density at 103 is not what crashed the host. At its sample size a
 * sunburst is just under the line (admitted on its shape count, no draw of its own), and an area chart and a tile map are over it (never
 * drawn as shapes on a host, so still gated). Nothing this renderer produces lands in 104-105, so the raise never admits a chart denser than the 103 with completed draws
 * behind it. On the demo path an item over the budget is skipped and stamped, unless the run has degraded to pictures.
 *
 * The unit is a shape count, not a time: Microsoft's resource limits do not apply to a browser and `untrack()` does not exist in the
 * PowerPoint API (measured: `untrack-available-on-shape = no` over 383 rounds), so the only quantity an add-in controls is how many
 * shapes it sends.
 */
export const DEMO_SHAPE_BUDGET = 105;

/**
 * How long a demo item that gave up on a call waits to hear how that call ended, before moving on. Short, because observed late
 * answers arrive minutes after the timeout and no per-item wait can catch those without stalling the deck: it catches the ones already
 * in flight, and the rest are reported by the `a call we gave up on finally answered` trace.
 */
const LATE_ANSWER_WAIT_MS = 3_000;

/**
 * Should this chart go on as a picture even though nobody asked? Yes on exactly one host, for exactly one reason: PowerPoint on the web
 * has no resource limits (Microsoft's ceilings are scoped to Windows and Mac), so nothing throttles an add-in that asks too much and
 * the tab dies. A picture beats nothing: it carries the config tag, so the chart stays re-editable, and Explode turns it back on a
 * host that can take it. Pure and exported so the rule can be tested without a host.
 */
export function wantsAutoPicture(
  shapes: number,
  opts: { web: boolean; canPicture: boolean; alreadyPicture: boolean; budget?: number },
): boolean {
  if (opts.alreadyPicture || !opts.web || !opts.canPicture) return false;
  return shapes > (opts.budget ?? DEMO_SHAPE_BUDGET);
}

/**
 * Draw a bold red banner ACROSS THE TOP of a slide so an incomplete one is unmistakable. Deliberately a top strip: a stamp that lands
 * on a real chart (a mis-targeted skip once landed on the butterfly) must not destroy it. Best-effort styling: a host that lacks a
 * property skips it, the text still lands.
 */
async function stampSlide(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  title: string,
  detail: string,
): Promise<void> {
  // 672 wide: inside a 4:3 slide (720) as well as a 16:9 one.
  const box = (
    getSlide().shapes as unknown as {
      addTextBox(text: string, box: { left: number; top: number; width: number; height: number }): PowerPoint.Shape;
    }
  ).addTextBox(`${title} — ${detail}`, { left: 24, top: 12, width: 672, height: 46 });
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
  await boundedSync(context, "marking an unfinished slide", READBACK_TIMEOUT_MS);
}

/** Stamp the LAST slide from a FRESH context — used after a render poisoned its own. */
async function stampLastSlide(title: string, detail: string, ownedFrom = 0): Promise<void> {
  await ppRun(async (context) => {
    const count = context.presentation.slides.getCount();
    await boundedSync(context, "counting the slides", READBACK_TIMEOUT_MS);
    // "The last slide" is only OUR slide when this item's add landed: when the host swallowed it, stamping would deface the
    // previous item's finished slide.
    if (count.value < 1 || count.value <= ownedFrom) return;
    await stampSlide(context, () => context.presentation.slides.getItemAt(count.value - 1), title, detail);
  });
}

/** One item's outcome from a demo-deck insert — the raw material for self-check. */
export interface DemoResult {
  /** Chart shapes actually drawn (0 when skipped as too dense, or failed early). */
  created: number;
  status: "rendered" | "skipped" | "failed";
  /** Wall-clock time for this slide, ms. A value nearing BATCH_TIMEOUT_MS (45s) is
   *  a near-miss stall — the host was one hair from losing it. */
  ms: number;
  /** This item gave up on a call (a deadline fired inside it): known the instant the item ends, unlike `lateOutcome`. */
  abandoned?: boolean;
  /**
   * How the abandoned sync eventually resolved, when soon enough to be paired with the item that abandoned it. Only set on an
   * `abandoned` item, where empty means "not yet", not "nothing was outstanding": answers arrive minutes late and land in the `a call
   * we gave up on finally answered` trace and the pane's late-sync note.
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
   * The `POWERCHART_CONFIG` tag was written AND its sync committed: what this run believes it left on the slide. Recorded because the
   * settled readback has been seen to be WRONG (a 38-slide run read 20 tagged charts where the file carried 31): `tagged` true here
   * and false in the snapshot is a readback fault, the other way round is a lost write.
   */
  tagged?: boolean;
  /**
   * Slide-adds this item issued. Recorded rather than inferred from `status`: a too-dense item whose stamp sync is refused ends
   * "failed" having issued only ONE add. See `DemoReport.addsIssued`.
   */
  attempts: number;
}

/** A demo-deck insert's self-verification report. */
export interface DemoReport {
  /** This run's identity, the token written into every slot tag, so a run's report and the .pptx it produced join by lookup. */
  run: string;
  results: DemoResult[];
  /** How much the deck ACTUALLY grew (settled getCount, after − before). */
  slidesAdded: number;
  /**
   * How many slide-adds the run ISSUED: the sum of every item's `attempts`. `addsIssued - slidesAdded` counts the adds that did not
   * land; measuring against `results.length` reads 0 when a stray cancels a lost slide.
   */
  addsIssued: number;
  /**
   * How many of THIS run's `slides.add()` calls `addSlides` itself confirmed missing at a settled, fresh-context readback, even
   * after its retry rounds (module-scope `lastAddsLost`). Unlike `addsIssued - slidesAdded`, a stray cannot cancel it.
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
   * The end-of-run repair: what the deck held once the host settled, and what was fixed. Present only when `runOpts.reconcile`. Its
   * verdicts, not `results`, are the honest answer to "what did this run produce": `results` is written while the host is still
   * catching up and has been seen calling a chart failed that landed twice.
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
  /** The layout AND its master together: a layout sent without its master is a documented error on a deck with more than one. */
  target?: { layoutId: string; slideMasterId: string };
  resolved: boolean;
}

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

/**
 * Add one slide in a FRESH context and either render the item onto it, or — when
 * the scene is too dense for the web host — stamp a placeholder instead of
 * attempting it (which would burn the timeout and push the host toward a crash).
 * Returns the shapes drawn (0 when stamped). Throws on a host stall; the caller
 * decides whether to retry. A fresh context per call is what makes a retry safe —
 * the failed attempt's context is already discarded.
 */
async function addAndRenderItem(
  item: { scene: Scene; tagData?: string; slotTag?: string; pictureBase64?: string },
  tooDense: boolean,
  shapeCount: number,
  layout: LayoutRef,
  own?: { slideAdded: boolean },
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
    // No slide came back: `addSlides` hands out thunks only for adds that landed, so every add and retry round was dropped. Said as
    // such, rather than as the TypeError "getSlide is not a function" that the destructured `undefined` would throw. Per-item
    // recoverable: `runDemoDeck` records the item failed and moves on, and a run that loses EVERY item still rethrows.
    if (!getSlide) {
      throw new Error(say("PowerPoint did not add a slide for this chart — the host dropped the add and every retry."));
    }
    // This item's own slide exists from here on: a later failure may stamp it.
    if (own) own.slideAdded = true;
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
    };
    const drawn = await renderShapesChunked(context, getSlide, item.scene, opts);
    created = drawn.length;
    // Shapes are committed by now, so grouping cannot roll them back. `groupAndTagAll` re-fetches the shape collection before addGroup
    // when asked: the proxies in `drawn` came from earlier syncs, and the web host silently drops addGroup on stale proxies, leaving
    // the chart loose and untagged. `needsPreGroupRefresh` asks for any chart that will be grouped, and for a single degraded picture
    // (created in one sync and tagged in another, which the web host rejected with 5010), using the batch size this draw actually used.
    // Measured archive-wide: a chart that spanned batches grouped 353 of 452 times, one that fitted in a single batch 49 of 214.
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
   * Skip the DEMO_SHAPE_BUDGET check for this item: text-only scenes (title, contents, results) are cheap per shape and should always
   * be attempted, and the results slide is over budget precisely because there were failures to record.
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
   * Shapes this run may draw before it stops drawing them. PowerPoint on the web has no resource limits (Microsoft's documented
   * ceilings are scoped to Windows and Mac), so a runaway add-in kills the tab. Measured: every 12-item run (~400 shapes) survived and
   * every 37-item one (~1850) crashed the client. No number is published, so this is our own with margin, like SHAPES_PER_SYNC.
   */
  shapeBudget?: number;
  /**
   * This run's identity, written into every slot tag. Defaults to a fresh
   * one; supplied only by tests that need a predictable tag.
   */
  runId?: string;
}

/**
 * Testing aid: append one slide per item and render its chart, tagged so each
 * stays re-editable. Returns the indices of any items that were NOT drawn as a
 * real chart — skipped as too dense, or failed mid-render — the caller names
 * them so the user knows what to retry on its own. Every such slide is left with
 * a "NOT COMPLETE" stamp so a placeholder is never mistaken for a real chart.
 *
 * ONE `PowerPoint.run` per slide. A chart the host cannot finish (a dense area chart is ~200 native shapes) fails ALONE and is
 * reported instead of aborting the deck, and a timed-out sync leaves its context unusable, so recovery HAS to be a fresh context. Also
 * a chunk of four dense charts piled 400-500 shapes into one context, which the host tolerates worse. The per-slide sync ORDER still
 * holds (shapes commit before grouping), so a host lacking grouping never rolls back the chart. Requires PowerPointApi 1.3.
 */
export async function insertDemoDeck(
  items: DemoItem[],
  onProgress?: (done: number, total: number) => void,
  runOpts: DemoRunOptions = {},
): Promise<DemoReport> {
  // Reset so `addsLostAtCommit` reports only THIS run's confirmed losses.
  resetAddsLost();
  // Stamped into every slot tag, so the settled repair pass can tell this run's slides from an earlier run's in the same deck.
  const runId = runOpts.runId ?? newRunId();
  // Own the host calls this run makes, so a late answer from somebody else's stalled call is not read as this host drowning (see
  // lastLateSyncOwner). Restored rather than nulled, so an outer owner is not stomped.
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
    // Stop between items: an item boundary is where stopping costs nothing, since every slide so far is complete and the next is not
    // added. The run reports what it landed, so the reconcile pass still sees a truthful deck.
    if (isStopRequested()) {
      trace("draw", "deck run stopped by the user", { done: i, of: items.length });
      break;
    }
    const shapeCount = estimateOfficeShapes(items[i].scene);
    // Once the run has degraded, every remaining item goes on as a picture:
    // ONE shape, whatever the chart's native count. Asked for first, because
    // whether we have a picture is what decides the density question below.
    const degradedPicture = degradedAt !== undefined ? await runOpts.pictureFor?.(i).catch(() => undefined) : undefined;
    // The budget stops a wedge/polygon flood timing the host out; a picture is one shape, so a run that has already degraded must not
    // still skip its densest charts (measured: a 38-item run degraded at item 2 and then skipped six charts, which are the ones
    // picture mode exists for).
    const tooDense = !items[i].bypassBudget && !degradedPicture && shapeCount > DEMO_SHAPE_BUDGET;
    let created = 0;
    let grouped = false;
    let tagged = false;
    let status: DemoResult["status"] = tooDense ? "skipped" : "rendered";
    // One add per item. A second attempt, issued when the first's readback came back short, drew the same chart again on a new slide:
    // the readback ran while the host was still committing, so "short" was routinely wrong. The settled reconcile pass repairs from
    // evidence.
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
    // Set by `addAndRenderItem` once THIS item's slide has landed.
    const own = { slideAdded: false };
    try {
      // Which item of how many, on every line this draw writes.
      ({ created, grouped, tagged } = await traceAbout({ item: `${i + 1}/${items.length}` }, () =>
        addAndRenderItem(itemWithTag, tooDense, shapeCount, layout, own),
      ));
    } catch (err) {
      // Do NOT infer what landed from a throw: the sync we waited on gave up, the host did not necessarily discard the work (commits
      // on PowerPoint web arrive minutes after the timeout). Record the failure and let the settled pass decide.
      lastError = err;
      status = "failed";
      // Stamp only a slide this ITEM added: `before` alone cannot say so (an item whose add was lost stamped the PREVIOUS item's
      // finished slide, which is also past it).
      if (own.slideAdded)
        await stampLastSlide(
          "NOT COMPLETE",
          isStopped(err)
            ? "The run was stopped while this chart was drawn"
            : "PowerPoint stopped responding while drawing this chart",
          before,
        ).catch(() => {
          // The stamp is a note on the slide. The failure itself is in the report already, as `lastError`.
        });
    }
    // Read before anything is awaited below: a wait for a late answer must not
    // be charged to the item as drawing time.
    const ms = Date.now() - t0;
    const abandoned = deadlinesFired !== deadlinesBefore;
    // `lastLateSync` is read only for this item's own stall: an abandoned call reports its outcome AFTER its deadline, so reading it
    // straight through answered an earlier item's outcome, or a call from outside the run (`lastLateSyncOwner`). The settle gets a
    // bounded chance to land, and only an item that abandoned something waits. An empty `lateOutcome` on an `abandoned` item means "not
    // yet", not "never": the host often answers minutes late.
    if (abandoned) await waitForLateSync(LATE_ANSWER_WAIT_MS);
    const lateOutcome = abandoned && lastLateSync && lastLateSyncSeq !== lateSeqBefore ? lastLateSync : undefined;
    // Is the host still keeping up? The crash itself cannot be caught (the tab dies), so watch what precedes it. Measured: healthy
    // items land in 2-9 seconds, sick ones take 65-125, and the run that killed the client managed two slides in 458. Any one of these
    // means stop drawing shapes: a finished deck of pictures beats a dead session.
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
  // The deck's size at each boundary: a stamped stray slide past this range once went unowned and uncleaned.
  trace("demo", "run finished drawing", {
    before,
    after,
    slidesAdded,
    items: items.length,
    degradedAt,
    totalMs,
    // Every friction counter, cumulative for the pane's session (nothing resets them in production), so not a per-run figure.
    frictionSoFar: hostFrictionCounts(),
  });
  // The adds actually ISSUED, summed per item. Loss is `addsIssued - slidesAdded`, never `items.length - slidesAdded`: a stray from a
  // retry/fail cancels a lost slide against the latter (measured on a real run: 2 slides lost, reported 0).
  const addsIssued = results.reduce((n, r) => n + r.attempts, 0);
  // A whole deck lost to HOST errors (not just skipped-as-dense) is a real failure, so the pane says "Failed". If everything was
  // merely skipped there is no error to throw.
  if (items.length && results.every((r) => r.status !== "rendered") && lastError !== undefined) {
    throw lastError instanceof Error ? lastError : new Error(String(lastError));
  }
  // Repair pass, only now because only now has the host stopped moving: every inline check above races a commit that can land
  // minutes after the timeout that gave up on it (see `src/core/reconcile.ts`).
  let reconcile: ReconcileOutcome | undefined;
  // A stopped run is not repaired or judged: what it never attempted is not lost, and the read would stop at once.
  if (runOpts.reconcile && !isStopRequested()) {
    const expected: ExpectedItem[] = items.map((it, i) => ({
      slot: i,
      title: it.title ?? `Item ${i + 1}`,
      // A degraded item is one picture, not the scene's shape count: expecting the native count would compare a healthy slide against
      // a shape count nothing tried to put there, and `unmeasured` short-circuits the comparison on this host, so the error is invisible.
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
      // Every slide in [before, after) was added by THIS run, so an empty one with no slot tag is our own litter and safe to sweep.
      // The run token rides along: a slide the host filed outside the range is not trustworthy.
      { dropOrphanBlanks: true, run: runId },
    ).catch(() => undefined);
  }
  // Blank readback: added slides the host kept but left EMPTY, counted by position, since a scrambled deck breaks any positional item
  // mapping. Best-effort: a fault leaves blanksRead false. Skipped when the repair pass ran: its snapshot answers from the same settled
  // read, names the item, and has already deleted the empty strays this check would report.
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
 * slot tag claims. `complete` is false when the pass left shapes unread
 * (`outcome.unread`): a page it could not read contributes no slides, so the
 * list is not a claim that the rest are clean.
 */
export function blanksFromSnapshots(outcome: ReconcileOutcome): {
  positions: number[];
  items: { position: number; title: string | null }[];
  complete: boolean;
} {
  const deleted = new Set(outcome.plan.actions.filter((a) => a.kind === "delete").map((a) => a.index));
  const blank = outcome.snapshots.filter((s) => !deleted.has(s.index) && s.shapes === 0);
  return {
    positions: blank.map((s) => s.index + 1),
    items: blank.map((s) => ({ position: s.index + 1, title: s.title })),
    complete: !((outcome.unread ?? 0) > 0),
  };
}

/** How long one demo item may take before the run stops trusting the host: healthy items take 2-9 seconds, sick ones 65-125 (measured). */
const SICK_ITEM_MS = 30_000;
