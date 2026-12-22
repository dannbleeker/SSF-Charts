/**
 * The demo deck: one chart per slide, stamped, drawn, grouped and reconciled.
 */
import { type ExpectedItem, NOT_COMPLETE_NAME } from "../core/reconcile";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace, traceAbout } from "../core/trace";
import type { InsertOptions, SlideThunk } from "./render-types";
import { ppRun } from "./host-run";
import { findBlankAddedSlides, newRunId, reconcileDeck, type ReconcileOutcome } from "./deck-reconcile";
import { addSlides, blankLayoutTarget, lastAddsLost, resetAddsLost, slideCount } from "./deck-slides";
import { supports } from "./host-support";
import { DEMO_SLOT_TAG } from "./chart-tags";
import { needsPreGroupRefresh, renderShapesChunked, SHAPES_PER_SYNC_OFFSCREEN } from "./render-shapes";
import { groupAndTagAll } from "./group-tag";
import {
  deadlinesFired,
  enterActiveRun,
  lastLateSync,
  lastLateSyncOwner,
  lastLateSyncSeq,
  waitForLateSync,
} from "./host-deadline";
import { isStopRequested } from "./run-stop";
import { hostFrictionCounts } from "./run-state";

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
    // Set by `addAndRenderItem` once THIS item's slide has landed.
    const own = { slideAdded: false };
    try {
      // Which item of how many, on every line this draw writes. The grouping
      // pass already reports a meaningful `index` because it sees the whole
      // batch at once; the draw batches never did, so a deck run's log had to
      // be read by adjacency.
      ({ created, grouped, tagged } = await traceAbout({ item: `${i + 1}/${items.length}` }, () =>
        addAndRenderItem(itemWithTag, tooDense, shapeCount, layout, own),
      ));
    } catch (err) {
      // Do NOT infer from here what landed. A throw means the sync we were
      // waiting on gave up, not that the host discarded the work: the commits
      // observed on PowerPoint web arrive minutes after the timeout that
      // abandoned them. Record the failure, leave the slide alone, and let the
      // settled pass decide — it is the only reader that sees the end state.
      lastError = err;
      status = "failed";
      // Stamp only a slide this ITEM added. `before` (the deck size when the
      // run started) cannot say so on its own: it kept the user's own slides
      // safe, but an item whose add was lost then stamped the PREVIOUS item's
      // finished slide, which is also past it. An item whose add never landed,
      // or whose add call itself threw, stamps nothing.
      if (own.slideAdded)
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
 * How long one demo item may take before the run stops trusting the host.
 *
 * Healthy items in this project's real runs land in 2-9 seconds. Sick ones
 * take 65-125. Thirty sits well clear of both, so this fires on a host that
 * is genuinely struggling rather than on one that is merely busy.
 */
const SICK_ITEM_MS = 30_000;
