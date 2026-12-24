import { buildPaneScene } from "./guarded-build";
import { insertOutcomeSentence } from "../core/insert-cost";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { buildDeckBase64 } from "../render/pptx-deck";
import { updateLeftOf, type UpdateAnswer, type UpdateLeft } from "../render/render-types";
import {
  canInsertSlidesFromBase64,
  chartPiecesLeft,
  chartsOnSlide,
  frameOriginAt,
  insertSceneIntoSlide,
  isStopped,
  isStopRequested,
  asStopped,
  removeOldChartIfBack,
  replaceSlideWithDeck,
  slideHoldsOnlyChart,
  slideSize,
  updateChartInSlide,
  mayNotMatchOf,
  withSlideDeselected,
  wreckageOf,
  type EditTarget,
  type UpdateWreckage,
} from "../render/powerpoint";
import { isTimeout } from "../render/host-deadline";
import { chartPicture, rasterizeScene } from "./chart-picture";
import {
  explainRefusedLookup,
  hostStalledHelp,
  refusedLookupSentence,
  remainsOf,
  sayChartRemoved,
  sayUntouchedRemains,
  shapesLeftSentences,
  sweepWreckage,
} from "./failed-draw";
import { adoptKeptSize, dropTarget, followTarget, paneStillHolds } from "./edit-target";
import { t } from "./i18n";
import { noMarksSentence } from "./no-marks";
import { state } from "./pane-state";
import { CHART_SETTINGS_GONE, markStopSaid, note } from "./status";

/** The slide swap kept the original because the user pressed Stop (see `SwapOutcome`). */
const STOPPED_SWAP_NOTE =
  "Stopped before the original was removed — both slides are kept; delete the one you don't want.";

/**
 * What follows "Nothing was changed" when the old chart is still there: a refused lookup says what the host would not do; a host that
 * stopped answering is told what helps, last (it may have lost changes it had acknowledged, and a refresh mends the page).
 */
function keptTail(stall: unknown): { refused?: string } {
  const refused = refusedLookupSentence(stall);
  if (!refused && !isTimeout(stall)) return {};
  return { refused: [refused ?? t("Try again."), isTimeout(stall) ? hostStalledHelp() : ""].filter(Boolean).join(" ") };
}

/** The old chart is as it was and so is its target: the note says nothing was changed, what a failed draw may have left, and to try again. */
function sayKept(swept: string[], refused?: string): void {
  // A refused lookup says what the host would not do (and ends on "Try again."); the host's own words are not in the note. A host
  // that stopped answering is told what helps, last: it may have lost changes it had acknowledged, and a refresh mends the page.
  const said = `${t("Nothing was changed: the chart on the slide is as it was.")} ${refused ?? t("Try again.")}`;
  note(insertOutcomeSentence(swept, said), "err");
}

/**
 * The swap built the new slide and kept the original: both slides stay. Nothing here can safely pick one — deleting the
 * wrong slide loses the user's notes, transitions or a co-author's content — so name it and let them.
 *
 * `stopped`: the Stop is what kept it, and the note says so, without the swap's other causes (PowerPoint refusing, no
 * answer, a co-author's change) and without the guard's own Stop sentence after it (it is marked said).
 * Otherwise the original was kept because PowerPoint would not remove it, did not answer in time, or it changed while
 * the new one was built (the swap rechecks before it deletes).
 */
function sayOriginalKept(began: EditTarget, stopped: boolean): void {
  dropTarget(began);
  if (stopped) {
    note(STOPPED_SWAP_NOTE, "err");
    markStopSaid();
    return;
  }
  note(
    "Rebuilt that slide, but the original was kept — PowerPoint would not remove it, did not answer in time, or someone changed it while the new slide was built. The chart is on the new slide; check the original before you delete it.",
    "err",
  );
}

/**
 * Updating the chart the pane is bound to, in place on its slide — and what to do
 * when PowerPoint will not redraw it in place (swap the slide, then fall back to
 * a picture). The pane's Update button and the auto-update timer both end here.
 */

/**
 * Whether the slide may be REPLACED because an update stalled, decided from a fresh read of which chart is on it (`chartsOnSlide`).
 *
 * Live (2026-12-23, trace s1): the new chart's shapes never landed, the repair stalled, the old chart was still whole, and the pane
 * replaced the slide anyway (speaker notes, transition and animation gone) with the chart at the default position. The slide is
 * replaced only when the whole deck was read and holds neither the old chart (id and draw nonce) nor a whole new one, and only for a
 * chart that is shapes: one drawn as a picture stays a picture (the swap builds native shapes), so it is never offered.
 *
 * Returns `"swap"` (offer it), `"no"` (do not, and go on down the ladder), `"kept"` when the old chart is as it was (no swap and no
 * picture: the note says nothing was changed and to try again), or the whole new chart's target when the redraw landed after all (a
 * success: only something after it threw).
 */
async function swapGate(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
  destroyed: boolean,
): Promise<"swap" | "no" | "kept" | EditTarget> {
  if (!canInsertSlidesFromBase64() || !opts.tagData || opts.pictureBase64) return "no";
  const seen = await chartsOnSlide(target, opts.tagData, estimateOfficeShapes(scene));
  // The new chart IS whole on the slide: the redraw landed and something after it threw.
  if (seen.fresh) return { ...seen.fresh, ...(seen.oldThere ? { oldNotRemoved: 1 } : {}) };
  if (seen.oldThere && !destroyed) return "kept";
  return seen.complete && !seen.oldThere && (await slideHoldsOnlyChart(target.slideId, target)) ? "swap" : "no";
}

/**
 * Update a chart in place without asking the live canvas to do the impossible.
 *
 * Redrawing a chart is the add-in's worst case on PowerPoint web: every shape
 * replaced, onto the one slide guaranteed to be on screen. A real run died on
 * the FIRST batch — "did not respond while drawing shapes 1-10 of 39". Three
 * attempts, least destructive first:
 *
 *  1. Look away and redraw. Selecting another slide puts the target
 *     off-screen and the selection is restored afterwards. Nothing is lost.
 *     (This does NOT buy a bigger batch: 40 shapes a sync never answered on the
 *     real host, 5 of 5, and the same shapes in tens landed every time.)
 *  2. Swap the slide. Generate a one-slide .pptx and replace the slide with
 *     it — one host call, no drawing at all. Only offered when a fresh read
 *     (`swapGate`) shows the slide holds neither the old chart nor a whole new
 *     one, because the replacement is a new slide and does not carry the old
 *     one's notes or transitions: while the old chart is whole it is kept and
 *     the user is told nothing was changed. The chart keeps its left and top.
 *     The user is told when a swap happens, since their edit target moves.
 *  3. Draw it as a picture. Never stalls, keeps the config tag so the chart is
 *     still re-editable and can be exploded back to shapes — but it is a
 *     raster, and that is a real cost, so it is the floor and not the default.
 */
async function updateChartResilient(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
): Promise<{
  next: EditTarget | null;
  swapped?: boolean;
  duplicated?: boolean;
  /** The swap kept the original because the user pressed Stop: both slides stay, and the cause is the Stop. */
  stopped?: boolean;
  picture?: boolean;
  /** The chart was re-drawn from scratch after a failed update destroyed it. */
  recovered?: boolean;
  /**
   * What the wreckage said stays of the OLD chart, when the picture fallback replaced a chart a failed redraw had
   * destroyed: the picture lands on the slide and these stay under it. The wreckage's own fields of `UpdateLeft` (a count
   * of the old chart's other shapes, that it could not be counted, that its delete was ignored or not confirmed), whole.
   */
  stayed?: Partial<UpdateLeft>;
  /** What the sweep of the failed redraw could not clear: its own sentences, kept because `stall` is not thrown here. */
  remains?: string[];
  /** The old chart is on the slide as it was (read fresh, id and nonce): nothing was changed, and the slide was not replaced. */
  kept?: boolean;
  /** For `kept`: the sentence for a host that refused an id lookup, or that stopped answering (then ending with what helps). */
  refused?: string;
  /** The host could not say whether the chart is still on the slide: it was left as it is, and `next` is null. */
  unconfirmed?: boolean;
  /** The shape is there and holds no chart settings: it was left as it is, `next` is null, and the chart may still be on the slide. */
  settingsGone?: boolean;
}> {
  let stall: unknown;
  /** Set by an update that could not confirm the chart is still there: nothing was touched, and nothing below may run. */
  const answer: UpdateAnswer = {};
  /**
   * What layer 1 destroyed before it failed, when it destroyed anything.
   *
   * Everything below used to assume the chart was still on the slide, and layer
   * 1's first act is to delete it — so once layer 1 had run at all, layer 2
   * disqualified itself on the litter and layer 3 re-resolved a shape id that
   * no longer existed and reported the chart "no longer on the slide". Three
   * fallbacks, none of them reachable, in exactly the case they are for.
   */
  let wreckage: UpdateWreckage | undefined;
  try {
    const next = await withSlideDeselected([target.slideId], () => updateChartInSlide(scene, target, opts, answer));
    if (answer.settingsGone) return { next: null, settingsGone: true };
    return answer.unconfirmed ? { next: null, unconfirmed: true } : { next };
  } catch (err) {
    console.warn("SSF Charts: in-place redraw stalled — trying the slide swap", err);
    stall = err;
    sayUntouchedRemains(err);
    // A chart an in-place write stopped on, and that a fresh read could not prove whole, may not match its data. None of the rungs below
    // may run over it: the swap would keep or replace a slide on the strength of "the old chart is whole", and the picture would turn
    // a possibly wrong chart into a picture of the new data. The note says so, and what to do (`mayNotMatchSentences`).
    if (mayNotMatchOf(err)) throw err;
    wreckage = wreckageOf(err);
  }

  // Clear the half-drawn chart before anything else draws over it. Whatever
  // comes next puts a whole chart back on this slide, and without the sweep the
  // user keeps the wreckage underneath it — the failure made visible twice.
  if (wreckage) await sweepWreckage(stall, wreckage);

  // A stop is not a stall, and the ladder below is for stalls. Every rung of it
  // exists to get the chart drawn by some other means — rebuild the slide,
  // rasterize it — which is the one thing a user who just pressed Stop has said
  // they do not want. Running it anyway would make Stop mean "draw this a
  // different way", and the slowest rungs would then run AFTER the cancel.
  //
  // The sweep above still happens: stopping mid-batch leaves the same debris a
  // stall does, and leaving it there would make Stop destructive.
  if (isStopped(stall)) throw stall;

  const gate = await swapGate(scene, target, opts, !!wreckage);
  if (gate === "kept")
    return {
      next: null,
      kept: true,
      ...keptTail(stall),
      ...(remainsOf(stall).length ? { remains: remainsOf(stall) } : {}),
    };
  if (gate !== "swap" && gate !== "no") return { next: gate };
  const swapOffered = gate === "swap";
  // A Stop pressed while the gate waited is not a "no" to try the next rung: the picture below is the one thing Stop
  // says it does not want. The error keeps what the stall carried (its wreckage), so the note says what happened to the chart.
  if (isStopRequested()) throw asStopped(stall);
  if (swapOffered) {
    try {
      note("Rebuilding that slide…", "busy");
      // At the frame the chart had (its left and top), not centred: the chart keeps its place, size and mode.
      const at = frameOriginAt(target, { left: target.left, top: target.top });
      const built = await buildDeckBase64([{ scene, title: "Chart", configJson: opts.tagData, at }], await slideSize());
      const swap = await replaceSlideWithDeck(target.slideId, built.base64, target);
      if (swap === "swapped") return { next: null, swapped: true };
      // The new slide landed; only the old one's removal failed. Falling
      // through to the picture layer here would rasterize the chart onto that
      // surviving original — leaving the user with the chart twice, once as
      // shapes and once as a picture, and a message saying it went fine. Stop
      // and say what happened instead.
      if (swap === "duplicated") return { next: null, duplicated: true };
      if (swap === "stopped") return { next: null, stopped: true };
    } catch (err) {
      console.warn("SSF Charts: slide swap failed — falling back to a picture", err);
    }
  }

  try {
    // Bounded: a canvas that never fires `onload` would otherwise hang the
    // update forever, which is a worse outcome than the stall we are already
    // recovering from.
    const png = await Promise.race([
      rasterizeScene(scene),
      new Promise<never>((_, reject) => setTimeout(() => reject(new Error("rasterizing timed out")), 10_000)),
    ]);
    // UPDATE only while there is something left to update. Once layer 1 has
    // deleted the chart, an update resolves a dead shape id, decides the user
    // must have deleted the chart themselves, and does nothing — which is how
    // the floor of this ladder came to report "that chart is no longer on the
    // slide" about a chart it had just removed. With the slide and the position
    // both known, drawing it back is an insert, and the picture makes it one
    // shape that no live canvas can stall on.
    const next = wreckage
      ? await insertSceneIntoSlide(scene, {
          ...opts,
          pictureBase64: png,
          slideId: wreckage.slideId,
          left: wreckage.at.left,
          top: wreckage.at.top,
        })
      : await updateChartInSlide(scene, target, { ...opts, pictureBase64: png }, answer);
    if (answer.settingsGone) return { next: null, settingsGone: true };
    if (answer.unconfirmed) return { next: null, unconfirmed: true };
    const stayed = wreckage ? await afterTheOldChartMayHaveComeBack(target, wreckage) : undefined;
    return {
      next,
      picture: true,
      recovered: !!wreckage,
      // The picture lands and the failure that led to it is discarded, so what it left on the slide has to ride out here.
      ...(stayed ? { stayed } : {}),
      ...(remainsOf(stall).length ? { remains: remainsOf(stall) } : {}),
    };
  } catch (err) {
    // Nothing left to try. Surface the host's own words rather than a
    // rasterizer error the user can do nothing about.
    console.warn("SSF Charts: picture fallback failed too", err);
    if (wreckage) sayChartRemoved(stall, wreckage);
    throw stall;
  }
}

/**
 * What the failed redraw left of the OLD chart, after asking whether the host undid its delete. A redraw whose draw timed out after an
 * answered delete can find the old chart on the slide again (the host rolls the uncommitted edit back), and "removed" read off the answer
 * to the delete was then false. The slide is asked in a fresh context (`removeOldChartIfBack`): back and taken out again is said
 * nothing of (the slide is as it should be); back and not confirmed gone, or not provable, is "may still be under the new one".
 */
async function afterTheOldChartMayHaveComeBack(target: EditTarget, w: UpdateWreckage): Promise<Partial<UpdateLeft>> {
  const left = updateLeftOf(w);
  if (!w.hostTimedOut) return left;
  const back = await removeOldChartIfBack(target);
  // Back and taken out again, confirmed in a sync of its own: whatever was said of it staying (counted off a listing taken after the
  // silence, or not confirmed) is no longer true.
  if (back === "removed") {
    const { oldNotRemoved: _n, oldUnconfirmed: _u, ...rest } = left;
    return rest;
  }
  return back === "still" || back === "unknown" ? { ...left, oldUnconfirmed: true } : left;
}

/** Whether the last `updateChartOnSlide` redrew the chart and had nothing to tell: Auto-update then takes away the refusal an earlier push left. */
let landedClean = false;
/** What the last `updateChartOnSlide` did to the slide besides its note: whether a chart was drawn, and whether old shapes or a slide stayed. */
let redrew = false;
let leftShapes = false;
/** What the redraw has to say, in red; nothing to say is a clean landing. */
function sayOutcome(said: string): void {
  if (said) note(said, "err");
  else landedClean = true;
}

/** Read once, and spent: Auto-update takes it before a push too, so a push that never reaches the update cannot read an earlier one's. */
export function takeUpdateLandedClean(): boolean {
  const was = landedClean;
  landedClean = false;
  redrew = false;
  leftShapes = false;
  return was;
}

/** What the push did to the slide: a chart was drawn; and shapes or a slide stay (the sweep's sentences, a kept original, the old chart's shapes). */
function recordOutcome(drew: boolean, swept: string[], slideKept: boolean, left: Partial<UpdateLeft>): void {
  redrew = drew;
  leftShapes = swept.length > 0 || slideKept || shapesLeftSentences(left).length > 0;
}

/** Read before `takeUpdateLandedClean`, which spends it: whether the push drew a chart, and whether it left shapes on the slide. */
export function peekUpdateOutcome(): { redrew: boolean; left: boolean } {
  return { redrew, left: leftShapes };
}

/**
 * The Update half of `runInsert`: redraw `began` (the chart the action started
 * with, read before its first await) from `cfg`, and say what happened to it.
 *
 * Every exit ends with a note or an adopted target — a silent return here would
 * leave the pane believing a chart is editable that is not. `sizeAtStart` is the
 * size the pane held when the action began, so a size the person TYPED while it
 * ran is not overwritten (see `adoptKeptSize`).
 */
export async function updateChartOnSlide(
  cfg: ChartConfig,
  began: EditTarget,
  sizeAtStart: { width: number; height: number },
): Promise<void> {
  const scene = buildPaneScene(cfg);
  // No marks to draw (all-zero or empty values): the redraw would delete the chart and leave the slide empty (a picture of
  // nothing too), then blame PowerPoint for the missing settings. Leave the chart as it is, before the picture is made.
  const nothing = noMarksSentence("update", scene, cfg);
  if (nothing) {
    note(nothing, "err");
    return;
  }
  const { png, warn } = await chartPicture(cfg, scene);
  // Adopt the target the update hands back. Every shape was replaced, so the
  // one we just used is dead: keeping it made the SECOND update resolve a
  // shape id that no longer existed, get filtered out as "the user deleted
  // this chart", and do nothing — silently. With auto-update on, that meant
  // only the first debounced push ever landed.
  const {
    next,
    swapped,
    duplicated,
    stopped,
    kept,
    refused,
    picture,
    recovered,
    stayed: stayedOver,
    remains,
    unconfirmed,
    settingsGone,
  } = await updateChartResilient(scene, began, {
    tagData: JSON.stringify(cfg),
    pictureBase64: png,
  }).catch((err: unknown) => {
    // AN UPDATE THAT THROWS AFTER ITS DELETE HAS NO CHART LEFT TO COME BACK TO.
    // `wreckageOf` is the proof: the renderer attaches it only once the old
    // shapes' delete has committed, and `updateChartResilient` has swept what
    // the redraw drew before it rethrows. The target still names the shape
    // that delete removed, so the next push resolved a dead id and said "that
    // chart is no longer on the slide" — after `guard` had said "Failed", or,
    // for a Stop, that anything drawn was kept. A throw WITHOUT wreckage is a
    // host that refused before touching the chart, whose target is still good.
    if (wreckageOf(err)) dropTarget(began);
    explainRefusedLookup(err);
    throw err;
  });
  // The shape under the target is there and holds no settings: not found, not gone, and nothing was done to it. Say what is
  // known, and that the slide is the place to look, because inserting again beside a chart that is still there makes a second one.
  if (settingsGone) {
    note(CHART_SETTINGS_GONE, "err");
    return;
  }
  // The host could not say whether the chart is still on the slide, and nothing was done to it: the target stays, and
  // "no longer on the slide" (below) is NOT said, because inserting it again would make a second one.
  if (unconfirmed) {
    note(
      t("PowerPoint would not confirm that chart is still on the slide, so it was left as it is. Try again."),
      "err",
    );
    return;
  }
  // The old chart's shapes the failed in-place redraw left under the picture that replaced it: said with every outcome.
  const stayed = stayedOver ?? {};
  // What the failed redraw's sweep could not clear goes with it (`updateChartResilient` kept it off the discarded error).
  const swept = remains ?? [];
  recordOutcome(!kept && !!(swapped || next || recovered), swept, !!(stopped || duplicated), { ...next, ...stayed });
  if (stopped || duplicated) return sayOriginalKept(began, !!stopped);
  if (kept) return sayKept(swept, refused);
  if (swapped) {
    // The chart is on a NEW slide, so the old target is dead. Say so rather
    // than leaving a stale target that makes every later push no-op.
    dropTarget(began);
    // Say what was LOST, not just what was done.
    //
    // A swap replaces the slide: the chart comes back, and anything the
    // slide carried that is not a shape does not. Speaker notes, the
    // transition, animations, slide-level formatting. The guard in front of
    // this checks the slide holds no other SHAPES, and that is all it can
    // check — Office.js offers no way to read notes at all (office-js#3269,
    // in backlog), so the add-in cannot see what it is about to discard and
    // cannot ask first.
    //
    // Which leaves telling the user afterwards. Losing a slide's notes is
    // survivable if you know it happened and silent data loss if you do not,
    // and this is the whole difference between the two.
    note(
      "Rebuilt that slide — PowerPoint would not redraw it in place. The chart is back, but the slide was " +
        "REPLACED, so any speaker notes, transition or animation on it are gone (undo restores them). " +
        "Select the chart to keep editing.",
      "err",
    );
    return;
  }
  if (next?.lost) {
    // Redrawn, and not something the pane can come back to. Two different
    // reasons, and neither may be kept as the live edit target: an untagged
    // chart cannot be re-opened at all, and a target whose shape id was never
    // read back names the shape this very update deleted — pushing to it
    // again would resolve a dead id, or a group member, and draw a second
    // chart over the first.
    //
    // Both used to print "Done." in green over a chart that was quietly no
    // longer editable, and the `no-config` half is the one a real host
    // produced: four charts in one run lost their config tag and nothing
    // said so.
    dropTarget(began);
    const lostText =
      next.lost === "no-config"
        ? "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable " +
          "from the pane. Undo (Ctrl+Z) restores the version that was."
        : "Redrawn, but PowerPoint would not say where the new chart landed, so the pane has lost track of it. " +
          "Click the chart and press Edit it to carry on.";
    note(insertOutcomeSentence([...shapesLeftSentences({ ...next, ...stayed }), ...swept], t(lostText)), "err");
    return;
  }
  if (next) {
    followTarget(began, next);
    // Only while the pane still shows THIS chart. Adopting `next` over a chart
    // the user opened mid-write re-pointed the pane, now showing B, at A's
    // redrawn shape — and the next push, manual or the timer's, wrote B's
    // config over A and never touched B.
    if (paneStillHolds(began)) {
      state.editTarget = next;
      // …and the size it was redrawn at, if the person had resized the chart,
      // unless they TYPED a size while this ran: that is a pending edit like
      // any other, and Explode learned to keep it (`keepPaneThroughExplode`).
      // Adopting over it lost the typed size, and with Auto-update on the
      // push the typing armed then sent the kept size instead.
      if (state.width === sizeAtStart.width && state.height === sizeAtStart.height) adoptKeptSize(next);
    }
    /**
     * THREE FACTS, AND TWO OF THEM USED TO BE UNREACHABLE.
     *
     * `updateChartResilient` returns `{ next, picture, recovered }` together
     * (see its `return { next, picture: true, recovered: !!wreckage }`), but
     * this ladder returned on the first match. So `recovered` — the chart was
     * DESTROYED by the failed in-place update and redrawn from scratch — was
     * only ever said when `next` was null, and the `warn` explaining a
     * too-dense chart was swallowed by an `else if` whenever the ladder had
     * fallen to a picture.
     *
     * `recovered` leads: "your chart was destroyed and rebuilt" outranks how
     * it was drawn, and it is the one a user would want to know about their
     * own document.
     *
     * The standalone `if (recovered)` below is untouched — it still handles
     * the `next === null` case it was written for, and its comment explains
     * why that case must be told apart from "gone".
     */
    const setbacks = [
      ...shapesLeftSentences({ ...next, ...stayed }),
      ...swept,
      // Not when the old chart stayed: the slide then holds the old chart AND the new one, and "from scratch" says it does not.
      recovered &&
        !stayed.oldNotRemoved &&
        !stayed.oldUnconfirmed &&
        t("PowerPoint would not redraw that chart in place, so it was redrawn from scratch."),
      picture && !png && t("Drawn as a picture — PowerPoint would not redraw the shapes."),
    ].filter((s): s is string => !!s);
    const said = insertOutcomeSentence(setbacks, warn ? t(warn) : "");
    sayOutcome(said);
    return;
  }
  if (recovered) {
    // The chart IS on the slide — redrawn from scratch after the in-place
    // update destroyed it — the host just would not tag it, so there is no
    // target to keep editing from. Distinguishing this from "gone" is the
    // whole point: telling the user to insert it again would give them two.
    dropTarget(began);
    note(
      insertOutcomeSentence(
        [...shapesLeftSentences(stayed), ...swept],
        t("Redrawn as a picture — PowerPoint would not redraw it in place. Select the chart to keep editing."),
      ),
      "err",
    );
    return;
  }
  return sayChartGone(began, scene);
}

/**
 * null means the target slide or shape is gone — nothing was written. The caller's guard saw an unchanged note and printed "Done."
 * in green, and the stale target kept the button reading "Update chart", so every later push (including every auto-update)
 * no-opped just as silently. Say so, and fall back to inserting a new chart.
 */
async function sayChartGone(began: EditTarget, scene: { width: number; height: number }): Promise<void> {
  dropTarget(began);
  // Ungrouped in PowerPoint: the group (and the settings on it) went, its shapes did not, and inserting again would draw a second chart.
  const n = await chartPiecesLeft({ ...began, width: scene.width, height: scene.height });
  if (n)
    note(
      "That chart looks ungrouped: its {n} shapes are still on the slide, but its settings went with the group. Delete them before you insert it again — grouping them again does not bring the settings back.",
      "err",
      { n },
    );
  else note("That chart is no longer on the slide — insert it again.", "err");
}
