import { buildPaneScene } from "./guarded-build";
import { insertOutcomeSentence } from "../core/insert-cost";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { buildDeckBase64 } from "../render/pptx-deck";
import type { UpdateAnswer } from "../render/render-types";
import {
  canInsertSlidesFromBase64,
  chartPiecesLeft,
  chartsOnSlide,
  frameOriginAt,
  isStopped,
  isStopRequested,
  asStopped,
  markUntouched,
  replaceSlideWithDeck,
  slideHoldsOnlyChart,
  slideSize,
  updateChartInSlide,
  mayNotMatchOf,
  withSlideDeselected,
  type EditTarget,
} from "../render/powerpoint";
import { isTimeout } from "../render/host-deadline";
import { chartPicture, rasterizeScene } from "./chart-picture";
import {
  explainRefusedLookup,
  hostStalledHelp,
  refusedLookupSentence,
  oldMayStay,
  type LeftOfAChart,
  remainsOf,
  sayUntouchedRemains,
  shapesLeftSentences,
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
  // With something left beside the chart, "nothing was changed" would deny it.
  const kept = swept.length
    ? t("The chart on the slide is as it was.")
    : t("Nothing was changed: the chart on the slide is as it was.");
  const said = `${kept} ${refused ?? t("Try again.")}`;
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
): Promise<"swap" | "no" | "kept" | EditTarget> {
  if (!canInsertSlidesFromBase64() || !opts.tagData || opts.pictureBase64) return "no";
  const seen = await chartsOnSlide(target, opts.tagData, estimateOfficeShapes(scene));
  // The new chart IS whole on the slide: the redraw landed and something after it threw.
  if (seen.fresh) return { ...seen.fresh, ...(seen.oldThere ? { oldNotRemoved: 1 } : {}) };
  if (seen.oldThere) return "kept";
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
  try {
    const next = await withSlideDeselected([target.slideId], () => updateChartInSlide(scene, target, opts, answer));
    if (answer.settingsGone) return { next: null, settingsGone: true };
    // A Stop came before the chart's turn: nothing was drawn, and the target handed back is the one it went in with.
    if (answer.untouched)
      throw markUntouched(asStopped(new Error("Stopped.")), { slideId: target.slideId, mayRemain: 0 });
    return answer.unconfirmed ? { next: null, unconfirmed: true } : { next };
  } catch (err) {
    console.warn("SSF Charts: in-place redraw stalled — trying the slide swap", err);
    stall = err;
    sayUntouchedRemains(err);
    // A chart an in-place write stopped on, and that a fresh read could not prove whole, may not match its data. None of the rungs below
    // may run over it: the swap would keep or replace a slide on the strength of "the old chart is whole", and the picture would turn
    // a possibly wrong chart into a picture of the new data. The note says so, and what to do (`mayNotMatchSentences`).
    if (mayNotMatchOf(err)) throw err;
  }

  // A stop is not a stall, and the ladder below is for stalls. Every rung of it
  // exists to get the chart drawn by some other means — rebuild the slide,
  // rasterize it — which is the one thing a user who just pressed Stop has said
  // they do not want. Running it anyway would make Stop mean "draw this a
  // different way", and the slowest rungs would then run AFTER the cancel.
  //
  if (isStopped(stall)) throw stall;

  const gate = await swapGate(scene, target, opts);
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
  // says it does not want. The error keeps what the stall carried, so the note says what happened to the chart.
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
    const next = await updateChartInSlide(scene, target, { ...opts, pictureBase64: png }, answer);
    if (answer.settingsGone) return { next: null, settingsGone: true };
    if (answer.unconfirmed) return { next: null, unconfirmed: true };
    return {
      next,
      picture: true,
      ...(remainsOf(stall).length ? { remains: remainsOf(stall) } : {}),
    };
  } catch (err) {
    // Nothing left to try. Surface the host's own words rather than a
    // rasterizer error the user can do nothing about.
    console.warn("SSF Charts: picture fallback failed too", err);
    throw stall;
  }
}

/** Whether the last `updateChartOnSlide` redrew the chart and had nothing to tell: Auto-update then takes away the refusal an earlier push left. */
let landedClean = false;
/** Whether the last `updateChartOnSlide` left old shapes or a slide standing (the sweep's sentences, a kept original, the old chart's shapes). */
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
  leftShapes = false;
  return was;
}

/** Read before `takeUpdateLandedClean`, which spends it. */
export const updateLeftShapes = (): boolean => leftShapes;

/** The note's first sentence for a redraw the pane cannot come back to (see `next.lost`); Undo is promised only when the old chart is gone. */
function lostChartSentence(next: LeftOfAChart): string {
  if (next.lost !== "no-config")
    return (
      "Redrawn, but PowerPoint would not say where the new chart landed, so the pane has lost track of it. " +
      "Click the chart and press Edit it to carry on."
    );
  return oldMayStay(next)
    ? "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable " +
        "from the pane."
    : "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable " +
        "from the pane. Undo (Ctrl+Z) restores the version that was.";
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
  const { next, swapped, duplicated, stopped, kept, refused, picture, remains, unconfirmed, settingsGone } =
    await updateChartResilient(scene, began, {
      tagData: JSON.stringify(cfg),
      pictureBase64: png,
    }).catch((err: unknown) => {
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
  // What the failed redraw's sweep could not clear goes with it (`updateChartResilient` kept it off the discarded error).
  const swept = remains ?? [];
  leftShapes = !!(swept.length || stopped || duplicated || shapesLeftSentences(next ?? {}).length);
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
    const lostText = lostChartSentence(next);
    note(insertOutcomeSentence([...shapesLeftSentences(next), ...swept], t(lostText)), "err");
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
    // The setbacks, then the rasterizer's warning for a too-dense chart: one note, whichever way the chart was drawn.
    const setbacks = [
      ...shapesLeftSentences(next),
      ...swept,
      picture && !png && !next.pictureRefused && t("Drawn as a picture — PowerPoint would not redraw the shapes."),
    ].filter((s): s is string => !!s);
    // A refused picture did not go in, so the rasterizer's "went in as a picture" is not said over the shapes.
    const said = insertOutcomeSentence(setbacks, warn && !next.pictureRefused ? t(warn) : "");
    sayOutcome(said);
    return;
  }
  return sayChartGone(began);
}

/**
 * null means the target slide or shape is gone — nothing was written. The caller's guard saw an unchanged note and printed "Done."
 * in green, and the stale target kept the button reading "Update chart", so every later push (including every auto-update)
 * no-opped just as silently. Say so, and fall back to inserting a new chart.
 */
async function sayChartGone(began: EditTarget): Promise<void> {
  dropTarget(began);
  // Ungrouped in PowerPoint: the group (and the settings on it) went, its shapes did not, and inserting again would draw a second chart.
  note(
    (await chartPiecesLeft(began))
      ? "That chart is no longer on the slide, but loose chart shapes are. If you ungrouped it, its settings went with the group, and grouping the shapes again does not bring them back: delete its shapes before you insert it again."
      : "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.",
    "err",
  );
}
