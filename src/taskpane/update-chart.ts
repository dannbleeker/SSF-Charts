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
  drawMark,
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
  heldChartInUserGroup,
  type EditTarget,
  atSlideSize,
  type OnSlideSize,
} from "../render/powerpoint";
import { isTimeout } from "../render/host-deadline";
import { buildStoredScene } from "../render/scene-limit";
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
import { adoptKeptSize, dropTarget, followTarget, holdTarget, paneStillHolds } from "./edit-target";
import { t } from "./i18n";
import { noMarksSentence } from "./no-marks";
import { CHART_HELD_IN_GROUP, CHART_SETTINGS_GONE, markStopSaid, note } from "./status";

/** The slide swap kept the original because the user pressed Stop (see `SwapOutcome`). */
const STOPPED_SWAP_NOTE =
  "Stopped before the original was removed — both slides are kept; delete the one you don't want.";

/** What to do about `target` after an update that did not land: once the pane shows another chart, Update chart is that one's. */
const tryAgain = (target: EditTarget): string =>
  paneStillHolds(target) ? t("Try again.") : t("Select it on the slide and press Edit it, then Update chart.");

/**
 * What follows "the chart on the slide is as it was" when the old chart is still there: a refused lookup says what the
 * host would not do; a host that stopped answering is told what helps, last (it may have lost changes it had
 * acknowledged, and a refresh mends the page).
 */
function keptTail(stall: unknown, target: EditTarget): { refused?: string } {
  const refused = refusedLookupSentence(stall, tryAgain(target));
  if (!refused && !isTimeout(stall)) return {};
  return {
    refused: [refused ?? tryAgain(target), isTimeout(stall) ? hostStalledHelp() : ""].filter(Boolean).join(" "),
  };
}

/** The old chart is as it was and so is its target: the note says so, what a failed draw may have left, and to try again. */
function sayKept(began: EditTarget, swept: string[], refused?: string): void {
  // With something left beside the chart, "nothing was changed" would deny it.
  const kept = swept.length
    ? t("The chart on the slide is as it was.")
    : t("Nothing was changed: the chart on the slide is as it was.");
  const said = `${kept} ${refused ?? tryAgain(began)}`;
  noteOf(insertOutcomeSentence(swept, said));
}

/** The chart's own slide is as it was, and a second one with the new chart may stand after it. */
const MAYBE_REBUILT =
  "PowerPoint would not say whether the rebuilt slide was added. This slide was left as it is; look for a new one right after it before you try again.";

/**
 * The swap built the new slide and kept the original: both slides stay. Nothing here can safely pick one (deleting the
 * wrong slide loses the user's notes, transitions or a co-author's content), so name it and let them.
 *
 * `stopped`: the Stop is what kept it, and the note says so without the swap's other causes and without the guard's
 * own Stop sentence after it (it is marked said). Otherwise PowerPoint would not remove the original, did not answer
 * in time, or it changed while the new one was built (the swap rechecks before it deletes).
 */
function sayOriginalKept(began: EditTarget, stopped: boolean): void {
  dropTarget(began);
  if (stopped) {
    noteOf(STOPPED_SWAP_NOTE);
    markStopSaid();
    return;
  }
  noteOf(
    "Rebuilt that slide, but the original was kept — PowerPoint would not remove it, did not answer in time, or someone changed it while the new slide was built. The chart is on the new slide; check the original before you delete it.",
  );
}

/*
 * Updating the chart the pane is bound to, in place on its slide, and what to do when PowerPoint will not redraw it in
 * place (swap the slide, then fall back to a picture). Update and the auto-update timer both end here.
 */

/**
 * Whether the slide may be replaced because an update stalled, decided from a fresh read of which chart is on it
 * (`chartsOnSlide`). A replaced slide loses speaker notes, transition and animation, so it is offered only when the
 * whole deck was read and holds neither the old chart (id and draw nonce) nor a whole new one, and only for a chart that
 * is shapes: one drawn as a picture stays a picture (the swap builds native shapes).
 *
 * Returns `"swap"` (offer it), `"no"` (do not, go on down the ladder), `"kept"` when the old chart is as it was (the
 * note says so and to try again), or the whole new chart's target when the redraw landed after all (only something
 * after it threw).
 */
async function swapGate(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
  since: number,
): Promise<"swap" | "no" | "kept" | EditTarget> {
  if (!canInsertSlidesFromBase64() || !opts.tagData || opts.pictureBase64) return "no";
  const seen = await chartsOnSlide(target, opts.tagData, estimateOfficeShapes(scene), since);
  // The new chart is whole on the slide: the redraw landed and something after it threw.
  if (seen.fresh) return { ...seen.fresh, ...(seen.oldThere ? { oldNotRemoved: 1 } : {}) };
  if (seen.oldThere) return "kept";
  return seen.complete && (await slideHoldsOnlyChart(target.slideId, target)) ? "swap" : "no";
}

/** The scene and tag of a redraw at the size the chart stands at on the slide (`atSlideSize`), or as they were asked. */
async function asOnTheSlide(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
): Promise<{ scene: Scene; opts: typeof opts; size?: OnSlideSize["size"]; cornerLost?: OnSlideSize["cornerLost"] }> {
  const sized =
    opts.tagData && !opts.pictureBase64 ? await atSlideSize(JSON.parse(opts.tagData) as ChartConfig, target) : null;
  if (!sized) return { scene, opts };
  const { cfg, size, cornerLost } = sized;
  return size
    ? { scene: buildStoredScene(cfg), opts: { ...opts, tagData: JSON.stringify(cfg) }, size, cornerLost }
    : { scene, opts, cornerLost };
}

/**
 * Update a chart in place without asking the live canvas to do the impossible: redrawing replaces every shape on the
 * slide that is on screen, and PowerPoint web may not answer ("did not respond while drawing shapes 1-10 of 39").
 * Three attempts, least destructive first:
 *
 *  1. Look away and redraw: selecting another slide puts the target off-screen, and the selection is restored after.
 *     This does not buy a bigger batch (40 shapes a sync never answered on the real host; the same in tens landed).
 *  2. Swap the slide: generate a one-slide .pptx and replace the slide with it, one host call, no drawing. Only offered
 *     when `swapGate` says so, because the new slide does not carry the old one's notes or transitions. The chart
 *     keeps its left and top, and the user is told, since their edit target moves.
 *  3. Draw it as a picture: never stalls and keeps the config tag, so the chart is still re-editable and can be
 *     exploded back to shapes, but it is a raster, so it is the floor and not the default.
 */
async function updateChartResilient(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
): Promise<{
  next: EditTarget | null;
  swapped?: boolean;
  duplicated?: boolean;
  /** Whether the rebuilt slide went in could not be told (`"unread"`): it may be there, and the original is. */
  maybeRebuilt?: boolean;
  /** The swap kept the original because the user pressed Stop: both slides stay, and the cause is the Stop. */
  stopped?: boolean;
  picture?: boolean;
  /** What the sweep of the failed redraw could not clear: its own sentences, kept because `stall` is not thrown here. */
  remains?: string[];
  /** The old chart is on the slide as it was (read fresh, id and nonce), and the slide was not replaced. */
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
  const since = drawMark();
  try {
    const next = await withSlideDeselected([target.slideId], () => updateChartInSlide(scene, target, opts, answer));
    if (answer.settingsGone) return { next: null, settingsGone: true };
    // A Stop came before the chart's turn: nothing was drawn, and the target handed back is the one it went in with.
    if (answer.untouched)
      throw markUntouched(asStopped(new Error("Stopped.")), { slideId: target.slideId, mayRemain: 0 });
    return answer.unconfirmed ? { next: null, unconfirmed: true } : { next };
  } catch (err) {
    if (!isStopped(err)) console.warn("SSF Charts: in-place redraw stalled — trying the slide swap", err);
    stall = err;
    sayUntouchedRemains(err);
    // A chart an in-place write stopped on, which a fresh read could not prove whole, may not match its data. No rung
    // below may run over it: the swap would keep or replace a slide on "the old chart is whole", and the picture would
    // freeze possibly wrong data. The note says what to do (`mayNotMatchSentences`).
    if (mayNotMatchOf(err)) throw err;
  }

  // A stop is not a stall: every rung below draws the chart by some other means, which a user who pressed Stop has
  // said they do not want, and the slowest would run after the cancel.
  if (isStopped(stall)) throw stall;

  const gate = await swapGate(scene, target, opts, since);
  if (gate === "kept")
    return {
      next: null,
      kept: true,
      ...keptTail(stall, target),
      ...(remainsOf(stall).length ? { remains: remainsOf(stall) } : {}),
    };
  if (gate !== "swap" && gate !== "no") return { next: gate };
  const swapOffered = gate === "swap";
  // Neither rung below writes onto the chart's shapes, so a size the person gave it is read here.
  const sized = await asOnTheSlide(scene, target, opts);
  // A Stop pressed while the gate waited is not a "no" to try the next rung. The error keeps what the stall carried.
  if (isStopRequested()) throw asStopped(stall);
  if (swapOffered) {
    try {
      note("Rebuilding that slide…", "busy");
      // At the frame the chart had (its left and top), not centred: the chart keeps its place, size and mode.
      const lost = (target.origin && sized.cornerLost) || { x: 0, y: 0 };
      const at = frameOriginAt(target, { left: target.left - lost.x, top: target.top - lost.y });
      const slide = { scene: sized.scene, title: "Chart", configJson: sized.opts.tagData, at };
      const built = await buildDeckBase64([slide], await slideSize());
      // Stop pressed while the slide was built: nothing is on the deck yet, and nothing goes on it.
      if (isStopRequested()) throw asStopped(stall);
      const swap = await replaceSlideWithDeck(target.slideId, built.base64, target);
      if (swap === "swapped") return { next: null, swapped: true };
      // The new slide landed and only the old one's removal failed: rasterizing onto the surviving original would leave
      // the chart twice, so stop and say so.
      if (swap === "duplicated") return { next: null, duplicated: true };
      if (swap === "unread") return { next: null, maybeRebuilt: true };
      if (swap === "stopped") return { next: null, stopped: true };
    } catch (err) {
      if (isStopRequested()) throw asStopped(stall);
      console.warn("SSF Charts: slide swap failed — falling back to a picture", err);
    }
  }

  try {
    // Bounded: a canvas that never fires `onload` would hang the update, which is worse than the stall being recovered from.
    const png = await Promise.race([
      rasterizeScene(sized.scene),
      new Promise<never>((_, reject) => setTimeout(() => reject(new Error("rasterizing timed out")), 10_000)),
    ]);
    // Checked here for a Stop pressed while the picture was made; `untouched` is one the update itself found before it began.
    if (isStopRequested()) throw asStopped(stall);
    const next = await updateChartInSlide(sized.scene, target, { ...sized.opts, pictureBase64: png }, answer);
    if (answer.untouched) throw asStopped(stall);
    if (answer.settingsGone) return { next: null, settingsGone: true };
    if (answer.unconfirmed) return { next: null, unconfirmed: true };
    // The box fields take the size the picture was drawn at.
    if (next && sized.size) next.size ??= sized.size;
    return {
      next,
      picture: true,
      ...(remainsOf(stall).length ? { remains: remainsOf(stall) } : {}),
    };
  } catch (err) {
    // A Stop is not a failure of the picture, and says itself what it left.
    if (isStopped(err)) throw err;
    // Nothing left to try: surface the host's own words rather than a rasterizer error.
    console.warn("SSF Charts: picture fallback failed too", err);
    throw stall;
  }
}

/** Whether the last `updateChartOnSlide` redrew the chart and had nothing to tell: Auto-update then clears the refusal an earlier push left. */
let landedClean = false;
/** Whether the last `updateChartOnSlide` left old shapes or a slide standing (the sweep's sentences, a kept original, the old chart's shapes). */
let leftShapes = false;
/** Whether the pane shows another chart than the one the last update was of: its edit was pushed as the pane left it. */
let paneLeft = false;
/** A note about the chart that was updated, which says so when it is not the one in the pane. */
function noteOf(text: string): void {
  note(paneLeft ? `${t("About the chart you edited before:")} ${t(text)}` : text, "err");
}

/** What the redraw has to say, in red; nothing to say is a clean landing. */
function sayOutcome(said: string): void {
  if (said) noteOf(said);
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
        "from the pane. Undo (Ctrl+Z) brings the version before it back.";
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
  // A push made because the pane goes to another chart starts before it has gone (`pushNow`): what is said here is said after that.
  await Promise.resolve();
  paneLeft = !paneStillHolds(began);
  let scene = buildPaneScene(cfg);
  // No marks to draw (all-zero or empty values): the redraw would delete the chart and leave the slide empty (a picture of
  // nothing too), then blame PowerPoint for the missing settings. Leave the chart as it is, before the picture is made.
  const nothing = noMarksSentence("update", scene, cfg);
  if (nothing) {
    noteOf(nothing);
    return;
  }
  let { png, warn, editNote } = await chartPicture(cfg, scene);
  // A picture keeps the size the chart was given by hand: read it, and make the picture again at that size.
  const resized = png ? await atSlideSize(cfg, began) : null;
  if (resized) {
    cfg = resized.cfg;
    scene = buildPaneScene(cfg);
    ({ png, warn, editNote } = await chartPicture(cfg, scene));
  }
  // Adopt the target the update hands back: every shape was replaced, so the one just used is dead, and a second
  // update would resolve a shape id that no longer exists.
  const {
    next,
    swapped,
    duplicated,
    maybeRebuilt,
    stopped,
    kept,
    refused,
    picture,
    remains,
    unconfirmed,
    settingsGone,
  } = await updateChartResilient(scene, began, {
    tagData: JSON.stringify(cfg),
    pictureBase64: png,
  }).catch((err: unknown) => {
    explainRefusedLookup(err, tryAgain(began));
    throw err;
  });
  paneLeft = !paneStillHolds(began);
  // What the failed redraw's sweep could not clear.
  const swept = remains ?? [];
  // Said once for every outcome, before the first of them returns: each may post a note that a later clean push must not take away.
  leftShapes = !!(swept.length || maybeRebuilt || stopped || duplicated || shapesLeftSentences(next ?? {}).length);
  // The shape under the target is there and holds no settings: not found, not gone, nothing was done to it. The slide
  // is the place to look, because inserting again beside a chart that is still there makes a second one.
  if (settingsGone) {
    noteOf(CHART_SETTINGS_GONE);
    return;
  }
  // The host could not say whether the chart is still on the slide and nothing was done: the target stays, and "no
  // longer on the slide" is not said, because inserting again would make a second one.
  if (unconfirmed) {
    noteOf(
      t("PowerPoint would not confirm that chart is still on the slide, so it was left as it is.") +
        " " +
        tryAgain(began),
    );
    return;
  }
  if (maybeRebuilt) {
    noteOf(t(MAYBE_REBUILT));
    return;
  }
  if (stopped || duplicated) return sayOriginalKept(began, !!stopped);
  if (kept) return sayKept(began, swept, refused);
  if (swapped) {
    // The chart is on a new slide, so the old target is dead. The swap replaces the slide: speaker notes, transition
    // and animations are lost, and Office.js cannot read notes, so the add-in cannot ask first and tells the user after.
    dropTarget(began);
    noteOf(
      "Rebuilt that slide — PowerPoint would not redraw it in place. The chart is back, but the slide was " +
        "REPLACED, so any speaker notes, transition or animation on it are gone (undo restores them). " +
        "Select the chart to keep editing.",
    );
    return;
  }
  if (next?.lost) {
    // Redrawn, but not something the pane can come back to, and the target must not be kept as the live edit target:
    // an untagged chart cannot be re-opened, and a target whose shape id was never read back names the shape this
    // update deleted (a push would resolve a dead id or a group member and draw a second chart).
    dropTarget(began);
    const lostText = lostChartSentence(next);
    noteOf(insertOutcomeSentence([...shapesLeftSentences(next), ...swept], t(lostText)));
    return;
  }
  if (next) {
    // The box fields take the size the picture was drawn at.
    if (resized) next.size ??= resized.size;
    followTarget(began, next, sizeAtStart);
    // Only while the pane still shows this chart: adopting `next` over a chart the user opened mid-write would write
    // that chart's config over this one.
    if (paneStillHolds(began)) {
      holdTarget(next);
      adoptKeptSize(next, sizeAtStart);
    }
    // The setbacks, then the rasterizer's warning for a too-dense chart: one note, whichever way the chart was drawn.
    const setbacks = [
      ...shapesLeftSentences(next),
      ...swept,
      picture && !png && !next.pictureRefused && t("Drawn as a picture — PowerPoint would not redraw the shapes."),
    ].filter((s): s is string => !!s);
    // A refused picture did not go in, so the rasterizer's "went in as a picture" is not said over the shapes.
    const said = insertOutcomeSentence(
      setbacks,
      warn && !next.pictureRefused ? [warn, editNote].filter(Boolean).join(" ") : "",
    );
    sayOutcome(said);
    return;
  }
  return sayChartGone(began);
}

/**
 * `next` null means the target slide or shape is gone and nothing was written. Say so, and drop the stale target so
 * later pushes (including auto-update) do not no-op silently; the next one inserts a new chart.
 */
async function sayChartGone(began: EditTarget): Promise<void> {
  // Grouped with something of the person's own it is still on the slide: the pane keeps it, and says how to reach it.
  const held = await heldChartInUserGroup(began);
  if (held === "held") return noteOf(CHART_HELD_IN_GROUP);
  if (held === "unknown")
    return noteOf(
      t("PowerPoint would not confirm that chart is still on the slide, so it was left as it is.") +
        " " +
        tryAgain(began),
    );
  dropTarget(began);
  // Ungrouped in PowerPoint: the group (and the settings on it) went, its shapes did not, and inserting again would draw a second chart.
  noteOf(
    (await chartPiecesLeft(began))
      ? "That chart is no longer on the slide, but loose chart shapes are. If you ungrouped it, its settings went with the group, and grouping the shapes again does not bring them back: delete its shapes before you insert it again."
      : "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.",
  );
}
