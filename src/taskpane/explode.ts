import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import {
  anchorIsPicture,
  canInsertPicture,
  chartsOnSlide,
  isTimeout,
  loadChartFromTarget,
  marksThisHostWillDrop,
  readChartShapes,
  slideOccupancy,
  readInsertSelection,
  updateChartInSlide,
  wantsAutoPicture,
  withSlideDeselected,
  untouchedOf,
  markUntouched,
  asStopped,
  isStopped,
  mayNotMatchOf,
  type EditTarget,
} from "../render/powerpoint";
import { buildStoredScene } from "../render/scene-limit";
import { applyConfig } from "./apply-config";
import { isWebHost } from "./chart-picture";
import { tooDeep } from "./config-check";
import { setSelectionBanner } from "./selection-banner";
import { oldMayStay, sayNothingChanged, sayPressed, shapesLeftSentences, type LeftOfAChart } from "./failed-draw";
import { updateLeftOf, type UpdateAnswer } from "../render/render-types";
import { t, tn } from "./i18n";
import { noMarksSentence } from "./no-marks";
import { adoptKeptSize, dropTarget, followTarget, paneStillHolds, sameChart } from "./edit-target";
import { state } from "./pane-state";
import { autoUpdateOnItsWay } from "./preview";
import { lastLoad, oneSelectedChart, paneFingerprint, tagName } from "./selection-load";
import { CHART_SETTINGS_GONE, inPlaceNote, note } from "./status";
import { inWriteTurn } from "./write-turn";

/**
 * Explode: turn the selected picture chart back into native, editable shapes —
 * and keep the pane honest about whatever the person did while it ran.
 */

/**
 * Turn the selected picture chart back into native, editable shapes.
 *
 * The whole cost of image mode is that the chart stops being editable, so this
 * is the door back. It adds NO renderer code: read the config off the picture's
 * tag, force `render: "shapes"`, and hand it to the ordinary in-place update
 * with **no** `pictureBase64`. That omission is the explode — `wantsPicture`
 * goes false and the node loop runs instead.
 *
 * A chart that is already native shapes is refused (see `refusedAsNative`): the redraw
 * would change nothing and the note would still say "Exploded". Acts on the SELECTION, which need not be the
 * chart the pane is currently editing: when it is, the pane keeps what it holds
 * (an edit typed while this ran included) and takes the new target; when it is
 * not, the pane is handed the exploded chart. See `keepPaneThroughExplode`.
 *
 * It rewrites a chart, so it takes a turn like any other write — see
 * `inWriteTurn`.
 */
export const doExplode = () => {
  // The pane as it was when Explode was PRESSED. Explode takes a write turn and
  // can wait behind an Update for seconds, and an edit typed in that wait is the
  // person's, not part of what Explode may replace. `render` with it, which the
  // fingerprint leaves out (see `paneFingerprint`): ticking "Insert as picture"
  // for the pane's own chart is a change too.
  const pressed = { fingerprint: paneFingerprint(), render: state.renderImage };
  // Set when the redraw is about to begin: a failure before it (the reads that find and check the picture) changed nothing, and says so.
  const phase = { writing: false };
  return inWriteTurn(() => runExplode(pressed, phase)).catch((err: unknown) => {
    if (!phase.writing && !isStopped(err)) sayNothingChanged(err);
    throw err;
  });
};

/**
 * Say so and return true when the selected chart is not a picture. The stored config cannot say (a chart that went in as a picture for
 * being too dense keeps `render: "shapes"`), so ask the slide: a chart the host calls a group, or one with a saved
 * list of ungrouped parts, is shapes. An ungrouped chart whose list was not saved is told by its anchor, the same
 * fill type `unlistedOldShapes` reads: one that is not a picture is native, and Explode would draw a second copy beside it.
 * A host that does not answer that is not told either way, and a guess is worse than a refusal: on a native chart the
 * redraw would leave the whole old chart on the slide beside the new one. Nothing is changed and the note says to try again.
 * (Another answered signal decides first: a group, a parts list, or an anchor whose type is an image.)
 */
async function refusedAsNative(target: EditTarget): Promise<boolean> {
  let native = !!target.partIds?.length || (await readChartShapes(target.slideId, target.shapeId))?.isGroup === true;
  let unknown = false;
  if (!native) {
    const picture = await anchorIsPicture(target.slideId, target.shapeId);
    native = picture === false;
    unknown = picture === undefined;
  }
  if (native) note("That chart is already native shapes.", "err");
  else if (unknown)
    note(
      "PowerPoint would not say whether that chart is a picture, so nothing was changed. Try again; if it keeps happening, this PowerPoint can't tell, and the chart can be redrawn from the pane instead.",
      "err",
    );
  return native || unknown;
}

/**
 * The chart Explode works on when nothing usable is selected: the one the pane is editing. Right after an Update the pane holds the chart
 * and nothing is selected, and "Select an inserted chart first" sent the person to do what the pane already knew. Only when the selection
 * is proven EMPTY (a plain shape or a chart that is not this one selected is the person's choice, and stays the old message), and the
 * chart is read by id and draw nonce (`loadChartFromTarget`), never by id alone: a freed id may belong to another chart now.
 */
async function chartOfThePane(target: EditTarget | null): Promise<{ configJson: string; target: EditTarget } | null> {
  if (!target) return null;
  try {
    if (!(await readInsertSelection()).empty) return null;
    const found = await loadChartFromTarget(target);
    trace("pane", "explode: nothing selected, read the chart the pane is editing", { found: !!found });
    return found;
  } catch {
    return null;
  }
}

/** The one chart to explode, selected or held by the pane; null when there is none or there are several, with the note written. */
async function chartToExplode(held: EditTarget | null): Promise<{ configJson: string; target: EditTarget } | null> {
  const selected = await oneSelectedChart();
  if (selected === "several") return null;
  const found = selected ?? (await chartOfThePane(held));
  if (!found) note("Select an inserted chart first — Explode re-draws it as native shapes.", "err");
  return found;
}

/**
 * An Explode that threw with nothing known about what it left: read the deck in a context of its own and decide from THAT, not from
 * the error (`chartsOnSlide`). The rebuilt chart is the chart on the slide that holds the config Explode wrote and is not the picture
 * (by id and draw nonce); it is whole when its group holds every shape the redraw drew. Returns:
 *   - the rebuilt chart's target when it is whole: the redraw landed and only something after it threw, so this is a success (the
 *     picture, when it is still on the slide too, rides along as `oldNotRemoved` and the note says so);
 *   - `"said"` when a note was written: part of it landed, none of it did, or the picture is gone;
 *   - null when the slide cannot be read well enough to say, and the error stands.
 * "PowerPoint stopped answering" is said only for an error that WAS the host not answering (`isTimeout`); a refusal is not that.
 */
async function readAfterAThrow(
  old: EditTarget,
  cfg: ChartConfig,
  drew: number,
  err: unknown,
): Promise<EditTarget | "said" | null> {
  trace("pane", "explode stopped after the redraw started", {
    error: err instanceof Error ? err.message : String(err),
    drew,
  });
  const seen = await chartsOnSlide(old, JSON.stringify(cfg), drew);
  if (seen.fresh) return { ...seen.fresh, ...(seen.oldThere ? { oldNotRemoved: 1 } : {}) };
  // Said once, in front: only an error that WAS the host not answering says so.
  const said = isTimeout(err) ? [t("PowerPoint stopped answering before Explode finished.")] : [];
  if (seen.partial) {
    const { landed } = seen.partial;
    said.push(
      tn(
        landed,
        "Explode did not finish: only 1 of the rebuilt chart's {shapes} shapes is on the slide.",
        "Explode did not finish: only {found} of the rebuilt chart's {shapes} shapes are on the slide.",
        { found: landed, shapes: drew },
      ),
      seen.oldThere
        ? t("The picture is still on the slide under it.")
        : t("Press Undo (Ctrl+Z) to bring the picture back, then check the slide."),
    );
    note(said.join(" "), "err");
    return "said";
  }
  // Not finding the rebuilt chart is only a finding when the scan saw the whole deck.
  if (!seen.complete) return null;
  if (seen.oldThere) {
    said.push(t("Explode did not finish and nothing was changed: the picture is still on the slide. Try again."));
    note(said.join(" "), "err");
    return "said";
  }
  // "Not found as a chart" is not "not on the slide": a chart whose shapes sit loose (no group, or the settings did not land) is on the
  // slide and is no chart to the scan. So what the slide holds is counted and said, and "not there" only where it holds nothing.
  let held: number | undefined;
  try {
    held = (await slideOccupancy([old.slideId])).get(old.slideId);
  } catch {
    held = undefined;
  }
  if (held) {
    said.push(
      tn(
        held,
        "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds 1 shape — look at it: it may be part of the rebuilt chart. Press Undo (Ctrl+Z) to bring the picture back if it is not.",
        "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds {held} shapes — look at them: they may be the rebuilt chart, loose. Press Undo (Ctrl+Z) to bring the picture back if it is not.",
        { held },
      ),
    );
  } else if (held === undefined) {
    // The slide was left out of the answer (or the read threw): nothing says the rebuilt chart is not there.
    said.push(
      t(
        "Explode did not finish: the picture is no longer on the slide, and PowerPoint would not say what the slide holds. Press Undo (Ctrl+Z) to bring the picture back if the slide looks wrong, then check it.",
      ),
    );
  } else {
    said.push(
      t(
        "Explode did not finish: the picture is no longer on the slide and the rebuilt chart is not there either. Press Undo (Ctrl+Z) to bring the picture back, then check the slide.",
      ),
    );
    if (held === 0) said.push(t("The slide now holds 0 shapes."));
  }
  note(said.join(" "), "err");
  return "said";
}

/** Say so and return true when this host would leave marks of the rebuilt chart out (the second door, in `runExplode`). */
function refusedAsUndrawable(scene: Parameters<typeof marksThisHostWillDrop>[0]): boolean {
  const dropped = marksThisHostWillDrop(scene);
  if (dropped.nodes)
    note(
      "This PowerPoint cannot draw {what} — that needs a newer Office (PowerPointApi 1.10) — so the chart stays a picture. Exploding it here would leave them out.",
      "err",
      { what: dropped.what.join(" and ") },
    );
  return dropped.nodes > 0;
}

/**
 * Say so and return true when the rebuilt chart has no marks (a pie or treemap whose values are all zero or null).
 * The redraw would delete the picture and leave the slide empty, then blame PowerPoint for the missing settings.
 */
function refusedAsEmpty(scene: Scene, cfg: ChartConfig): boolean {
  const nothing = noMarksSentence("explode", scene, cfg);
  if (!nothing) return false;
  note(nothing, "err");
  return true;
}

async function runExplode(pressed: { fingerprint: string; render: boolean }, phase: { writing: boolean }) {
  // The pane as it is NOW, before the first await: what the closing step compares
  // against to tell an edit typed while this ran from a pane that simply stayed put.
  const atStart = paneFingerprint();
  const loadAtStart = lastLoad.seq;
  const sizeAtStart = { width: state.width, height: state.height };
  const targetAtStart = state.editTarget;
  const found = await chartToExplode(targetAtStart);
  if (!found) return;
  // Whether the pane HELD this chart when Explode began, which is what makes "the
  // pane differs from how it was" mean "an edit was typed": a pane that picked the
  // chart up mid-run (Edit selected chart) differs from the chart it held before,
  // and nothing was typed. From the target read BEFORE the await above, like
  // `atStart`: asked after it, a pick-up during this very read counted as holding
  // the chart from the start, and the note claimed an edit nobody made.
  const heldAtStart = sameChart(targetAtStart, found.target);
  if (await refusedAsNative(found.target)) return;
  const cfg = { ...(JSON.parse(found.configJson) as ChartConfig), render: "shapes" as const };
  if (tooDeep(cfg)) {
    note("This shape's SSF tag is not a chart this pane can open ({name}).", "err", { name: tagName(cfg) });
    return;
  }
  // The config came out of the deck: sized before it is built.
  const scene = buildStoredScene(cfg);
  /**
   * THE SAME BUDGET THE INSERT PATH USES, because this is the door back through
   * the wall it put up — and it had no lock on it.
   *
   * A chart over the budget is auto-inserted as a picture with a message that
   * ends "…\"Explode to native shapes\" turns it back." This function then
   * rebuilt with `render: "shapes"` and went straight to `updateChartInSlide`,
   * never consulting `wantsAutoPicture` — whose only other call site in the
   * codebase is the insert path. So the product invited the user through the
   * one door it had just told them was dangerous.
   *
   * The cost is not theoretical: 17 of the 123 shipped charts exceed the budget
   * and the largest is 401 shapes, which at this host's measured rate is many
   * minutes of work, well past the 425-470s window where PowerPoint has been
   * dying all week. The user loses the session and whatever was unsaved, having
   * followed the add-in's own instruction.
   *
   * Refuse with the count. `canPicture` matters: a host that cannot rasterise
   * has no picture to fall back TO, so exploding is the only way to see the
   * chart at all and the guard correctly stands aside.
   *
   * THE SAME MISTAKE HAS A SECOND DOOR, and it is the one this host actually
   * walks through. A chart inserted as a picture because this PowerPoint cannot
   * draw its wedges would explode into shapes with the wedges MISSING — the
   * user asked for native shapes and would get a pie with no slices, having
   * followed a button the add-in offered. Refused for the same reason and in
   * the same shape as the density guard, and the insert-time message is careful
   * not to advertise Explode on this path at all.
   */
  if (refusedAsUndrawable(scene)) return;
  const shapes = estimateOfficeShapes(scene);
  if (refusedAsEmpty(scene, cfg)) return;
  if (
    wantsAutoPicture(shapes, {
      web: isWebHost(),
      canPicture: canInsertPicture(),
      alreadyPicture: false,
    })
  ) {
    note(
      "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it stays a picture. Open it on the desktop app to explode it, or make the chart simpler.",
      "err",
      { shapes },
    );
    return;
  }
  // Same live-canvas wall as an ordinary update: exploding a picture draws
  // every shape onto the slide in view. Look away while it happens.
  const answer: UpdateAnswer = {};
  phase.writing = true;
  let saidWhatIsThere = false;
  const next = await withSlideDeselected([found.target.slideId], () =>
    updateChartInSlide(scene, found.target, { tagData: JSON.stringify(cfg) }, answer),
  ).catch(async (err: unknown) => {
    // No slide-swap or picture ladder: Explode was asked for shapes.
    // A redraw that failed BEFORE the picture was touched (the shapes are drawn beside it first): the picture is still there and the
    // pane keeps it as its chart. The action guard says "Nothing was changed" and what may remain of the failed draw.
    // A picture is never written in place, so a chart that may be half written cannot reach here; if one ever does it ends the action
    // as it is, with its own sentence, and is not covered over by a picture ladder.
    if (untouchedOf(err) || mayNotMatchOf(err)) {
      sayPressed(err, "Explode to native shapes");
      throw err;
    }
    // The redraw may have landed and a read after it failed (2026-12-23, PowerPoint for the web:
    // all 40 shapes on the slide, and the note said "Failed: InvalidParam passed to GetItem(id)"). Say what the slide holds.
    const read = await readAfterAThrow(found.target, cfg, shapes, err);
    if (read === "said") {
      saidWhatIsThere = true;
      return null;
    }
    if (read) return read;
    throw err;
  });
  if (saidWhatIsThere) return;
  // A Stop came before the redraw began: the target handed back is the picture's own, not a result. The guard says nothing was changed.
  if (answer.untouched)
    throw markUntouched(asStopped(new Error("Stopped.")), { slideId: found.target.slideId, mayRemain: 0 });
  if (!next) {
    sayNoChart(found.target, answer);
    return;
  }
  if (next.lost) {
    // The shapes are on the slide and the pane cannot come back to them —
    // exactly the case the ordinary update path handles at length, and this
    // door onto the same host answer used to print green and adopt the dead
    // target anyway. On a web host that refuses a shape tag write (the 5010
    // family, recorded five times in a single round) Explode claimed success
    // over a chart that could no longer be opened, and installed the lost
    // target as `state.editTarget` — so the next push resolved a dead id, was
    // filtered out as "the user deleted this chart", and did nothing. With
    // auto-update on, every debounced push after it did nothing too.
    //
    // Only if the pane held THIS chart: it was cleared whatever the pane held,
    // and Explode works on the selection, which need not be the chart open there.
    dropTarget(found.target);
    setSelectionBanner(false);
    exploded(lostSentence(next), next, "err");
    return;
  }
  // Adopt the returned target: every shape was replaced, so the old one is dead
  // (the trap doInsert documents — a stale target makes the NEXT update no-op).
  // At the size the chart was kept at, if the person had resized it.
  //
  // A pane that holds THIS chart keeps its own state and takes only the target —
  // see `keepPaneThroughExplode`. A pane that held none, or another, is handed the
  // chart Explode worked on, which is what Explode of the selection has always done.
  //
  // UNLESS THE PERSON CHANGED IT WHILE EXPLODE RAN. A pane moved on to another chart
  // mid-run (Edit selected chart, and an edit typed into it), or a new chart begun
  // in an empty one, was replaced all the same: the edit was thrown away and the
  // Auto-update push it had armed was cancelled with it. What the pane held and
  // showed when Explode was pressed is what Explode may replace; anything since is
  // the person's, as `paneStillHolds` has every other action treat it. The
  // exploded chart is still one click away.
  followTarget(found.target, next);
  let behind = false;
  let leftAlone = false;
  // The pane as it last agreed with this chart: when Explode began if it held the
  // chart then, or as Edit selected chart picked it up meanwhile.
  const agreed = heldAtStart ? atStart : lastLoad.seq !== loadAtStart ? lastLoad.fingerprint : undefined;
  if (paneStillHolds(found.target)) behind = keepPaneThroughExplode(next, agreed, sizeAtStart);
  else if (
    paneStillHolds(targetAtStart) &&
    paneFingerprint() === atStart &&
    atStart === pressed.fingerprint &&
    state.renderImage === pressed.render
  )
    applyConfig(next.size ? { ...cfg, ...next.size } : cfg, next, false, "baseline");
  else leftAlone = true;
  // Left alone, the banner is left as it was: it is still the cue to the exploded
  // chart, which the pane does not hold.
  if (!leftAlone) setSelectionBanner(false);
  // With Auto-update ticked the edit's own timer pushes it the moment Explode is done
  // (`maybeAutoUpdate` waits out a write), so "press Update chart" would send the
  // person to redraw a chart that is already right.
  //
  // ARMED, NOT TICKED. Ticking the box arms nothing (see its change handler), so an
  // edit typed with the box clear and the box ticked afterwards is still waiting for
  // the Update button. Choosing the note by the box alone told that person
  // Auto-update was applying it, and nothing ever did.
  const autoUpdating = autoUpdateOnItsWay();
  if (leftAlone) {
    exploded("Exploded to native shapes.", next);
    return;
  }
  exploded(
    behind
      ? autoUpdating
        ? "Exploded to native shapes — the edit you made while it ran is being applied by Auto-update."
        : "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it."
      : inPlaceNote("exploded"),
    next,
  );
}

/** The first sentence of an Explode whose new shapes the pane cannot come back to; Undo is promised only when the picture is gone. */
function lostSentence(next: LeftOfAChart): string {
  if (next.lost !== "no-config")
    return (
      "Exploded to native shapes, but PowerPoint would not say where they landed, so the pane has lost track " +
      "of them. Click the chart and press Edit it to carry on."
    );
  return oldMayStay(next)
    ? "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no " +
        "longer editable from the pane."
    : "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no " +
        "longer editable from the pane. Undo (Ctrl+Z) restores the picture.";
}

/** What an Explode that drew says of what the redraw left, from the whole target (see `exploded`). */
export function explodeSentences(next: LeftOfAChart): string[] {
  const { leftBehind: _noOtherShapes, leftBehindUnknown: _noneToCount, ...left } = updateLeftOf(next);
  // `lost` rides along: whether the new anchor carries its settings decides whether it is one of the loose shapes counted.
  return shapesLeftSentences(next.lost ? { ...left, lost: next.lost } : left, false, true);
}

/**
 * The note that ends an Explode that drew: its text, and what the redraw could not do, said from the WHOLE target it handed back
 * (`updateLeftOf`, so a field added to `UpdateLeft` is said here too, and a hand-picked list cannot leave one out):
 * `partsUnlisted` / `partsUnlistedUnknown` (the new chart's list of parts was not saved or not confirmed, so its next Update
 * may leave these shapes behind), `oldNotRemoved` (the host ignored the delete of the picture), `oldUnconfirmed` (the listing
 * behind that delete could not say whether it went: the picture may still be on the slide under the new shapes),
 * `looseShapes` (the new chart's group holds only the shapes PowerPoint named; the rest sit beside it) and `leftKept`
 * (old shapes the redraw found still there and did not take).
 *
 * TWO FIELDS ARE LEFT OUT, because they would be untrue after an Explode: `leftBehind` and `leftBehindUnknown` count the OLD
 * chart's OTHER shapes (an ungrouped chart with no list of parts lost only its anchor), and what Explode replaces is a picture,
 * one shape, so there is none to count or to fail to count. (Where the host would not say whether the anchor is a picture,
 * Explode does not run at all: `refusedAsNative`.) Whether the picture itself went is `oldNotRemoved` / `oldUnconfirmed`.
 */
function exploded(text: string, next: LeftOfAChart, status: "ok" | "err" = "ok"): void {
  const said = explodeSentences(next);
  note(said.length ? [t(text), ...said].join(" ") : text, said.length ? "err" : status);
}

/**
 * The end of an Explode of the chart the pane is holding: take the new target and
 * leave the pane's own state exactly as it is.
 *
 * `applyConfig` here replaced the whole pane with the config Explode had read off
 * the slide when it began. Explode takes tens of seconds on the web and nothing
 * locks the pane meanwhile, so a title, a datasheet cell or any other control
 * changed in that time was discarded without a word — and the slide never had it
 * either, because the write drew the pre-edit chart. (Older than the third hunt
 * that found it: a fixed write-back had masked it, which is why it showed late —
 * docs/BACKLOG.md, "What the fixes left undone".)
 *
 * What the pane keeps is the person's work; what it takes is what the slide now
 * IS. The target, because every shape was replaced and the old id is dead (the
 * trap `runInsert` documents: the next update would resolve nothing and no-op).
 * The size the chart was kept at, as `runInsert` takes it. And `render`: the
 * pane may still say "picture", and an edit that went back to the slide in that
 * state would redraw the very picture Explode had just replaced.
 *
 * NOTHING IS PUSHED HERE, and that is the pane's ordinary way of being ahead of
 * the slide. An edit typed meanwhile armed Auto-update when it was typed, and that
 * timer waits out a write in flight (`maybeAutoUpdate`) instead of being cancelled
 * by it, so with the box ticked the edit goes out the moment Explode is done, and
 * otherwise it waits behind the Update button. `applyConfig` cancelled that timer
 * as well ("nothing the pane had pending applies any more"), which is the half of
 * the old behaviour that cannot be right when the pane is kept. Calling
 * `renderPreview` to re-arm it would be the opposite mistake: it writes the pane's
 * reconstruction of a chart over one nothing had edited (see `applyConfig`).
 *
 * Returns whether the person changed the pane while Explode ran, so the note can say
 * the slide is behind it instead of claiming the two agree. `agreed` is the pane
 * as it last agreed with the chart: when Explode began, if it held the chart then,
 * or as Edit selected chart picked it up while Explode ran. (A pane that picked it
 * up meanwhile was taken to be unable to differ, and a title typed after the
 * pick-up was called up to date while the slide lacked it: the review of the late
 * fixes, 2026-12-15.) A size typed meanwhile is the person's pending edit like any
 * other, so the kept size is taken only over a size they left alone.
 */
function keepPaneThroughExplode(
  next: EditTarget,
  agreed: string | undefined,
  sizeAtStart: { width: number; height: number },
): boolean {
  const behind = agreed !== undefined && paneFingerprint() !== agreed;
  state.editTarget = next;
  state.renderImage = false;
  const box = document.getElementById("render-image") as HTMLInputElement | null;
  if (box) box.checked = false;
  if (state.width === sizeAtStart.width && state.height === sizeAtStart.height) adoptKeptSize(next);
  return behind;
}

/**
 * An Explode whose update answered null. Gone: the picture is gone from the slide, so the pane's edit target is cleared
 * only if it was pointing at this same chart (Explode works on the selection; ids repeat from slide to slide, and a copy
 * of the loaded chart on another slide, after Duplicate Slide, has the loaded chart's id). Unconfirmed: the host could not
 * say whether the picture is still there and nothing was changed, so the pane keeps its state and says to try again,
 * never "no longer on the slide" (see `UpdatedTargets.unconfirmed`).
 */
function sayNoChart(target: EditTarget, answer: UpdateAnswer): void {
  if (answer.settingsGone) {
    note(CHART_SETTINGS_GONE, "err");
    return;
  }
  if (answer.unconfirmed) {
    note("PowerPoint would not confirm that chart is still on the slide, so it was left as it is. Try again.", "err");
    return;
  }
  dropTarget(target);
  note(
    "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.",
    "err",
  );
}
