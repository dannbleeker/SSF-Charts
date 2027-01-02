import { fewFields } from "../core/config-parts";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import {
  anchorIsPicture,
  canInsertPicture,
  chartsOnSlide,
  drawMark,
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
  heldChartInUserGroup,
  type EditTarget,
} from "../render/powerpoint";
import { buildStoredScene } from "../render/scene-limit";
import { applyConfig } from "./apply-config";
import { isWebHost } from "./chart-picture";
import { oldMayStay, sayNothingChanged, sayPressed, shapesLeftSentences, type LeftOfAChart } from "./failed-draw";
import { updateLeftOf, type UpdateAnswer } from "../render/render-types";
import { t, tn } from "./i18n";
import { noMarksSentence } from "./no-marks";
import { adoptKeptSize, drawnSize, dropTarget, followTarget, holdTarget, paneStillHolds } from "./edit-target";
import { sameChart, state } from "./pane-state";
import { autoUpdateOnItsWay } from "./preview";
import {
  PRESSED_CHART_LOST,
  PRESSED_SELECTION_UNREAD,
  selectionAtPress,
  type PressedSelection,
} from "./pressed-selection";
import {
  chartOfTag,
  lastLoad,
  oneSelectedChart,
  paneFingerprint,
  saySeveralSelected,
  sayRefusedSelection,
} from "./selection-load";
import {
  appendToNote,
  CHART_SETTINGS_GONE,
  CHART_HELD_IN_GROUP,
  EXPLODED_APPLYING_NOTE,
  EXPLODED_WAITING_NOTE,
  inPlaceNote,
  note,
} from "./status";

/**
 * Explode: turn the selected picture chart back into native, editable shapes —
 * and keep the pane honest about whatever the person did while it ran.
 */

/**
 * The pane as it was when Explode was PRESSED: Explode can wait behind an Update for seconds, and an edit typed in that wait is
 * the person's, not Explode's to replace. `render` is kept with it, as the fingerprint leaves it out.
 */
export const paneAtPress = () => ({
  fingerprint: paneFingerprint(),
  render: state.renderImage,
  selection: selectionAtPress(),
});
type PaneAtPress = ReturnType<typeof paneAtPress>;

/**
 * Turn the selected picture chart back into native, editable shapes. It adds NO renderer code: read the config off the
 * picture's tag, force `render: "shapes"`, and hand it to the ordinary in-place update with **no** `pictureBase64`;
 * that omission is the explode (`wantsPicture` goes false).
 *
 * A chart that is already native shapes is refused (`refusedAsNative`). Acts on the SELECTION, which need not be the
 * chart the pane is editing: when it is, the pane keeps what it holds and takes the new target; when not, the pane is
 * handed the exploded chart (`keepPaneThroughExplode`).
 */
export const doExplode = (pressed: PaneAtPress) => {
  // Set when the redraw is about to begin: a failure before it (the reads that find and check the picture) changed nothing, and says so.
  const phase = { writing: false };
  return runExplode(pressed, phase).catch((err: unknown) => {
    if (!phase.writing && !isStopped(err)) sayNothingChanged(err);
    throw err;
  });
};

/**
 * Say so and return true when the selected chart is not a picture. The stored config cannot say (a chart that went in
 * as a picture for being too dense keeps `render: "shapes"`), so ask the slide: a group, or a saved list of ungrouped
 * parts, is shapes; an ungrouped chart with no list is told by its anchor's fill type (not a picture: native). A host
 * that does not answer is refused rather than guessed at, since on a native chart the redraw would leave the old chart
 * beside the new one; nothing is changed and the note says to try again.
 */
async function refusedAsNative(target: EditTarget): Promise<boolean> {
  // A shape known to be no group is not asked for one: PowerPoint refuses the whole read (`EditTarget.anchorIsNoGroup`).
  const grouped = !target.anchorIsNoGroup && (await readChartShapes(target.slideId, target.shapeId))?.isGroup === true;
  let native = !!target.partIds?.length || grouped;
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
 * The chart Explode works on when nothing usable is selected: the one the pane is editing. Only when the selection is
 * proven EMPTY (a plain shape or another chart selected is the person's choice), and read by id and draw nonce
 * (`loadChartFromTarget`), never by id alone: a freed id may belong to another chart now.
 */
async function chartOfThePane(
  target: EditTarget | null,
): Promise<{ configJson: string; target: EditTarget } | "said" | null> {
  if (!target) return null;
  try {
    if (!(await readInsertSelection()).empty) return null;
    const found = await loadChartFromTarget(target);
    trace("pane", "explode: nothing selected, read the chart the pane is editing", { found: !!found });
    if (found || (await heldChartInUserGroup(target)) !== "held") return found;
    note(CHART_HELD_IN_GROUP, "err");
    return "said";
  } catch {
    return null;
  }
}

/** The one chart to explode, selected or held by the pane; null when there is none or there are several, with the note written. */
async function chartToExplode(
  held: EditTarget | null,
  selection: PressedSelection,
): Promise<{ configJson: string; target: EditTarget } | null> {
  const atPress = await selection.charts();
  if (atPress === "lost" || atPress === "unread") {
    note(atPress === "lost" ? PRESSED_CHART_LOST : PRESSED_SELECTION_UNREAD, "err");
    return null;
  }
  // Refused at the press, as the read at its turn would refuse it.
  if (atPress && !Array.isArray(atPress)) {
    sayRefusedSelection(atPress);
    return null;
  }
  if (atPress?.length === 1) return atPress[0];
  if (atPress) {
    saySeveralSelected(atPress.length);
    return null;
  }
  const selected = await oneSelectedChart();
  if (selected === "several") return null;
  const found = selected ?? (await chartOfThePane(held));
  if (found === "said") return null;
  if (!found) note("Select an inserted chart first — Explode re-draws it as native shapes.", "err");
  return found;
}

/**
 * An Explode that threw with nothing known about what it left: read the deck in a context of its own and decide from
 * THAT, not from the error (`chartsOnSlide`). The rebuilt chart is whole when its group holds every shape the redraw
 * drew. Returns:
 *   - the rebuilt chart's target when it is whole: the redraw landed and only something after it threw, so this is a
 *     success (a picture still on the slide rides along as `oldNotRemoved`);
 *   - `"said"` when a note was written: part of it landed, none of it did, or the picture is gone;
 *   - null when the slide cannot be read well enough to say, and the error stands.
 * "PowerPoint stopped answering" is said only for an error that WAS the host not answering (`isTimeout`).
 */
async function readAfterAThrow(
  old: EditTarget,
  cfg: ChartConfig,
  drew: number,
  since: number,
  err: unknown,
): Promise<EditTarget | "said" | null> {
  trace("pane", "explode stopped after the redraw started", {
    error: err instanceof Error ? err.message : String(err),
    drew,
  });
  const seen = await chartsOnSlide(old, JSON.stringify(cfg), drew, since);
  if (seen.fresh) return { ...seen.fresh, ...(seen.oldThere ? { oldNotRemoved: 1 } : {}) };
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
        ? t("The picture is still on the slide under it. Delete the new shapes, then try again.")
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
  // "Not found as a chart" is not "not on the slide": loose shapes (no group, or the settings did not land) are no chart
  // to the scan. So what the slide holds is counted and said, and "not there" only where it holds nothing.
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

async function runExplode(pressed: PaneAtPress, phase: { writing: boolean }) {
  // The pane as it is NOW, before the first await: the closing step compares against it to tell an edit typed while
  // this ran from a pane that stayed put.
  const atStart = paneFingerprint();
  const loadAtStart = lastLoad.seq;
  const targetAtStart = state.editTarget;
  const found = await chartToExplode(targetAtStart, pressed.selection);
  if (!found) return;
  // Whether the pane HELD this chart when Explode began, which is what makes "the pane differs" mean "an edit was
  // typed" (a pane that picked the chart up mid-run differs without one). From the target read BEFORE the await above,
  // like `atStart`.
  const heldAtStart = sameChart(targetAtStart, found.target);
  if (await refusedAsNative(found.target)) return;
  const stored = chartOfTag(found.configJson);
  if (!stored) return;
  const cfg = { ...fewFields(stored), render: "shapes" as const };
  // The config came out of the deck: sized before it is built.
  const scene = buildStoredScene(cfg);
  // Two doors back through the wall the insert path put up, both refused:
  // - Marks this host cannot draw (a pie's wedges, say) would explode into shapes with them MISSING.
  // - A chart over the draw budget (`wantsAutoPicture`, as at insert) would take the many minutes in which PowerPoint
  //   has been seen to die. `canPicture` matters: a host that cannot rasterise has no picture to fall back TO, so the
  //   guard stands aside.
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
      "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it stays a picture. Open it in the desktop app to explode it, or make the chart simpler.",
      "err",
      { shapes },
    );
    return;
  }
  // Same live-canvas wall as an ordinary update: look away from the slide while the shapes are drawn.
  const answer: UpdateAnswer = {};
  phase.writing = true;
  let saidWhatIsThere = false;
  const since = drawMark();
  const next = await withSlideDeselected([found.target.slideId], () =>
    updateChartInSlide(scene, found.target, { tagData: JSON.stringify(cfg), ofPicture: true }, answer),
  ).catch(async (err: unknown) => {
    // No slide-swap or picture ladder: Explode was asked for shapes. A redraw that failed BEFORE the picture was touched
    // (the shapes are drawn beside it first) leaves the picture as the pane's chart; the action guard says so. A picture
    // is never written in place, so a half-written chart cannot reach here.
    if (untouchedOf(err) || mayNotMatchOf(err)) {
      sayPressed(err, "Explode to native shapes");
      throw err;
    }
    // The redraw may have landed and a read after it failed (seen on PowerPoint for the web: all shapes on the slide
    // and "InvalidParam passed to GetItem(id)"). Say what the slide holds.
    const read = await readAfterAThrow(found.target, cfg, shapes, since, err);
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
    await sayNoChart(found.target, answer);
    return;
  }
  if (next.lost) {
    // The shapes are on the slide and the pane cannot come back to them (a web host that refuses a shape tag write).
    // The lost target must not become `state.editTarget`: the next push would resolve a dead id and do nothing.
    // `dropTarget` clears the pane's target only if it held THIS chart.
    dropTarget(found.target);
    exploded(lostSentence(next), next, "err");
    return;
  }
  // Adopt the returned target (every shape was replaced, so the old one is dead; a stale target makes the NEXT update
  // no-op), at the size the chart was kept at if the person had resized it.
  // A pane that holds THIS chart keeps its own state and takes only the target (`keepPaneThroughExplode`). One that
  // held none, or another, is handed the chart Explode worked on, UNLESS the person changed it while Explode ran: what
  // the pane held when Explode was pressed is what Explode may replace, anything since is the person's
  // (`paneStillHolds`), and the exploded chart is still one click away.
  const size = drawnSize(cfg);
  followTarget(found.target, next, { ...size, render: stored.render }, { ...size, render: cfg.render });
  let behind = false;
  let leftAlone = false;
  // The pane as it last agreed with this chart: when Explode began if it held the chart then, or as Edit selected chart
  // picked it up meanwhile.
  const agreed = heldAtStart ? atStart : lastLoad.seq !== loadAtStart ? lastLoad.fingerprint : undefined;
  if (paneStillHolds(found.target)) behind = keepPaneThroughExplode(next, agreed, size);
  else if (
    paneStillHolds(targetAtStart) &&
    paneFingerprint() === atStart &&
    atStart === pressed.fingerprint &&
    state.renderImage === pressed.render
  )
    applyConfig(next.size ? { ...cfg, ...next.size } : cfg, next, false);
  else leftAlone = true;
  // With Auto-update on its way, the edit's own timer pushes it the moment Explode is done (`maybeAutoUpdate` waits out
  // a write). ARMED, NOT TICKED: ticking the box arms nothing, so an edit typed with the box clear is still waiting for
  // the Update button.
  const autoUpdating = autoUpdateOnItsWay();
  if (leftAlone) {
    exploded("Exploded to native shapes.", next);
    return;
  }
  exploded(behind ? (autoUpdating ? EXPLODED_APPLYING_NOTE : EXPLODED_WAITING_NOTE) : inPlaceNote("exploded"), next);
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
 * The note that ends an Explode that drew: its text, and what the redraw could not do, said from the WHOLE target it
 * handed back (`updateLeftOf`, so a hand-picked list cannot leave a field out): an unsaved or unconfirmed list of
 * parts, a picture the host did not delete or could not confirm deleted, loose shapes, and old shapes left in place.
 *
 * `leftBehind` and `leftBehindUnknown` are left out, because they count the OLD chart's OTHER shapes and what Explode
 * replaces is one picture shape. Whether the picture itself went is `oldNotRemoved` / `oldUnconfirmed`.
 */
function exploded(text: string, next: LeftOfAChart, status: "ok" | "err" = "ok"): void {
  const said = explodeSentences(next);
  note(text, status);
  if (said.length) appendToNote(said.join(" "), "err");
}

/**
 * The end of an Explode of the chart the pane is holding: take the new target and leave the pane's own state as it is
 * (Explode takes tens of seconds on the web and nothing locks the pane, so `applyConfig` would discard what was typed).
 *
 * The pane takes what the slide now IS: the target (every shape was replaced, the old id is dead), the size the chart
 * was kept at (only over a size that is still the one it was `drawn` at), and `render` (a pane still saying "picture" would redraw the
 * picture Explode just replaced).
 *
 * NOTHING IS PUSHED HERE: an edit typed meanwhile armed Auto-update, whose timer waits out a write in flight
 * (`maybeAutoUpdate`), so it goes out when Explode is done, or waits behind the Update button. Calling `renderPreview`
 * to re-arm it would write the pane's reconstruction of a chart over one nothing had edited.
 *
 * Returns whether the person changed the pane while Explode ran, so the note can say the slide is behind it. `agreed`
 * is the pane as it last agreed with the chart: when Explode began, if it held the chart then, or as Edit selected
 * chart picked it up while Explode ran.
 */
function keepPaneThroughExplode(
  next: EditTarget,
  agreed: string | undefined,
  drawn: { width: number; height: number },
): boolean {
  const behind = agreed !== undefined && paneFingerprint() !== agreed;
  holdTarget(next);
  state.renderImage = false;
  const box = document.getElementById("render-image") as HTMLInputElement | null;
  if (box) box.checked = false;
  adoptKeptSize(next, drawn);
  return behind;
}

/**
 * An Explode whose update answered null. Gone: the picture is gone, so the pane's edit target is cleared only if it
 * pointed at this same chart (ids repeat from slide to slide: Duplicate Slide copies the loaded chart's id).
 * Unconfirmed: the host could not say whether the picture is still there, nothing was changed, and the pane says to try
 * again, never "no longer on the slide".
 */
async function sayNoChart(target: EditTarget, answer: UpdateAnswer): Promise<void> {
  if (answer.settingsGone) {
    note(CHART_SETTINGS_GONE, "err");
    return;
  }
  // Grouped with something of the person's own it is still on the slide: the pane keeps it, and says how to reach it.
  const held = answer.unconfirmed ? "unknown" : await heldChartInUserGroup(target);
  if (held === "unknown") {
    const left = t("PowerPoint would not confirm that chart is still on the slide, so it was left as it is.");
    note([left, t("Try again.")].join(" "), "err");
    return;
  }
  if (held === "held") {
    note(CHART_HELD_IN_GROUP, "err");
    return;
  }
  dropTarget(target);
  note(
    "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.",
    "err",
  );
}
