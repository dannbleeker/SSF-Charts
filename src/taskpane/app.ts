import { DEFAULT_SIZE } from "../core/chart";
import { insertOutcomeSentence, worthOwnSlide } from "../core/insert-cost";
import { CHART_KINDS, sampleConfig } from "../core/samples";
import { setTracing, trace } from "../core/trace";
import type { ChartConfig, ChartKind } from "../core/types";
import type { Scene } from "../core/scene";
// The Testing panel is NOT imported here — it is loaded on demand, and that is
// what keeps ~13,400 lines of harness out of every user's bundle. See the
// `import("./harness-ui")` in `wireInsert`.
import { lazy } from "../render/lazy";
import {
  addSlideForChart,
  canInsertPicture,
  canInsertSlidesFromBase64,
  chartOnItsOwnSlideAsFile,
  errorText,
  insertSceneIntoSlide,
  isPowerPointHost,
  isStopped,
  wreckageOf,
  onLateSync,
  readDeckStyle,
  asStopped,
  requestStop,
  untilStopped,
  warmCustomXmlSurface,
  wantsAutoPicture,
  takeUnnamedInsertLeft,
  takeUnnamedUntaggedInsert,
  takeBackAddedSlide,
  takeChartWentToTheSelectedSlide,
} from "../render/powerpoint";
import type { UnnamedInsertVerdict } from "../render/powerpoint";
import type { UpdateLeft } from "../render/render-types";
import { createGuard, keepDisabled, phaseNote } from "./action-guard";
import { renderGallery, applyConfig, wireTypeSearch } from "./apply-config";
import { setAutoUpdatePush, wireAutoUpdateToggle } from "./auto-update";
import { batchClauses, insertChartBatch } from "./batch-insert";
import {
  insertRestOf,
  looseAsCounted,
  looseSaid,
  ownSlideSentence,
  sayBeforeDetails,
  shapesLeftSentences,
  wentToTheSelectedSlideSentence,
  strayScratchSentence,
  type LooseCount,
} from "./failed-draw";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { wireBuildStamp } from "./build-stamp";
import { boundedRaster, chartPicture, isWebHost, wirePicturePreference } from "./chart-picture";
import { $, optionsHost } from "./dom";
import { wireAgendaInsert, wireElementInserts } from "./element-inserts";
import { wireElementPreviews } from "./elements-ui";
import { wireAgendaPreview } from "./agenda-ui";
import { doExplode } from "./explode";
import { CONFIG_HASH, refusedShape, wireExportIo } from "./export-io";
import { errorLine, localizePane, t, tn } from "./i18n";
import { updateGroupCounts, renderOptions } from "./options-panel";
import { wireActionsMenu, wireSizeInputs, wireTabs, wireTitleInput } from "./pane-chrome";
import { currentConfig, state, styleSources } from "./pane-state";
import { drawPreview, renderActionState, renderPreview } from "./preview";
import { doLoadSelection } from "./selection-load";
import { hostWorkFinished, hostWorkStarted, watchSelection } from "./selection-watch";
import { wireDatasheet } from "./sheet-history";
import { dismissOffer, offerNativeInsteadOfPicture, offerOwnSlide } from "./slow-insert-offers";
import { planInsert, planOnOwnSlide, replanIfMoved, slideShowing } from "./insert-plan";
import type { Placed } from "./slide-placement";
import { doSameScale, sameScaleNote } from "./same-scale";
import { appendToNote, note, noteUntilEdit, onStopRequested, whileUserDecides } from "./status";
import { syncHostOnlyButtons, wireStyleButtons } from "./style-ui";
import { guardHeldKeys } from "./held-key";
import { wireTemplates } from "./template-ui";
import { updateChartOnSlide } from "./update-chart";
import { dropTarget } from "./edit-target";
import { inWriteTurn, stopNote } from "./write-turn";

// Re-exported for the tests that reach them through the pane's entry module.
export { layOutValueLines } from "./value-lines";
export { sameScaleNote };

/**
 * Wire every control that works without PowerPoint, in the order the pane has
 * always booted them, and draw the first chart. The host-only buttons are
 * `wireInsert`'s, once Office is ready.
 */
function wirePaneControls(): void {
  guardHeldKeys();
  wireDatasheet();
  wireTitleInput();
  wireTabs();
  wireActionsMenu();
  wireTypeSearch();
  optionsHost.addEventListener("change", updateGroupCounts);
  /**
   * THE REMEMBERED PICTURE PREFERENCE, SHOWN.
   *
   * `state.renderImage` is seeded from storage when the pane boots, but the only
   * place the checkbox is synced from state is `applyConfig` — which runs when a
   * chart is LOADED, not at startup. Without this line the pane would open with
   * the preference on and the box unticked: it would insert pictures while
   * telling the user it was drawing shapes, which is a worse fault than not
   * remembering the choice at all.
   *
   * Found by the test for the preference, not by reading the code.
   */
  {
    const renderBox = document.getElementById("render-image") as HTMLInputElement | null;
    if (renderBox) renderBox.checked = state.renderImage;
  }
  renderGallery();
  renderOptions();
  renderPreview();
  renderActionState();
  wireExportIo();
  wireElementPreviews();
  wireTemplates();
  wireStyleButtons();
  wireAgendaPreview();
  wireAutoUpdateToggle();
  wirePicturePreference();
}

// The timer's write is the pane's own Update; it is handed over here because the
// preview that arms it sits below the insert flow in the import graph.
// A failure here has no clicked control to attribute it to, so it names itself;
// a stop is the user's own doing and stays silent unless it took the chart with
// it (see `stopNote`).
setAutoUpdatePush(() =>
  doInsert(false)
    .catch((err: unknown) => {
      if (isStopped(err)) {
        if (wreckageOf(err)) note(stopNote(err), "err");
        return;
      }
      trace("pane", "auto-update failed", { error: errorText(err) });
      note("Auto-update failed: {error}", "err", { error: errorLine(err) });
    })
    .finally(() => {
      // Not under a guard, so the blank slide an off-screen redraw could not remove is said here (see `takeStrayScratchSlides`).
      const stray = takeStrayScratchSlides();
      if (stray) appendToNote(strayScratchSentence(stray), "err");
    }),
);
wirePaneControls();

/**
 * Put a question to the user (the slow-insert offer) and wait for the answer, UNLESS they press Stop first.
 *
 * Stop is a flag the render loops read between batches, and an insert waiting on the offer is between none: it sat
 * there with the box open and its buttons live, and an answer clicked after Stop inserted the chart the user had
 * cancelled. Stop now takes the offer down, and the insert ends as stopped (`isStopped`, so the guard says "Stopped"
 * and not "Failed") with nothing drawn.
 */
async function askUser<T>(offer: Promise<T>): Promise<T> {
  const stopped = Symbol("stopped");
  const answer = await whileUserDecides(untilStopped<T | typeof stopped>(offer, stopped));
  if (answer !== stopped) return answer;
  dismissOffer();
  throw asStopped(undefined);
}

async function doInsert(asNew: boolean) {
  hostWorkStarted();
  // Whether this was an UPDATE when it was asked for — read now, before it waits
  // for a turn. See `runInsert`.
  const updating = !asNew && state.editTarget !== null;
  try {
    return await inWriteTurn(() => runInsert(asNew, updating));
  } finally {
    hostWorkFinished();
  }
}

/** The clause an Insert adds to its finishing note when the pane's chart was edited while it waited on a question. */
const CHART_AS_PRESSED = "The chart has the data from when you pressed Insert, not the edits made since.";

/**
 * The Insert's draw, and what it owes the slide it added for the chart (`ownSlideId`, "put it on a slide of its own"): a draw that fails
 * takes that slide back out when it is proved ours and empty and the error says what became of it; a chart that went on the selected
 * slide because the added one never showed up in the deck is said to have, in `setbacks`.
 */
async function insertAndAccountForOwnSlide(
  scene: Scene,
  opts: Parameters<typeof insertSceneIntoSlide>[1],
  ownSlideId: string | undefined,
  setbacks: string[],
): ReturnType<typeof insertSceneIntoSlide> {
  takeChartWentToTheSelectedSlide();
  let inserted;
  try {
    inserted = await insertSceneIntoSlide(scene, opts, phaseNote);
  } catch (err) {
    if (ownSlideId) sayBeforeDetails(err, ownSlideSentence(await takeBackAddedSlide(ownSlideId)));
    throw err;
  }
  if (ownSlideId && takeChartWentToTheSelectedSlide()) setbacks.push(wentToTheSelectedSlideSentence());
  return inserted;
}

async function runInsert(asNew: boolean, updating = false) {
  // The pane's own config; the size a chart is drawn at is worked out per slide (`planInsert`) and never carried between them.
  const base = currentConfig();
  // The chart this action works on, read BEFORE its first await and carried
  // through every one after it. `state.editTarget` is whatever the pane holds
  // NOW, and the pane keeps moving while the host works — see `paneStillHolds`.
  // Reading it after `await chartPicture` sent the config of the chart the
  // action began with to whichever chart the user had loaded in the meantime.
  const began = state.editTarget;
  // The size the pane held then, for the same reason: see `adoptKeptSize` below.
  const sizeAtStart = { width: state.width, height: state.height };
  /**
   * AN UPDATE THAT WAITED FOR ITS TURN AND FOUND NO CHART TO UPDATE IS OVER, NOT A
   * NEW INSERT.
   *
   * The queue (`inWriteTurn`) makes a clicked Update wait behind an auto-update's
   * write and read the pane — config and target — only when its turn comes, so it
   * writes to the chart the write ahead of it returned and not the one that write
   * replaced. But "no target" decides update-versus-insert just below, and the
   * write ahead can end by clearing the target with the chart still on the slide:
   * lost its settings, swapped, duplicated, redrawn untagged. The click then fell
   * through to the new-chart branch and put a SECOND copy next to it (26 shapes
   * and two tagged charts where there had been 13 and one), over the note that
   * explained what the first write had done, with the button reading "Insert into
   * slide". The timer got its own guard for exactly this (`maybeAutoUpdate`);
   * a click that was already queued had none.
   *
   * Nothing is said here: the write ahead ended with a note of its own, and it
   * is the one that says why the chart cannot be updated any more. The person
   * presses Insert again if they want a new one.
   */
  if (!asNew && updating && !began) {
    trace("pane", "queued update dropped: the write before it left no chart to update");
    return;
  }
  if (!asNew && began) {
    await updateChartOnSlide(base, began, sizeAtStart);
    return;
  }
  // New chart: the selected placeholder's bounds when one is selected, else a free place on the slide; see `planInsert`.
  let { cfg, at, occupied, scene, sceneShapes } = await planInsert(base);
  /**
   * THE SLOW-INSERT OFFER. Adding to a loaded slide costs several times what
   * the same chart costs on an empty one, and nothing used to say so — the pane
   * simply looked hung for half a minute.
   *
   * Offered on `worthOwnSlide`, not on `isSlowInsert`. Slow is not the same as
   * worth moving: a big chart is slow on a blank slide too, and offering a new
   * slide there would cost a slide and save nothing.
   *
   * Priced from `occupied`, the read this path ALREADY made to place the chart.
   * No second host call: an earlier draft added one, and duplicating a read the
   * insert had just done is the "adding counting sites moves the baseline"
   * mistake this repo warns about.
   *
   * `occupied === null` means the host would not say. Treated as UNKNOWN rather
   * than empty and left silent: a warning that fires because a read failed is
   * worse than one that never fires.
   *
   * That guard is INTENT, not protection, and the mutation check is what said
   * so. Pricing a refused read as an empty slide instead leaves every test
   * green and cannot be caught by any — `worthOwnSlide(n, 0)` is false for
   * every n, since the empty-slide estimate is never at most half of itself, so
   * "unknown" and "empty" reach the same silence by different routes. It is
   * kept because the day this rule stops being a ratio against the empty-slide
   * cost, the two stop agreeing and the difference becomes real.
   */
  let ownSlideId: string | undefined;
  /**
   * WHAT WENT WRONG ON THE WAY, collected rather than posted.
   *
   * `note()` is one slot and the last write wins, so a setback posted here was
   * destroyed by `phaseNote` moments later — the insert's first act is a busy
   * note into the same element, which is why "After the insert, never before"
   * is already written down further down this function. The user's chosen route
   * had failed and the pane told them only the outcome.
   *
   * AN ARRAY, NOT A STRING, because two can stack: the generated-slide fallback
   * leaves `pricedShapes` at 1, and one shape onto a slide already holding
   * fifty-odd still prices past `SLOW_INSERT_MS` — so the own-slide offer fires
   * after it and can fail too. Two failed routes are one bad host, and the user
   * should hear about both.
   *
   * Translated at PUSH time: the first carries an interpolated count, so it has
   * stopped being a catalogue key by the time it is composed. See
   * `insertOutcomeSentence`.
   */
  const setbacks: string[] = [];
  /**
   * A QUESTION IS ANSWERED WHERE THE USER IS, NOT WHERE THEY PRESSED.
   *
   * The box stays open as long as they like, and they can go to another slide meanwhile. `at` was worked out on the
   * slide they pressed on: answered "Add here anyway" from an empty slide 2, the chart was squeezed into slide 1's free
   * corner and the note said it sat beside a last chart that is not on that slide. So once the answer is in, the plan,
   * the scene and the picture are made again for the slide now showing (`replanIfMoved`), and the second question is
   * not put again: they answered one already, and a crowded slide 2 is theirs to have chosen.
   *
   * The slide is read BEFORE the box opens (callers pass `await slideShowing()` ahead of the offer, which opens it when
   * it is built), and only on this slow path. `pricedShapes` below is not refreshed: it only gates the second question,
   * which `answered` has already closed by then.
   */
  let answered = false;
  // Whether the pane put a question to the user at all: the chart can only have been edited under an open question's feet then.
  let questioned = false;
  const asked = async <T>(shown: string | null, offer: Promise<T>): Promise<T> => {
    questioned = true;
    const answer = await askUser(offer);
    const moved = await replanIfMoved(shown, base);
    if (moved) {
      ({ cfg, at, occupied, scene, sceneShapes, pic } = moved);
      answered = true;
    }
    return answer;
  };
  /**
   * THE PICTURE IS DECIDED BEFORE THE OFFER, because the offer quotes a TIME and
   * the time depends on it.
   *
   * `chartPicture` used to run twenty lines below this, after the question had
   * already been asked and answered. So a user who had ticked "Insert as
   * picture" — a checkbox that has shipped for some time — was told a violin
   * onto a sixty-shape slide "takes about 7 minutes", when what was about to
   * happen was one `setImage` and one sync. The sentence was describing an
   * insert the pane had already decided not to perform.
   *
   * Rasterising first costs about 700ms before the question appears. That is the
   * price of the number being true.
   */
  let pic = await chartPicture(cfg, scene);
  // WHAT WILL ACTUALLY BE INSERTED, not what the scene contains. A picture is
  // one shape and one sync — `wantsPicture` in the renderer takes that path on
  // the PAYLOAD, so `png` being present is the honest test, not `cfg.render`.
  const pricedShapes = pic.png ? 1 : sceneShapes;
  /**
   * THE BUDGET FORCED A PICTURE — so ask, instead of just doing it.
   *
   * Guarded on `pic.png` and on the budget predicate together: this is only the
   * charts the renderer refused to draw here, not every picture. A user who
   * ticked "Insert as picture" asked for one and is not questioned about it,
   * which is why `cfg.render !== "image"` is part of the test.
   *
   * See `offerNativeInsteadOfPicture` for the measurements and for why the
   * choice is put to the user rather than taken for them.
   */
  if (
    pic.png &&
    cfg.render !== "image" &&
    canInsertSlidesFromBase64() &&
    wantsAutoPicture(sceneShapes, { web: isWebHost(), canPicture: canInsertPicture(), alreadyPicture: false }) &&
    (await asked(await slideShowing(), offerNativeInsteadOfPicture(sceneShapes))) === "own-slide"
  ) {
    note("Building a slide for it…", "busy");
    // Sized for the empty slide it goes on, not for the crowded one it was asked about (`planOnOwnSlide`).
    const own = await planOnOwnSlide(base, cfg);
    const landed = await chartOnItsOwnSlideAsFile(own.scene, own.cfg);
    if (landed === 1) {
      dropTarget(began);
      note("Added on a slide of its own, as editable shapes. Select it and this pane reloads its data.", "ok");
      return;
    }
    // ANY other outcome falls through to the picture, which is the floor. A
    // landed count that is not exactly 1 means the host took something other
    // than what was handed over, and `insertSlidesFromPptx` measures that from
    // a before-and-after slide count rather than trusting the call not to throw.
    setbacks.push(
      t("Could not add the slide{took} — inserting here as a picture.", {
        took: landed > 1 ? ` (the host took ${landed})` : "",
      }),
    );
  }
  if (occupied && worthOwnSlide(pricedShapes, occupied.length) && !answered) {
    const choice = await asked(
      await slideShowing(),
      offerOwnSlide(
        occupied.length,
        // Offer the switch only when there is something to switch TO: a host that
        // can rasterise, and a chart not already going in as one.
        !pic.png && canInsertPicture(),
      ),
    );
    if (choice === "picture") {
      // The user chose it here rather than in the pane, so the CONFIG changes —
      // both auto-picture guards downstream test `cfg.render === "image"`
      // literally, and a sibling flag would slip past them.
      cfg.render = "image";
      pic = await chartPicture(cfg, scene);
      // NAMES THE CHOICE ONLY. `chartPicture` always returns a `warn` on this
      // path ("Couldn't rasterize the chart — inserted native shapes instead."),
      // and the old wording here repeated it almost verbatim — composing the two
      // would have said the same thing twice. This says which choice failed and
      // lets the outcome carry the remedy.
      if (!pic.png) setbacks.push(t("Could not render the picture you chose."));
    }
    if (choice === "own-slide") {
      note("Adding a slide…", "busy");
      // `null` when the host dropped the add even after `addSlides` retried. The
      // chart then goes where the user originally asked — slowly, but it goes.
      // Losing the offer is a nuisance; losing the chart is not acceptable.
      ownSlideId = (await addSlideForChart()) ?? undefined;
      if (!ownSlideId) setbacks.push(t("Could not add a slide — inserting here instead."));
      else {
        // The chart is drawn on a blank slide: place, size and note are that slide's (`planOnOwnSlide`).
        const own = await planOnOwnSlide(base, cfg);
        ({ cfg, at, scene, sceneShapes } = own);
        if (own.pic) pic = own.pic;
      }
    }
  }
  // PLACEMENT IS RECOMPUTED FOR AN EMPTY SLIDE. `at` was cascaded around the
  // shapes on the CROWDED slide, so carrying it over would drop the chart into
  // a corner of a blank one for no reason — offset from obstacles that are not
  // there.
  const place = ownSlideId ? { left: 60, top: 90 } : { left: at.left, top: at.top };
  // Rendered ABOVE, before the offer, so the time it quoted could be true. Not
  // re-rendered here: a second rasterise of the same scene is 700ms spent to
  // produce the same bytes.
  const { png, warn } = pic;
  const inserted = await insertAndAccountForOwnSlide(
    scene,
    { tagData: JSON.stringify(cfg), ...place, pictureBase64: png, ...(ownSlideId ? { slideId: ownSlideId } : {}) },
    ownSlideId,
    setbacks,
  );
  // Insert as new lets go of the chart it copied, so the next push cannot
  // overwrite it — but only while the pane still shows that chart. A new chart
  // takes seconds to draw; clearing whatever the pane holds when it ends turned
  // a chart opened meanwhile into "Insert into slide", and its next push put a
  // duplicate on the slide. A plain Insert began with no target, so it clears
  // nothing.
  dropTarget(began);
  // After the insert, never before: phaseNote would have overwritten it.
  //
  // A chart with no config tag is on the slide and is not an SSF chart: click
  // it and the pane says so, reopen the deck and the settings are gone for
  // good. The renderer has always known — `groupAndTagAll` returns `tagged` —
  // and this path threw the whole return away, so `guard()` printed "Done." in
  // green over it. The demo path has a repair pass for exactly this; the
  // everyday insert has none, which makes saying so the only thing left.
  /**
   * CHOSEN BELOW, POSTED ONCE, so a setback can lead it. `undefined` is an ordinary insert with
   * nothing to report. See `insertOutcome`.
   */
  const outcome = insertOutcome(
    inserted,
    warn,
    at,
    inserted ? "tagged" : takeUnnamedUntaggedInsert(),
    sceneShapes === 0 && !png,
    inserted ? {} : takeUnnamedInsertLeft(),
  );
  /**
   * SETBACK FIRST, and RED whenever there is one.
   *
   * A setback beside an "ok" placement is an error overall — the user's choice
   * did not happen, and reporting that in green is the defect this replaces.
   *
   * The outcome is translated HERE and the setbacks were translated at push
   * time, so `insertOutcomeSentence` only joins. Passing the joined string to
   * `note` is safe precisely because both halves are already localised: `t()`
   * misses on the join and returns it unchanged, which is the documented
   * fallback rather than an accident.
   *
   * THE THIRD BRANCH IS LOAD-BEARING. A setback with no outcome must still
   * post, or nothing settles and `guard` paints "Done." in green over a
   * failure — which is worse than the bug being fixed. It is also the case that
   * used to end on "Working… done" in busy blue, because the setback settled,
   * suppressed "Done.", and left the phase note as the last thing written.
   */
  const said = insertOutcomeSentence(setbacks, outcome ? t(outcome.text) : "");
  /**
   * THE CHART HAS THE DATA FROM WHEN INSERT WAS PRESSED, and the note says so when the pane has moved on.
   *
   * `base` was read before the first await and every plan, scene and picture is made from it, so edits made while a
   * question was open are not in the chart: what lands is what the person asked for when they pressed the button.
   * That is kept (the alternative is a chart that is neither what was pressed nor what is on screen when it lands),
   * and said, in one clause on the finishing note, only when the pane differs from `base` by then.
   */
  const stale = questioned && JSON.stringify(currentConfig()) !== JSON.stringify(base) ? t(CHART_AS_PRESSED) : "";
  const last = stale ? [said || t("Done."), stale].join(" ") : said;
  if (last) note(last, setbacks.length || outcome?.status === "err" ? "err" : "ok");
}

/**
 * `ownInsertOutcome` and then whatever else the Insert left on the slide: the whole record of `UpdateLeft` (`insertRestOf`) is read,
 * from the target, or, when the Insert got no id and so returned no target, from what the renderer noted for it
 * (`takeUnnamedInsertLeft`). The refused picture's leftover rectangle was the field this layer dropped; the next one is not.
 */
function insertOutcome(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  warn: string | undefined,
  at: Placed,
  unnamed: UnnamedInsertVerdict,
  drewNothing: boolean,
  unnamedLeft: Partial<UpdateLeft>,
): { text: string; status: "ok" | "err" } | undefined {
  const own = ownInsertOutcome(inserted, warn, at, unnamed, drewNothing, inserted ?? unnamedLeft);
  const more = drewNothing ? [] : shapesLeftSentences(insertRestOf(inserted ?? unnamedLeft));
  if (!more.length) return own;
  return { text: [own ? t(own.text) : "", ...more].filter(Boolean).join(" "), status: "err" };
}

/**
 * The first fact an Insert has to tell about a chart that is on the slide: its settings were not saved or not confirmed, or the
 * list of its shapes was not. `undefined` when none of those happened. `saysLoose` is set when the sentence already tells how many
 * shapes sit loose, so the caller does not say it twice.
 *
 * A chart whose shapes no group holds AND whose settings were refused is not a chart on the slide but N loose shapes, and "insert it
 * again" would give the user a second set: it says so, and says to delete them first or group them by hand.
 */
function insertHeadline(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  lost: "no-config" | "unknown-shape" | undefined,
  loose: LooseCount,
  ungrouped: boolean,
): { text: string; saysLoose: boolean } | undefined {
  if (lost === "no-config") {
    // Every shape of the chart is loose, the anchor too, and the chart cannot be re-opened.
    if (loose.n && ungrouped)
      return {
        text: tn(
          loose.n,
          "The chart is on the slide as 1 loose shape, and PowerPoint would not save its settings onto it — the pane cannot re-open it. Delete it and insert the chart again.",
          "The chart is on the slide as {n} loose shapes, and PowerPoint would not save its settings onto them — the pane cannot re-open it. Delete them and insert it again, or select them and group them by hand.",
          { n: loose.n },
        ),
        saysLoose: true,
      };
    // No id was read back, and no config either: on the slide and not an SSF chart, which a target
    // would have said by `lost`. A chart that is tagged and merely unnamed has nothing to report.
    return {
      text: t(
        "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open " +
          "this one. Insert it again if you need to keep editing it.",
      ),
      saysLoose: false,
    };
  }
  // No id, and the slide would not say whether the config landed: not "Done.", and not a claim it is lost.
  // The same words for a chart whose id was read and whose settle could not see or confirm the config (`lost: "unknown-shape"`).
  if (lost === "unknown-shape")
    return {
      text: t(
        "The chart is on the slide, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert again.",
      ),
      saysLoose: false,
    };
  if (inserted?.partsUnlisted)
    return {
      text: t(
        "The chart is on the slide, but PowerPoint would not save the list of its shapes — an Update will draw the " +
          "new chart and leave the old shapes where they are. Delete them by hand afterwards, or insert it again.",
      ),
      saysLoose: false,
    };
  if (inserted?.partsUnlistedUnknown)
    return {
      text: t(
        "The chart is on the slide, but PowerPoint did not confirm the list of its shapes was saved — an Update may " +
          "draw the new chart and leave the old shapes where they are. Check the slide afterwards, or insert it again.",
      ),
      saysLoose: false,
    };
  return undefined;
}

/**
 * What the pane says about the chart an Insert just drew, apart from any setback.
 *
 * A chart the host would not tag, one whose list of shapes it would not save, shapes no group holds, a rasterizer warning, then
 * where the chart went. `undefined` is an ordinary insert.
 *
 * THE FIRST THREE ARE TOLD TOGETHER, NOT THE FIRST THAT MATCHES. This returned the first sentence that matched, so a chart that
 * was both unsaved and loose said only that the pane could not re-open it, and its own advice ("insert it again") gave the user
 * a second copy beside the loose shapes of the first; and a rasterizer's "X will be missing" went unsaid beside any of them.
 * Each is a fact the user acts on, so each is said, in the order they matter, in one note. The placement is not: it is good
 * news, and only said when there is nothing else.
 */
function ownInsertOutcome(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  warn: string | undefined,
  at: Placed,
  unnamed: UnnamedInsertVerdict,
  drewNothing: boolean,
  left: Partial<UpdateLeft>,
): { text: string; status: "ok" | "err" } | undefined {
  // First: a chart with no marks has no shape to carry a config, and blaming PowerPoint for that is wrong.
  if (drewNothing) return { text: "Nothing was drawn — the chart has no values to draw.", status: "err" };
  const lost =
    inserted?.lost ?? (unnamed === "untagged" ? "no-config" : unnamed === "unknown" ? "unknown-shape" : undefined);
  const counted = { ...left, ...(lost ? { lost } : {}) };
  const head = insertHeadline(inserted, lost, looseAsCounted(counted), !!left.looseUngrouped);
  const facts = [head?.text, ...(head?.saysLoose ? [] : looseSaid(counted)), warn].filter(Boolean);
  if (facts.length) return { text: facts.join(" "), status: "err" };
  // Say where it went as well as whether it was scaled. A chart that appears
  // BESIDE the last one rather than under it is the one placement outcome a
  // user has no reason to expect, and silence about it reads as the add-in
  // having put the chart somewhere at random.
  if (at.moved === "beside")
    return {
      text: at.shrunk
        ? "Placed beside the last chart and scaled to fit — drag or resize it as you like."
        : "Placed beside the last chart — drag or resize it as you like.",
      status: "ok",
    };
  if (at.shrunk)
    return { text: "Scaled to fit the space left on the slide — drag or resize it as you like.", status: "ok" };
  return undefined;
}

/**
 * The charts in the JSON box for Insert batch: an array, or one config. Text that is not JSON gets Import's
 * "Invalid JSON: ..." note and no charts; the parser's bare message reads as an add-in crash.
 */
function batchConfigsFromBox(): ChartConfig[] | undefined {
  let parsed: unknown;
  try {
    parsed = JSON.parse(($("json-io") as HTMLTextAreaElement).value);
  } catch (err) {
    noteUntilEdit("Invalid JSON: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return undefined;
  }
  return (Array.isArray(parsed) ? parsed : [parsed]) as ChartConfig[];
}

/**
 * Wire the pane's controls. ASYNC since 2026-09-29, and only at the very end.
 *
 * Everything the product needs is wired synchronously, exactly as before — the
 * single `await` is the last statement in the Office branch, loading the Testing
 * panel's chunk. So a user's pane is fully usable at the same moment it always
 * was; what changed is that a pane which asked for the harness finishes a little
 * later than the module's evaluation does.
 *
 * That gap is why `harnessReady` exists. Nothing in the product waits on it.
 */
async function wireInsert() {
  const insertBtn = $("insert") as HTMLButtonElement;
  const insertNewBtn = $("insert-new") as HTMLButtonElement;
  const loadBtn = $("load-selection") as HTMLButtonElement;
  if (isPowerPointHost()) {
    note("");
    insertBtn.disabled = false;
    loadBtn.disabled = false;
    const guard = createGuard(insertBtn);
    // Not through `guard()`: this button must stay live precisely WHILE a
    // guarded action is running, which is the one state guard() disables things
    // in. It queues no host work of its own — it sets a flag the render loops
    // read at their next batch boundary.
    // The button's own "Stopping…" feedback lives with the strip — see
    // `onStopRequested`.
    onStopRequested(requestStop);
    insertBtn.addEventListener(
      "click",
      guard(() => doInsert(false)),
    );
    insertNewBtn.addEventListener(
      "click",
      guard(() => doInsert(true)),
    );
    loadBtn.addEventListener("click", guard(doLoadSelection));
    $("selection-banner-load").addEventListener("click", guard(doLoadSelection));
    // Explode needs the same host surface as "Edit selected chart" (it reads the
    // selection's tag), so it lives or dies with the same gate.
    const explodeBtn = $("explode") as HTMLButtonElement;
    explodeBtn.disabled = false;
    explodeBtn.addEventListener("click", guard(doExplode));
    watchSelection();
    const sameScaleBtn = $("same-scale") as HTMLButtonElement;
    sameScaleBtn.disabled = false;
    sameScaleBtn.addEventListener(
      "click",
      guard(() => doSameScale("deck")),
    );
    const sameScaleSelBtn = $("same-scale-sel") as HTMLButtonElement;
    sameScaleSelBtn.disabled = false;
    sameScaleSelBtn.addEventListener(
      "click",
      guard(() => doSameScale("selection")),
    );
    const batchBtn = $("json-insert-batch") as HTMLButtonElement;
    batchBtn.disabled = false;
    batchBtn.addEventListener(
      "click",
      guard(async () => {
        const configs = batchConfigsFromBox();
        if (!configs) return;
        // A write like any other: it adds slides, and `addSlideForChart` names
        // the one it added by diffing the deck, which another write adding one
        // at the same moment makes unattributable.
        const ran = await inWriteTurn(() => insertChartBatch(configs));
        // Stopped between charts: `guard` posts the stop, and a count here would
        // read as a verdict on a batch that was cut short.
        if (ran.stopped) return;
        /**
         * ONE NOTE, COMPOSED — the fourth instance of this class.
         *
         * These were three sequential `note()` calls into a channel that holds
         * ONE value, so the last write won and every earlier fact was gone.
         * With both a rescue and a degrade only the degraded clause survived,
         * which is the worst of the three outcomes: the rescued charts are
         * exactly the ones "Explode to native shapes" turns back, so the user
         * was steered away from the one control that recovers them.
         * `pane-host-actions.test.ts` already guards that steering from the
         * other direction.
         *
         * `sameScaleNote` is the composer the insert, update and same-scale
         * sites already share — outcome first, one clause per non-zero
         * qualifier, `err` only when something actually degraded or was
         * skipped. The clause keys are prefix-free, so composing them does not
         * say "Inserted" twice.
         */
        const said = sameScaleNote({
          ...batchClauses(ran, configs.length),
          rescued: ran.rescued
            ? tn(
                ran.rescued,
                '1 chart was too dense for this host and went in as a picture — "Explode to native shapes" turns it back.',
                '{n} charts were too dense for this host and went in as pictures — "Explode to native shapes" turns them back.',
                { n: ran.rescued },
              )
            : "",
          degraded: ran.degraded
            ? tn(
                ran.degraded,
                "1 image chart fell back to native shapes.",
                "{n} image charts fell back to native shapes.",
                {
                  n: ran.degraded,
                },
              )
            : "",
        });
        note(said.text, said.status);
      }),
    );
    wireElementInserts(guard);
    wireAgendaInsert(guard);
    // A call we gave up on may still answer. Whatever it says is the only
    // evidence we get about a host that went quiet, so surface it even though
    // the action has already failed — the note is stale by then, but the
    // information is what a bug report needs.
    onLateSync((msg) => note("Host answered late — {message}", "err", { message: msg }));
    /**
     * The Testing panel, loaded ONLY when the pane was opened with `?harness=1`.
     *
     * ── WHAT THIS TAKES OUT OF WHAT A USER DOWNLOADS ────────────────────────
     * Six modules, ~13,400 lines, none of which any user has ever been able to
     * reach: `harness-ui.ts` and the five files imported by it and nothing else
     * in `src/` — `selftest.ts`, `host-probe.ts`, `experiments.ts`,
     * `core/demo.ts` and `crashlog.ts`. Every published build has shipped the
     * project's own test harness to every customer.
     *
     * The static `import { wireHarness } from "./harness-ui"` was the only thing
     * holding them in, which is what yesterday's extraction was for.
     *
     * ── A BUILD FLAG WOULD HAVE BEEN WRONG ──────────────────────────────────
     * `TESTING_UI_NEEDS_OPT_IN`'s comment gives the reason and it applies here
     * with more force: a build flag means the bundle users get is not the bundle
     * the round loop tests, and this project's whole validation rests on those
     * being the same artifact — `round.mjs` refuses to run when HEAD and the
     * deployed stamp differ, for exactly that reason. A dynamic import is the
     * SAME artifact at the same sha, split into two files. One build, one
     * deployment; the driver's manifest asks for the second chunk and a user's
     * never does.
     *
     * ── THROUGH `lazy()`, WHICH EXISTS BECAUSE THIS FAILED ONCE ─────────────
     * A deploy replaces the whole hashed `assets/` directory, and a pane open
     * across one is holding an index that names chunks the server no longer has.
     * The 4:3 leg of the 2026-08-28 cycle died on exactly that, showing the user
     * a raw browser message about a URL. `lazy` turns it into a sentence about
     * reopening the pane. A bare `import()` here would reintroduce the failure
     * unnamed — which is worse than before, because until today nothing on this
     * path could produce it.
     *
     * ── AND IT IS CAUGHT, NOT THROWN ────────────────────────────────────────
     * A pane whose panel would not load is still a working pane: the product's
     * own controls are already wired above. So the note says what happened and
     * `wireInsert` resolves anyway. For the round driver this is the right
     * failure too — `round.mjs` will not find its buttons, and the pane says why
     * rather than looking like a build with no harness in it.
     *
     * PASSED, NOT IMPORTED: that module cannot import this one without closing
     * an ESM cycle — and `test/import-cycles.test.ts` deliberately does not
     * count dynamic imports, so from this line on it could no longer see one.
     * `guard` and `keepDisabled` are this closure's; the other two are module
     * scope. The status strip it also needs is `./status`, which both files
     * import.
     */
    if (harnessWanted) {
      try {
        const panel = await lazy(() => import("./harness-ui"), "the testing panel");
        panel.wireHarness({ guard, keepDisabled, boundedRaster, isWebHost });
        // ONLY NOW. See `revealTestingSection` — the section stays out of the
        // accessibility tree until its buttons have listeners, so the round
        // driver cannot find one it could click into nothing.
        revealTestingSection();
      } catch (err: unknown) {
        // Left hidden on purpose: a panel of dead buttons is worse than no
        // panel, and this is the note that says which happened.
        note(errorLine(err), "err");
      }
    }
  } else {
    insertBtn.disabled = true;
    loadBtn.disabled = true;
    ($("agenda-insert") as HTMLButtonElement).disabled = true;
    note("Not running inside PowerPoint — use Download SVG, or sideload the manifest to insert native shapes.");
    // No host, so no panel to wire — and that was true before the panel became
    // a dynamic import too. Showing the section preserves exactly what this
    // branch has always rendered; hiding it here would be a new behaviour
    // smuggled in by a change about bundle size.
    revealTestingSection();
  }
}

// Ribbon deep-link: taskpane.html?kind=waterfall preselects a chart type;
// ?tab=elements opens a tab and ?el=harvey focuses that element's card
// (the ribbon's "Insert element" menu uses these).
const deepLink = new URLSearchParams(location.search);

/**
 * Does the Testing section have to be asked for, or is it simply there?
 *
 * **THE PRODUCT SHIPS ITS OWN TEST HARNESS IN ITS UI.** The Automation tab's
 * first half is `Testing` — demo deck, self-test, host probe, one experiment,
 * download run log, clean up the last round — and every published build has
 * carried it, ungated, to every user. It is written for the person who runs the
 * round loop, and it reads that way: "the fake host every test runs against",
 * "a full round takes minutes and leaves its slides behind", "clean up the last
 * round". A stranger cannot parse it, and two of those buttons change their
 * document.
 *
 * That is fine for a sideloaded tool and is a problem for a store listing,
 * where a reviewer opens every tab cold.
 *
 * **WHY A URL PARAMETER AND NOT A BUILD FLAG.** A build flag would mean the
 * bundle users get is not the bundle the round loop tests, and this project's
 * whole validation rests on those being the same artifact — `round.mjs` refuses
 * to run when HEAD and the deployed stamp differ, for exactly that reason. One
 * build, one deployment; only the manifest differs. `build-manifest.mjs`
 * already emits more than one manifest, so the harness gets one carrying
 * `?harness=1` and users get one that does not.
 *
 * **HIDDEN, NOT REMOVED.** `hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find` — so an un-opted-in
 * pane genuinely cannot be driven — while leaving the nodes in place so the
 * queries app.ts makes at init keep working. Removing the subtree would mean
 * auditing every one of those, for no gain.
 *
 * **ON SINCE 2026-09-29, AND THE CONDITION FOR IT WAS THE DRIVER.** This shipped
 * `false` because flipping it alone would have hidden the section from the round
 * loop too and stopped it. `round.mjs` sideloads `manifest-harness.xml`, which
 * carries `?harness=1` on every task-pane URL, so the loop is unaffected and the
 * flip costs it nothing. The owner's call, made; what a user receives changed
 * with it.
 *
 * **AND SINCE THE PANEL BECAME A DYNAMIC IMPORT, IT DOES UNSHIP IT.** The five
 * modules only `harness-ui.ts` imports — ~13,400 lines — are a separate chunk
 * that a pane without this parameter never fetches. `hidden` is still what stops
 * a user SEEING the section; the import is what stops them downloading it.
 */
const TESTING_UI_NEEDS_OPT_IN = true;
/** Whether this pane is allowed the Testing panel at all. */
const harnessWanted = !TESTING_UI_NEEDS_OPT_IN || deepLink.get("harness") === "1";
if (TESTING_UI_NEEDS_OPT_IN && deepLink.get("harness") !== "1") {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
  // HIDING A CONTROL DOES NOT TURN IT OFF, and the first draft of this gate
  // shipped exactly that trap. `#demo-trace` lives inside the section above,
  // ships `checked`, and `wireInsert` reads `traceToggle?.checked` at boot to
  // call `setTracing(true)` — which reaches `enableExtendedErrorLogging`. So
  // hiding the section would have left verbose tracing ON for every user, with
  // the only switch for it now invisible. `hidden` removes an element from the
  // accessibility tree; it does not uncheck a checkbox.
  //
  // Both halves, because the ORDER is not guaranteed: unchecking handles the
  // case where `wireInsert` has not run yet, and `setTracing(false)` handles
  // the case where it already has. Doing only one of them works by accident of
  // load order, which is the kind of fix that comes back.
  const traceToggle = document.getElementById("demo-trace") as HTMLInputElement | null;
  if (traceToggle) traceToggle.checked = false;
  setTracing(false);
}

/**
 * THE PANEL DOES NOT APPEAR UNTIL ITS BUTTONS WORK.
 *
 * `#testing-section` ships visible in `taskpane.html`, and until 2026-09-29 that
 * was safe: `wireHarness` ran synchronously inside `wireInsert`, so by the time
 * anything could read the DOM the listeners were on. A dynamic import opens a
 * window between the two in which every `demo-*` button is present and inert.
 *
 * THE ONE THAT READS IT IS THE ROUND DRIVER. `round.mjs` finds
 * `Probe, then self-test` BY NAME in the accessibility tree and clicks it; a
 * click in that window does nothing and the round dies as `no-run-button` or,
 * worse, as a run that never started. It has seconds of Playwright round-trips
 * to get there and the chunk is same-origin, so the race is not one you would
 * ever see — and a lost round costs half an hour to notice.
 *
 * So the section is hidden until the panel is wired, which makes "findable"
 * and "works" the same fact. This reuses exactly the mechanism `round.mjs`'s
 * own comment describes — "`hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find`" — rather than adding
 * a second signal for the driver to learn.
 *
 * NOT IN THE GATE BLOCK ABOVE, deliberately: that block is the opt-OUT, matched
 * by `test/manifest.test.ts` as a unit, and this is the opposite case.
 */
if (harnessWanted) {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
}

/** The panel is wired (or, on a non-host pane, never will be). Show it. */
function revealTestingSection(): void {
  if (!harnessWanted) return;
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = false;
}

const requestedKind = deepLink.get("kind");
if (requestedKind && CHART_KINDS.some((k) => k.kind === requestedKind)) {
  applyConfig(sampleConfig(requestedKind as ChartKind), null, true, "baseline");
}
// A shared chart link (#c=<base64 config>) reopens the exact chart. Applied
// after ?kind so an explicit link wins; malformed links are ignored silently.
if (location.hash.startsWith(CONFIG_HASH)) {
  try {
    const cfg = JSON.parse(decodeURIComponent(atob(location.hash.slice(CONFIG_HASH.length)))) as ChartConfig;
    if (cfg && typeof cfg === "object" && cfg.kind) {
      // The same shape check as the JSON box and the templates: a link that is no chart says so, in words, and touches
      // nothing. Said again once boot has drawn its first preview, which clears a note that is only about an input.
      if (refusedShape(cfg, cfg, true)) setTimeout(() => refusedShape(cfg, cfg, true), 0);
      else if (!applyConfig({ ...DEFAULT_SIZE, ...cfg }, null, false, "baseline"))
        note("Chart loaded from a shared link.", "ok");
    }
  } catch {
    /* malformed share link — fall through to the default chart */
  }
}
const requestedTab = deepLink.get("tab");
if (requestedTab) {
  // Match on the dataset value rather than interpolating the parameter into a
  // selector: ?tab=chart"] made querySelector THROW at module top level, which
  // aborted the rest of boot — no build stamp, no size inputs, and no
  // wireInsert(), leaving the Insert button enabled with no click handler.
  // An unknown tab is now ignored silently, like a malformed share link.
  [...document.querySelectorAll<HTMLButtonElement>(".tabs .tab")]
    .find((el) => el.dataset.tab === requestedTab)
    ?.click();
}
const requestedEl = deepLink.get("el");
if (requestedEl) {
  const card = document.getElementById(`${requestedEl}-insert`)?.closest(".el-card");
  if (card) {
    card.scrollIntoView({ block: "center" });
    card.classList.add("el-flash");
    setTimeout(() => card.classList.remove("el-flash"), 1600);
  }
}

wireBuildStamp();
wireSizeInputs();

/**
 * Resolves once the Testing panel has been wired — or once it is settled that it
 * will not be.
 *
 * ── WHY AN EXPORTED PROMISE AND NOT A TEST TWEAK ────────────────────────────
 * The panel's chunk is loaded with `import()`, which resolves in a later
 * microtask than `app.ts`'s own evaluation. So between the module finishing and
 * this promise settling there is a window in which `#demo-insert` exists in the
 * DOM and has no listener — and a click in that window does nothing, silently.
 *
 * `test/pane-state.test.ts` clicks one microtask after boot:
 *
 *     demo.click();
 *     await Promise.resolve();
 *     expect(demo.disabled).toBe(true);
 *
 * which a dynamic import cannot span. There are 66 `demo-*` / `experiment-*`
 * lookups across the two pane test files, and patching them one at a time is
 * this repo's most-repeated defect — the fix that reached all but one call site.
 * One signal every caller waits on is the fix that cannot be half-applied.
 *
 * ── IT RESOLVES ON FAILURE TOO, DELIBERATELY ────────────────────────────────
 * "The harness wiring has been ATTEMPTED" is the useful contract. A rejection
 * would have to be handled by every awaiting caller, and a stale-build failure
 * is already reported where a person can see it — the note. A test that wants to
 * know the panel is really there should assert on the panel.
 *
 * ── AND IT IS ALSO THE DRIVER'S SIGNAL ──────────────────────────────────────
 * `round.mjs` waits for the Testing section in the accessibility tree, which is
 * the same fact from the outside. This is the inside view of it, for anything in
 * the page that needs to know.
 *
 * Starts resolved so that a pane which never reaches `wireInsert` — no Office,
 * and the non-host branch — is not something to wait on forever.
 */
export let harnessReady: Promise<void> = Promise.resolve();

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    harnessReady = wireInsert();
    // ASK AGAIN NOW THAT THERE IS AN ANSWER. See `syncHostOnlyButtons`: the
    // module-scope call above ran before `Office.context` existed and disabled
    // both deck-style buttons for the whole session.
    syncHostOnlyButtons();
    // The deck's own style, if it carries one. Fired and forgotten: the pane is
    // usable before it answers, and a host that cannot store one (or a deck
    // that has none) simply leaves the browser's style in force. It re-renders
    // only when there is something to show, so an ordinary load does not flash.
    // WARM FIRST, THEN READ. The first custom-XML call after a pane loads fails
    // on this host and the second works — seven rounds, and the diagnostic probe
    // (always the second call) has answered on every one of them. `#602` tried
    // retrying inside the read and `#603` reverted it: the read's own retry
    // spent the good second call and left the probe third, so the probe stopped
    // answering too. Spending it HERE costs one thrown-away count and leaves the
    // real read as the second call.
    //
    // Still fired and forgotten — the pane is usable before any of this answers.
    void warmCustomXmlSurface()
      .then(() => readDeckStyle())
      .then((style) => {
        if (!style) return;
        styleSources.deck = style;
        // DRAWN, NOT RENDERED. renderPreview arms Auto-update, and this read
        // can land long after a chart was opened: a chart nobody had edited was
        // rewritten with the deck's style, depending only on whether the read
        // or the person's click came first. The pane is learning here, not
        // editing, as when a chart is opened (applyConfig draws with
        // drawPreview for the same reason).
        drawPreview();
      });
    try {
      localizePane(Office.context.displayLanguage);
    } catch {
      /* no display language available */
    }
  });
} else {
  harnessReady = wireInsert();
  localizePane(new URLSearchParams(location.search).get("lang") ?? undefined);
}
