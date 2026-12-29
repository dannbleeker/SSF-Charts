/**
 * The Insert's NEW-chart path: plan the chart for the slide, ask the user the slow-insert questions, draw it, and say what
 * happened. `runInsert` (app.ts) decides update-versus-insert and hands the new-chart case here; nothing in this module
 * imports `app.ts`.
 *
 * The plan is ONE object (`NewChartRun.plan`) that the questions replace as a whole when the answer changes the slide the
 * chart goes on, so no step holds a stale copy of the config, the place, the scene or the picture.
 */
import { insertOutcomeSentence, worthOwnSlide } from "../core/insert-cost";
import type { Rect } from "../core/placement";
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import {
  addSlideForChartOutcome,
  asStopped,
  canInsertPicture,
  canInsertSlidesFromBase64,
  chartOnItsOwnSlideAsFile,
  insertSceneIntoSlide,
  takeChartWentToTheSelectedSlide,
  takePictureRefused,
  takeUnnamedInsertLeft,
  takeUnnamedUntaggedInsert,
  untilStopped,
  wantsAutoPicture,
} from "../render/powerpoint";
import type { UnnamedInsertVerdict } from "../render/powerpoint";
import type { EditTarget, UpdateLeft } from "../render/render-types";
import { phaseNote } from "./action-guard";
import { chartPicture, isWebHost } from "./chart-picture";
import { releaseTarget } from "./edit-target";
import {
  accountForAddedSlide,
  insertLeftSentences,
  insertLost,
  looseAsCounted,
  looseSaid,
  mayHaveAddedSentence,
  wentToTheSelectedSlideSentence,
  type LooseCount,
} from "./failed-draw";
import { t, tn } from "./i18n";
import { noMarksSentence } from "./no-marks";
import { planInsert, planOnOwnSlide, replanIfMoved, slideShowing } from "./insert-plan";
import { currentConfig } from "./pane-state";
import type { Placed } from "./slide-placement";
import { dismissOffer, offerNativeInsteadOfPicture, offerOwnSlide } from "./slow-insert-offers";
import { note, whileUserDecides } from "./status";

/**
 * Put a question to the user (the slow-insert offer) and wait for the answer, UNLESS they press Stop first. Stop is a
 * flag the render loops read between batches, and an insert waiting on the offer is between none, so Stop takes the
 * offer down and the insert ends as stopped (`isStopped`: the guard says "Stopped", not "Failed") with nothing drawn.
 */
async function askUser<T>(offer: Promise<T>): Promise<T> {
  const stopped = Symbol("stopped");
  const answer = await whileUserDecides(untilStopped<T | typeof stopped>(offer, stopped));
  if (answer !== stopped) return answer;
  dismissOffer();
  throw asStopped(undefined);
}

/** The clause an Insert adds to its finishing note when the pane's chart was edited while it waited on a question. */
const CHART_AS_PRESSED = "The chart has the data from when you pressed Insert, not the edits made since.";

/** Everything the draw needs of the chart, kept in one place: replaced together when the user's answer changes the slide. */
interface NewChartPlan {
  cfg: ChartConfig;
  at: Placed;
  /** What the slide already holds; `null` when the host would not say. */
  occupied: Rect[] | null;
  scene: Scene;
  sceneShapes: number;
  pic: Awaited<ReturnType<typeof chartPicture>>;
}

/** One new-chart Insert in flight: the plan and what the questions have said so far. */
interface NewChartRun {
  /** The pane's config as it was when Insert was pressed. */
  base: ChartConfig;
  /** The chart the pane held when Insert was pressed, which an Insert as new lets go of once it has drawn. */
  began: EditTarget | null;
  plan: NewChartPlan;
  /** What the chart will cost to draw, priced once from the first plan: see `askAboutOwnSlide`. */
  pricedShapes: number;
  ownSlideId: string | undefined;
  /** What a run that then stops or fails says of slides PowerPoint may have added that no id came back for. */
  leftInDeck?: string;
  /**
   * What went wrong on the way, collected rather than posted: `note()` is one slot and the insert's first act is a busy
   * note, so a setback posted early would be overwritten. An array because two can stack (the forced-picture and the
   * own-slide offers can both fail). Translated at PUSH time, since one carries an interpolated count; see
   * `insertOutcomeSentence`.
   */
  setbacks: string[];
  /** A question was answered and the plan made again for the slide now showing: the second question is not put. */
  answered: boolean;
  /** Whether the pane put a question to the user at all: the chart can only have been edited under an open question's feet then. */
  questioned: boolean;
}

/**
 * A QUESTION IS ANSWERED WHERE THE USER IS, NOT WHERE THEY PRESSED: they can change slide while the box is open. Once
 * the answer is in, the plan, scene and picture are made again for the slide now showing (`replanIfMoved`), and the
 * second question is not put again. The slide is read BEFORE the box opens (callers pass `await slideShowing()` ahead
 * of the offer, which opens it when built). `pricedShapes` is not refreshed: it only gates the second question, which
 * `answered` has already closed.
 */
async function asked<T>(run: NewChartRun, shown: string | null, offer: Promise<T>): Promise<T> {
  run.questioned = true;
  const answer = await askUser(offer);
  const moved = await replanIfMoved(shown, run.base);
  if (moved) {
    const { plan } = run;
    ({ cfg: plan.cfg, at: plan.at, occupied: plan.occupied, scene: plan.scene, sceneShapes: plan.sceneShapes } = moved);
    plan.pic = moved.pic;
    run.answered = true;
  }
  return answer;
}

/**
 * THE BUDGET FORCED A PICTURE, so ask instead of just doing it. Only for charts the renderer refused to draw here: a
 * user who ticked "Insert as picture" asked for one (hence `cfg.render !== "image"`).
 *
 * True when the chart went on a slide of its own as editable shapes and the Insert is over.
 */
async function askAboutForcedPicture(run: NewChartRun): Promise<boolean> {
  const { base, began, plan, setbacks } = run;
  if (
    plan.pic.png &&
    plan.cfg.render !== "image" &&
    canInsertSlidesFromBase64() &&
    wantsAutoPicture(plan.sceneShapes, { web: isWebHost(), canPicture: canInsertPicture(), alreadyPicture: false }) &&
    (await asked(run, await slideShowing(), offerNativeInsteadOfPicture(plan.sceneShapes))) === "own-slide"
  ) {
    note("Building a slide for it…", "busy");
    // Sized for the empty slide it goes on, not for the crowded one it was asked about (`planOnOwnSlide`).
    const own = await planOnOwnSlide(base, plan.cfg);
    const landed = await chartOnItsOwnSlideAsFile(own.scene, own.cfg);
    if (landed === 1) {
      releaseTarget(began);
      note(
        [
          t("Added on a slide of its own, as editable shapes. Select it and press Edit it to change it."),
          staleClause(run),
        ]
          .filter(Boolean)
          .join(" "),
        "ok",
      );
      return true;
    }
    // Not counted is not refused: a picture here could be a second copy of the chart.
    if (Number.isNaN(landed)) {
      releaseTarget(began);
      note(
        t(
          "PowerPoint would not say whether the slide was added. Look at the end of the deck before you insert the chart again.",
        ),
        "err",
      );
      return true;
    }
    // ANY other outcome falls through to the picture, the floor: a count other than 1 means the host took something other
    // than what was handed over.
    if (landed > 1)
      run.leftInDeck = t(
        "PowerPoint added {n} slides for the chart instead of one — delete the ones you do not need.",
        {
          n: landed,
        },
      );
    setbacks.push(
      t("Could not add the slide{took} — inserting here as a picture.", {
        took: landed > 1 ? ` (the host took ${landed})` : "",
      }),
    );
  }
  return false;
}

/**
 * THE SLOW-INSERT OFFER: adding to a loaded slide costs several times what the same chart costs on an empty one.
 *
 * Offered on `worthOwnSlide`, not `isSlowInsert`: a big chart is slow on a blank slide too, and a new slide there saves
 * nothing. Priced from `occupied`, the read this path already made to place the chart (no second host call).
 *
 * `occupied === null` (the host would not say) is UNKNOWN, not empty, and stays silent. That guard is intent, not
 * protection: `worthOwnSlide(n, 0)` is false for every n, so "empty" reaches the same silence; the two would
 * diverge if the rule stopped being a ratio against the empty-slide cost.
 */
async function askAboutOwnSlide(run: NewChartRun): Promise<void> {
  const { base, plan, setbacks } = run;
  if (plan.occupied && worthOwnSlide(run.pricedShapes, plan.occupied.length) && !run.answered) {
    const choice = await asked(
      run,
      await slideShowing(),
      offerOwnSlide(
        plan.occupied.length,
        // Offer the switch only when there is something to switch TO: a host that can rasterise, and a chart not already one.
        !plan.pic.png && canInsertPicture(),
      ),
    );
    if (choice === "picture") {
      // The CONFIG changes, not a sibling flag: the auto-picture guards downstream test `cfg.render === "image"` literally.
      plan.cfg.render = "image";
      plan.pic = await chartPicture(plan.cfg, plan.scene);
      // Names the choice only: `chartPicture` already returns a `warn` that carries the remedy.
      if (!plan.pic.png) setbacks.push(t("Could not render the picture you chose."));
    }
    if (choice === "own-slide") {
      note("Adding a slide…", "busy");
      // No slide id when the host dropped the add even after `addSlides` retried: the chart then goes where the user
      // asked, slowly. Losing the offer is a nuisance; losing the chart is not acceptable.
      const added = await addSlideForChartOutcome();
      run.ownSlideId = added.slideId ?? undefined;
      if (added.mayHaveAdded) run.leftInDeck = mayHaveAddedSentence();
      // A slide that may be in the deck, unnamed, is said apart: "could not add" would be false over a deck that has a new blank slide.
      if (!run.ownSlideId)
        setbacks.push(
          t(
            added.mayHaveAdded
              ? "Could not tell whether a slide was added — inserting here instead, and an empty slide may have been left in the deck."
              : "Could not add a slide — inserting here instead.",
          ),
        );
      else {
        // The chart is drawn on a blank slide: place, size and note are that slide's (`planOnOwnSlide`).
        const own = await planOnOwnSlide(base, plan.cfg);
        ({ cfg: plan.cfg, at: plan.at, scene: plan.scene, sceneShapes: plan.sceneShapes } = own);
        if (own.pic) plan.pic = own.pic;
      }
    }
  }
}

/** What the draw left for the finishing note: what `insertSceneIntoSlide` returned, and the rasterizer's warning. */
interface Drawn {
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>;
  warn: string | undefined;
  /** What can still be done with a rescue's picture, said of a chart that kept its settings. */
  editNote: string | undefined;
  /** The draw was handed a picture and drew shapes: the rasterizer's warning, which says the picture went in, is dropped. */
  pictureRefused: boolean;
}

/** The draw itself, and letting go of the chart this Insert copied. */
async function drawNewChart(run: NewChartRun): Promise<Drawn> {
  const { began, plan, ownSlideId, setbacks } = run;
  // Placement is recomputed for an empty slide: `at` was cascaded around the shapes of the crowded one.
  const place = ownSlideId ? { left: 60, top: 90 } : { left: plan.at.left, top: plan.at.top };
  // Rendered before the offer, not again here (a second rasterise of the same scene produces the same bytes).
  const { png, warn, editNote } = plan.pic;
  const inserted = await insertSceneIntoSlide(
    plan.scene,
    {
      tagData: JSON.stringify(plan.cfg),
      ...place,
      pictureBase64: png,
      ...(ownSlideId ? { slideId: ownSlideId } : {}),
    },
    phaseNote,
  );
  // On the selected slide after all: the added one never showed up in the deck, or was deleted meanwhile.
  if (ownSlideId && takeChartWentToTheSelectedSlide()) setbacks.push(wentToTheSelectedSlideSentence());
  // Insert as new lets go of the chart it copied so the next push cannot overwrite it, but only while the pane still
  // shows that chart (one opened meanwhile must keep its target). A plain Insert began with none, so clears nothing.
  releaseTarget(began);
  const pictureRefused = takePictureRefused();
  return pictureRefused
    ? { inserted, warn: undefined, editNote: undefined, pictureRefused }
    : { inserted, warn, editNote, pictureRefused };
}

/** The clause that says the pane's chart has changed since Insert was pressed and the chart is as pressed; empty when it has not, or no question was asked. */
function staleClause(run: NewChartRun): string {
  return run.questioned && JSON.stringify(currentConfig()) !== JSON.stringify(run.base) ? t(CHART_AS_PRESSED) : "";
}

/** The finishing note: the setbacks first, then what the draw left, then a clause when the pane has moved on. */
function sayHowItWent(run: NewChartRun, { inserted, warn, editNote, pictureRefused }: Drawn): void {
  const { plan, setbacks } = run;
  // Chosen here and posted once, so a setback can lead it; `undefined` is an ordinary insert. After the insert, never
  // before: `phaseNote` would overwrite it. A chart with no config tag is on the slide but not an SSF chart.
  const unnamed = inserted ? "tagged" : takeUnnamedUntaggedInsert();
  const rescue = editNote && !insertLost(inserted, unnamed) ? `${warn} ${editNote}` : warn;
  const outcome = insertOutcome(
    inserted,
    rescue,
    plan.at,
    unnamed,
    inserted ? {} : takeUnnamedInsertLeft(),
    pictureRefused,
  );
  // Setback first, and RED whenever there is one: the user's choice did not happen. The outcome is translated here
  // and the setbacks at push time, so `insertOutcomeSentence` only joins and `note`'s `t()` returns the join unchanged.
  // A setback with no outcome must still post, or nothing settles and `guard` paints "Done." in green over a failure.
  const said = insertOutcomeSentence(setbacks, outcome ? t(outcome.text) : "");
  // The chart has the data from when Insert was pressed: `base` was read before the first await, so edits made while a
  // question was open are not in it. The note says so, in one clause, only when the pane differs from `base` by then.
  const stale = staleClause(run);
  const last = stale ? [said || t("Done."), stale].join(" ") : said;
  if (last) note(last, setbacks.length || outcome?.status === "err" ? "err" : "ok");
}

/**
 * Insert `base` as a NEW chart. `began` is the chart the pane held when Insert was pressed (read before any await by
 * `runInsert`): an Insert as new lets go of it, and only while the pane still shows it.
 *
 * New chart: the selected placeholder's bounds when one is selected, else a free place on the slide; see `planInsert`.
 */
export async function insertNewChart(base: ChartConfig, began: EditTarget | null): Promise<void> {
  const planned = await planInsert(base);
  // The picture is decided BEFORE the offer, which prices the insert: a picture is one `setImage` and one sync, not the
  // shapes. It costs about 700 ms before the question appears.
  // The no-marks check comes before the picture, the offer or the draw and applies to a
  // picture too: a picture of a title and axes is as blank as the shapes would be.
  const nothing = noMarksSentence("drawn", planned.scene, planned.cfg);
  if (nothing) {
    note(nothing, "err");
    return;
  }
  const pic = await chartPicture(planned.cfg, planned.scene);
  const run: NewChartRun = {
    base,
    began,
    plan: { ...planned, pic },
    // What will actually be inserted, not what the scene holds: the renderer takes the picture path on the payload, so
    // `png` being present is the test, not `cfg.render`.
    pricedShapes: pic.png ? 1 : planned.sceneShapes,
    ownSlideId: undefined,
    setbacks: [],
    answered: false,
    questioned: false,
  };
  takeChartWentToTheSelectedSlide();
  let drawn: Drawn;
  try {
    if (await askAboutForcedPicture(run)) return;
    await askAboutOwnSlide(run);
    drawn = await drawNewChart(run);
  } catch (err) {
    // Every way out after a slide was, or may have been, added says what became of it.
    await accountForAddedSlide(err, run.ownSlideId, run.leftInDeck);
    throw err;
  }
  sayHowItWent(run, drawn);
}

/**
 * `ownInsertOutcome` and then whatever else the Insert left on the slide: the whole `UpdateLeft` record (`insertRestOf`),
 * from the target or, when the Insert got no id and so no target, from what the renderer noted (`takeUnnamedInsertLeft`).
 */
function insertOutcome(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  warn: string | undefined,
  at: Placed,
  unnamed: UnnamedInsertVerdict,
  unnamedLeft: Partial<UpdateLeft>,
  pictureRefused: boolean,
): { text: string; status: "ok" | "err" } | undefined {
  const own = ownInsertOutcome(inserted, warn, at, unnamed, inserted ?? unnamedLeft);
  const more = insertLeftSentences(inserted ?? unnamedLeft, pictureRefused);
  if (!more.length) return own;
  return { text: [own ? t(own.text) : "", ...more].filter(Boolean).join(" "), status: "err" };
}

/**
 * The first fact an Insert has to tell about a chart that is on the slide: its settings were not saved or not confirmed, or the
 * list of its shapes was not. `undefined` when none of those happened. `saysLoose` is set when the sentence already tells how many
 * shapes sit loose, so the caller does not say it twice.
 *
 * Shapes no group holds AND settings refused are N loose shapes, not a chart: "insert it again" would give a second set,
 * so it says to delete them first or group them by hand.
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
    // No id was read back, and no config either: on the slide and not an SSF chart. A tagged, merely unnamed chart has nothing to report.
    return {
      text: t(
        "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open " +
          "this one. Insert it again if you need to keep editing it.",
      ),
      saysLoose: false,
    };
  }
  // The slide would not say whether the config landed (with or without an id): not "Done.", and not a claim it is lost.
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
 * What the pane says about the chart an Insert just drew, apart from any setback: a chart the host would not tag, one
 * whose list of shapes it would not save, shapes no group holds, a rasterizer warning, then where the chart went.
 * `undefined` is an ordinary insert.
 *
 * Every fact the user acts on is said, in the order they matter, in one note, not just the first that matches: an
 * unsaved and loose chart whose note only said "insert it again" would give a second copy beside the first's shapes.
 * That a chart covers what was there is such a fact; where else it went is only said when there is nothing else.
 */
function ownInsertOutcome(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  warn: string | undefined,
  at: Placed,
  unnamed: UnnamedInsertVerdict,
  left: Partial<UpdateLeft>,
): { text: string; status: "ok" | "err" } | undefined {
  const lost = insertLost(inserted, unnamed);
  const counted = { ...left, ...(lost ? { lost } : {}) };
  const head = insertHeadline(inserted, lost, looseAsCounted(counted), !!left.looseUngrouped);
  const facts = [head?.text, ...(head?.saysLoose ? [] : looseSaid(counted)), warn].filter(Boolean);
  const over =
    at.moved !== "cascade"
      ? undefined
      : at.shrunk
        ? "Scaled to stay on the slide, and placed over what is there — drag or resize it as you like."
        : "No free room on the slide, so the chart was placed over what is there. Drag it where you want it.";
  if (facts.length) return { text: [...facts, ...(over ? [t(over)] : [])].join(" "), status: "err" };
  // Say where it went: a chart BESIDE the last one rather than under it is the placement a user has no reason to expect.
  if (at.moved === "beside")
    return {
      text: at.shrunk
        ? "Placed beside what is on the slide and scaled to fit — drag or resize it as you like."
        : "Placed beside what is on the slide — drag or resize it as you like.",
      status: "ok",
    };
  if (over) return { text: over, status: "ok" };
  if (at.shrunk)
    return { text: "Scaled to fit the space left on the slide — drag or resize it as you like.", status: "ok" };
  return undefined;
}
