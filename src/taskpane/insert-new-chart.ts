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
  takeBackAddedSlide,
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
  insertLeftSentences,
  looseAsCounted,
  looseSaid,
  ownSlideSentence,
  sayOwnSlide,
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
  /**
   * WHAT WENT WRONG ON THE WAY, collected rather than posted.
   *
   * `note()` is one slot and the last write wins, so a setback posted here was
   * destroyed by `phaseNote` moments later — the insert's first act is a busy
   * note into the same element, which is why "After the insert, never before"
   * is already written down in `sayHowItWent`. The user's chosen route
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
  setbacks: string[];
  /** A question was answered and the plan made again for the slide now showing: the second question is not put. */
  answered: boolean;
  /** Whether the pane put a question to the user at all: the chart can only have been edited under an open question's feet then. */
  questioned: boolean;
}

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
 * it is built), and only on this slow path. `pricedShapes` is not refreshed: it only gates the second question,
 * which `answered` has already closed by then.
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
 * THE BUDGET FORCED A PICTURE — so ask, instead of just doing it.
 *
 * Guarded on `pic.png` and on the budget predicate together: this is only the
 * charts the renderer refused to draw here, not every picture. A user who
 * ticked "Insert as picture" asked for one and is not questioned about it,
 * which is why `cfg.render !== "image"` is part of the test.
 *
 * See `offerNativeInsteadOfPicture` for the measurements and for why the
 * choice is put to the user rather than taken for them.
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
          t("Added on a slide of its own, as editable shapes. Select it and this pane reloads its data."),
          staleClause(run),
        ]
          .filter(Boolean)
          .join(" "),
        "ok",
      );
      return true;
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
  return false;
}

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
async function askAboutOwnSlide(run: NewChartRun): Promise<void> {
  const { base, plan, setbacks } = run;
  if (plan.occupied && worthOwnSlide(run.pricedShapes, plan.occupied.length) && !run.answered) {
    const choice = await asked(
      run,
      await slideShowing(),
      offerOwnSlide(
        plan.occupied.length,
        // Offer the switch only when there is something to switch TO: a host that
        // can rasterise, and a chart not already going in as one.
        !plan.pic.png && canInsertPicture(),
      ),
    );
    if (choice === "picture") {
      // The user chose it here rather than in the pane, so the CONFIG changes —
      // both auto-picture guards downstream test `cfg.render === "image"`
      // literally, and a sibling flag would slip past them.
      plan.cfg.render = "image";
      plan.pic = await chartPicture(plan.cfg, plan.scene);
      // NAMES THE CHOICE ONLY. `chartPicture` always returns a `warn` on this
      // path ("Couldn't rasterise the chart — inserted native shapes instead."),
      // and the old wording here repeated it almost verbatim — composing the two
      // would have said the same thing twice. This says which choice failed and
      // lets the outcome carry the remedy.
      if (!plan.pic.png) setbacks.push(t("Could not render the picture you chose."));
    }
    if (choice === "own-slide") {
      note("Adding a slide…", "busy");
      // `null` when the host dropped the add even after `addSlides` retried. The
      // chart then goes where the user originally asked — slowly, but it goes.
      // Losing the offer is a nuisance; losing the chart is not acceptable.
      const added = await addSlideForChartOutcome();
      run.ownSlideId = added.slideId ?? undefined;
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
  /** The draw was handed a picture and drew shapes: the rasterizer's warning, which says the picture went in, is dropped. */
  pictureRefused: boolean;
}

/** The draw itself, and letting go of the chart this Insert copied. */
async function drawNewChart(run: NewChartRun): Promise<Drawn> {
  const { began, plan, ownSlideId, setbacks } = run;
  // PLACEMENT IS RECOMPUTED FOR AN EMPTY SLIDE. `at` was cascaded around the
  // shapes on the CROWDED slide, so carrying it over would drop the chart into
  // a corner of a blank one for no reason — offset from obstacles that are not
  // there.
  const place = ownSlideId ? { left: 60, top: 90 } : { left: plan.at.left, top: plan.at.top };
  // Rendered ABOVE, before the offer, so the time it quoted could be true. Not
  // re-rendered here: a second rasterise of the same scene is 700ms spent to
  // produce the same bytes.
  const { png, warn } = plan.pic;
  const inserted = await insertAndAccountForOwnSlide(
    plan.scene,
    {
      tagData: JSON.stringify(plan.cfg),
      ...place,
      pictureBase64: png,
      ...(ownSlideId ? { slideId: ownSlideId } : {}),
    },
    ownSlideId,
    setbacks,
  );
  // Insert as new lets go of the chart it copied, so the next push cannot
  // overwrite it — but only while the pane still shows that chart. A new chart
  // takes seconds to draw; clearing whatever the pane holds when it ends turned
  // a chart opened meanwhile into "Insert into slide", and its next push put a
  // duplicate on the slide. A plain Insert began with no target, so it clears
  // nothing.
  releaseTarget(began);
  const pictureRefused = takePictureRefused();
  return { inserted, warn: pictureRefused ? undefined : warn, pictureRefused };
}

/** The clause that says the pane's chart has changed since Insert was pressed and the chart is as pressed; empty when it has not, or no question was asked. */
function staleClause(run: NewChartRun): string {
  return run.questioned && JSON.stringify(currentConfig()) !== JSON.stringify(run.base) ? t(CHART_AS_PRESSED) : "";
}

/** The finishing note: the setbacks first, then what the draw left, then a clause when the pane has moved on. */
function sayHowItWent(run: NewChartRun, { inserted, warn, pictureRefused }: Drawn): void {
  const { plan, setbacks } = run;
  /**
   * CHOSEN BELOW, POSTED ONCE, so a setback can lead it. `undefined` is an ordinary insert with
   * nothing to report. See `insertOutcome`. After the insert, never before: phaseNote would have overwritten it.
   *
   * A chart with no config tag is on the slide and is not an SSF chart: click
   * it and the pane says so, reopen the deck and the settings are gone for
   * good. The renderer has always known — `groupAndTagAll` returns `tagged` —
   * and this path threw the whole return away, so `guard()` printed "Done." in
   * green over it. The demo path has a repair pass for exactly this; the
   * everyday insert has none, which makes saying so the only thing left.
   */
  const outcome = insertOutcome(
    inserted,
    warn,
    plan.at,
    inserted ? "tagged" : takeUnnamedUntaggedInsert(),
    inserted ? {} : takeUnnamedInsertLeft(),
    pictureRefused,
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
  // Before the picture is made (700 ms), the offer or the draw, as Update and Explode do, and whether the chart is to be
  // shapes or a picture: a picture of a title and axes is as blank as the shapes would be.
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
    // WHAT WILL ACTUALLY BE INSERTED, not what the scene contains. A picture is
    // one shape and one sync — `wantsPicture` in the renderer takes that path on
    // the PAYLOAD, so `png` being present is the honest test, not `cfg.render`.
    pricedShapes: pic.png ? 1 : planned.sceneShapes,
    ownSlideId: undefined,
    setbacks: [],
    answered: false,
    questioned: false,
  };
  if (await askAboutForcedPicture(run)) return;
  await askAboutOwnSlide(run);
  sayHowItWent(run, await drawNewChart(run));
}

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
    if (ownSlideId) sayOwnSlide(err, ownSlideSentence(await takeBackAddedSlide(ownSlideId)));
    throw err;
  }
  if (ownSlideId && takeChartWentToTheSelectedSlide()) setbacks.push(wentToTheSelectedSlideSentence());
  return inserted;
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
 * Each is a fact the user acts on, so each is said, in the order they matter, in one note. That a chart
 * covers what was there is such a fact; where else it went is only said when there is nothing else.
 */
function ownInsertOutcome(
  inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>,
  warn: string | undefined,
  at: Placed,
  unnamed: UnnamedInsertVerdict,
  left: Partial<UpdateLeft>,
): { text: string; status: "ok" | "err" } | undefined {
  const lost =
    inserted?.lost ?? (unnamed === "untagged" ? "no-config" : unnamed === "unknown" ? "unknown-shape" : undefined);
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
  // Say where it went as well as whether it was scaled. A chart that appears
  // BESIDE the last one rather than under it is the one placement outcome a
  // user has no reason to expect, and silence about it reads as the add-in
  // having put the chart somewhere at random.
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
