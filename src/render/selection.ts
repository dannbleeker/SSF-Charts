/**
 * Driving the selection: show a slide, select or clear a shape, wait for a chart to be selected.
 */
import { isLive, loadedItems, loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";
import { boundedRun, isTimeout, withTimeout } from "./host-deadline";
import type { EditTarget } from "./render-types";
import { canSelectShapes, canWatchSelection, supports } from "./host-support";
import { deckIdForSelectedSlide, loadChartFromSelection } from "./selection-read";
import { ChartInUserGroup, SeveralChartsSelected } from "./several-charts";
import { step } from "./host-run";
import { syncViewMove, unwinding, waitCredit, withoutViewSettle } from "./view-settle";
import { READBACK_TIMEOUT_MS, SELECTION_TIMEOUT_MS } from "./host-timing";
import { addScratchSlide, deleteSlideById, slideIds } from "./deck-slides";
import { noteStrayScratchSlide } from "./scratch-leftover";

/**
 * Put the view ON a slide, and say whether it worked. The inverse of `withSlideDeselected`: what the user is looking at changes how
 * the host behaves (the live-canvas repaint is the worst case), so the self-test puts a chart genuinely on screen before redrawing
 * it; a test that redraws off-screen tests the easy case. Best-effort: `setSelectedSlides` is PowerPointApi 1.5.
 */
export async function showSlide(slideId: string, budgetMs?: number): Promise<boolean> {
  try {
    return await boundedRun(
      "moving the view to a slide",
      async (context) => {
        const presentation = context.presentation as unknown as {
          setSelectedSlides(ids: string[]): void;
        };
        presentation.setSelectedSlides([slideId]);
        await syncViewMove(context);
        return true;
      },
      budgetMs,
      // Every caller goes on without the move (it answers false), so a late answer is no failure of theirs: see `withTimeout`'s `quiet`.
      true,
    );
  } catch {
    return false;
  }
}

/** What a wait for a human click ended in. All three are different findings. */
export interface SelectionWait {
  /** The chart they clicked, when one came back. */
  chart: { configJson: string; target: EditTarget } | null;
  /** Whether the selection changed at all — i.e. whether anyone did anything. */
  sawClick: boolean;
  /** Whether a read was attempted and the host refused or never answered. */
  readFailed: boolean;
  /** Whether their LAST click selected more than one chart: the host answered, and the answer is theirs to fix. A later read that failed leaves it false. */
  several: boolean;
}

/**
 * Wait for the user to click an SSF chart, and hand back what they clicked. The one path a real user travels that nothing can
 * script: `setSelectedShapes` is taken on PowerPoint on the web and the selection subsystem then stops answering, so the battery can
 * only reach the pane's most-used read by asking a person to click. Nothing here calls `setSelectedShapes`; it listens, as the pane
 * does.
 *
 * Reports whether anyone clicked AT ALL, separately from whether a chart came back: "nobody clicked" and "you clicked and the host
 * would not tell us what" are different findings, and only the first is the person's doing.
 *
 * The two budgets are separate: `budgetMs` is how long to wait for a HUMAN, `readBudgetMs` how long the host may take to answer once
 * one has acted. Using the first for both cut off a read begun at 29 s of a 30 s budget and reported "nobody clicked" about a person
 * who had just clicked.
 */
export async function awaitSelectedChart(
  budgetMs: number,
  readBudgetMs: number,
  onWaiting?: (secondsLeft: number) => void,
): Promise<SelectionWait> {
  if (!canWatchSelection()) return { chart: null, sawClick: false, readFailed: false, several: false };
  return new Promise((resolve) => {
    let done = false;
    let sawClick = false;
    let readFailed = false;
    let several = false;
    /** The read a click started, so the deadline can wait for it to land. */
    let reading: Promise<unknown> | null = null;
    const handler = async () => {
      if (done) return;
      sawClick = true;
      several = false;
      const read = (async () => {
        try {
          const found = await loadChartFromSelection(readBudgetMs);
          if (!found || done) return;
          finish(found);
        } catch (err) {
          // More than one chart selected is an ANSWER, and the person's to fix: not "the host did not answer".
          if (err instanceof SeveralChartsSelected) {
            several = true;
            return;
          }
          // A chart inside a group of the person's own is an answer too, and no chart to hand on.
          if (err instanceof ChartInUserGroup) return;
          // The host was asked and did not answer: recorded, because "you clicked something that is not a chart" and "the host would
          // not tell us what you clicked" are different findings.
          readFailed = true;
        }
      })();
      reading = read;
      await read;
      if (reading === read) reading = null;
    };
    const finish = (value: { configJson: string; target: EditTarget } | null) => {
      if (done) return;
      done = true;
      clearInterval(tick);
      clearTimeout(deadline);
      try {
        Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler });
      } catch {
        /* nothing to remove, or a host that will not — the flag stops it anyway */
      }
      resolve({ chart: value, sawClick, readFailed, several: several && !value });
    };
    const startedAt = Date.now();
    // A countdown, because a battery that silently waits looks hung and this one is waiting for a PERSON.
    const tick = setInterval(() => {
      const left = Math.ceil((budgetMs - (Date.now() - startedAt)) / 1000);
      if (left > 0) onWaiting?.(left);
    }, 1_000);
    // A click already being read is not a missed deadline: let it land first (it is bounded by `readBudgetMs`).
    const deadline = setTimeout(() => void (reading ?? Promise.resolve()).then(() => finish(null)), budgetMs);
    try {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
    } catch {
      finish(null);
    }
  });
}

/** One rung of `selectionLadder` — a single call, and what the host did with it. */
export interface LadderRung {
  /** The call, in the words a report should use. */
  step: string;
  /** `ok` answered, `refused` threw, `silent` never came back at all. */
  outcome: "ok" | "refused" | "silent";
  ms: number;
  /** What was read, or what the refusal said. */
  detail?: string;
}

/** A bare `getSelectedShapes` read — no tags, no targets, just "did it answer". */
async function readSelectionCount(budgetMs: number): Promise<number> {
  return boundedRun(
    "reading the selection",
    async (context) => {
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id");
      await context.sync();
      // -1 is not "none": the host answered the sync and then would not say what is selected, a third outcome that must not read as an
      // empty selection.
      return loadedItems(shapes)?.length ?? -1;
    },
    budgetMs,
  );
}

/** One raw `setSelectedShapes`, with nothing swallowed — the point is what it does. */
async function setShapeSelection(slideId: string, ids: string[], budgetMs: number): Promise<void> {
  return boundedRun(
    ids.length ? "selecting a shape" : "clearing the shape selection",
    async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      if (!isLive(slide)) throw new Error("the host would not resolve the slide");
      (slide as unknown as { setSelectedShapes(x: string[]): void }).setSelectedShapes(ids);
      await syncViewMove(context);
    },
    budgetMs,
  );
}

/**
 * Which selection call, exactly, stops PowerPoint on the web from answering. Two accounts name different culprits: a run where the
 * non-empty `setSelectedShapes([id])` was taken and every selection call after it went silent for a full 90-second budget, and
 * office-js#3698, which reports that the empty `setSelectedShapes([])` "causes the `PowerPoint.run` promise to never resolve".
 *
 * So: a ladder, one context after another, from the least invasive call to the most. **It stops at the first rung that goes
 * silent**: once the subsystem is wedged every later call is silent too, so running on would produce timeouts and name nothing. The
 * rungs interleave writes with reads deliberately: a write that is *taken* and a subsystem that still *answers* are different facts,
 * and the observed failure has the first without the second.
 */
export async function selectionLadder(slideId: string, shapeId: string, budgetMs: number): Promise<LadderRung[]> {
  // EXEMPT FROM THE VIEW-SETTLE WAIT, on purpose: the ladder asks what the host does with the call that comes straight after a
  // selection call, and with the wait in every rung would answer a different question. The moves it makes are still recorded, so the
  // first call after the ladder waits like any other (view-settle.ts).
  return withoutViewSettle(() => climbLadder(slideId, shapeId, budgetMs));
}

async function climbLadder(slideId: string, shapeId: string, budgetMs: number): Promise<LadderRung[]> {
  const rungs: LadderRung[] = [];
  const run = async (step: string, fn: () => Promise<string>): Promise<boolean> => {
    const at = Date.now();
    try {
      const detail = await fn();
      rungs.push({ step, outcome: "ok", ms: Date.now() - at, detail });
      return true;
    } catch (err) {
      const silent = isTimeout(err);
      rungs.push({
        step,
        outcome: silent ? "silent" : "refused",
        ms: Date.now() - at,
        detail: errorText(err),
      });
      // A refusal is survivable (the host said no and is still talking), so the ladder carries on. Silence is terminal: nothing after
      // it can be attributed.
      return !silent;
    }
  };
  const read = (when: string) =>
    run(`read the selection ${when}`, async () => `${await readSelectionCount(budgetMs)} shape(s)`);

  // Rung 0 is the control: if the host will not answer a selection read BEFORE anything has touched it, the wedge is not ours.
  if (!(await read("before anything touches it"))) return rungs;
  // The pane does this on its normal path already, so a silence here would be a far bigger finding.
  if (!(await run("setSelectedSlides (the pane's own call)", async () => `${await showSlide(slideId, budgetMs)}`)))
    return rungs;
  if (!(await read("after selecting the slide"))) return rungs;
  // The call this project measured wedging.
  if (
    !(await run(
      "setSelectedShapes([id])",
      async () => (await setShapeSelection(slideId, [shapeId], budgetMs), "taken"),
    ))
  )
    return rungs;
  if (!(await read("after selecting a shape"))) return rungs;
  // The call office-js#3698 says never resolves.
  if (!(await run("setSelectedShapes([])", async () => (await setShapeSelection(slideId, [], budgetMs), "taken"))))
    return rungs;
  await read("after clearing the selection");
  return rungs;
}

/**
 * Select one shape, so the pane's selection-driven paths can be reached without a human clicking. The setter is on **Slide**, not
 * `Presentation` (which has `getSelectedShapes` and `setSelectedSlides` only). The slide is selected first: on some hosts the shape
 * set is ignored unless its slide is current.
 */
export async function selectShape(slideId: string, shapeId: string, budgetMs?: number): Promise<boolean> {
  if (!canSelectShapes()) return false;
  await showSlide(slideId, budgetMs);
  try {
    return await boundedRun(
      "selecting a shape",
      async (context) => {
        const slide = context.presentation.slides.getItemOrNullObject(slideId);
        queueNullCheck(slide);
        await context.sync();
        if (!isLive(slide)) return false;
        (slide as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([shapeId]);
        // The inner bound has to honour the caller's budget too: the outer `boundedRun` cannot cut in while this one holds.
        await step("selecting a shape", () =>
          withTimeout(
            syncViewMove(context),
            budgetMs ?? READBACK_TIMEOUT_MS,
            "selecting a shape",
            undefined,
            false,
            () => waitCredit(context),
          ),
        );
        return true;
      },
      budgetMs,
    );
  } catch {
    return false;
  }
}

/**
 * Drop the shape selection by moving the SLIDE selection, and ONLY that. The empty-array `setSelectedShapes([])` is deliberately not
 * called: office-js#3698 reports it "does not clear the selection, causes the `PowerPoint.run` promise to never resolve", office-js#3083
 * that it cannot clear the selection on the web, and it is a documented candidate for the silence measured here. Re-selecting the
 * slide drops the shape selection on every host observed. It matters because on the web a picture cannot be inserted while another
 * shape is selected (office-js#3698), so a chart left selected breaks the NEXT operation.
 */
export async function clearShapeSelection(slideId: string, budgetMs?: number): Promise<void> {
  if (!canSelectShapes()) return;
  await showSlide(slideId, budgetMs);
}

/**
 * Drop the shape selection without being told which slide it is on: it asks the host which slide is showing and hands that to
 * `clearShapeSelection`. Two published web bugs fire on the everyday insert, which deliberately leaves the user's shape selected
 * (that is how it learns where to put the chart):
 *
 * - **office-js#2775**: adding a text box DELETES the shape that was selected. Every chart contains text boxes, so inserting beside
 *   a selected picture would destroy it.
 * - **office-js#3698**: a picture cannot be inserted while another shape is selected, and the insert path inserts a picture when a
 *   chart is too dense to draw as shapes.
 *
 * Neither is confirmed on the host the owner uses. This runs anyway, because it costs one selection call and the failure it prevents
 * is the user losing their own content. Best-effort: a host that will not say which slide is showing leaves the selection as it was.
 * The single Insert skips it when its selection read answered with an empty list (`readInsertSelection`), since the drop costs
 * 760-876 ms (measured).
 */
export async function dropShapeSelection(budgetMs?: number): Promise<boolean> {
  if (!canSelectShapes()) return false;
  try {
    const slideId = await boundedRun(
      "reading which slide is showing",
      async (context) => {
        const slide = context.presentation.getSelectedSlides().getItemAt(0);
        slide.load("id");
        const all = context.presentation.slides;
        all.load("items/id");
        await context.sync();
        const id = loadedValue(() => slide.id);
        const deck = (loadedItems(all) ?? []).map((s) => s.id);
        return deckIdForSelectedSlide(id, deck) ?? id;
      },
      budgetMs ?? SELECTION_TIMEOUT_MS,
      true, // the Insert goes on without it: see `withTimeout`'s `quiet`
    );
    if (typeof slideId !== "string" || !slideId) return false;
    // The SAME budget as the read above: passing `budgetMs` bare gave the everyday Insert (which passes none) the 90 s readback budget
    // before drawing anything. office-js#7111 is that move never answering (measured 2026-12-15: eight times in eight); by 2026-12-22
    // the move answered in 0.3-0.6 s and it is the call issued straight AFTER it that gets no answer (`view-settle.ts`). The budget
    // stays.
    return await showSlide(slideId, budgetMs ?? SELECTION_TIMEOUT_MS);
  } catch {
    return false;
  }
}

/**
 * Run `fn` with the given slides NOT selected, then put the selection back. The live canvas is the bottleneck: the web client
 * repaints as shapes arrive and stops answering somewhere past twenty, so an in-place redraw onto the slide on screen is the worst
 * case (a real run died on its first batch: "did not respond while drawing shapes 1-10 of 39"). Looking away is free: select any
 * other slide, redraw there, select back. It does NOT buy a bigger batch: a 40-shape sync never answered on the real host (5 of 5
 * Updates, every Explode), so every slide takes `SHAPES_PER_SYNC`.
 *
 * A one-slide deck has nowhere to look, so this MAKES somewhere: a blank slide appended for the duration and deleted in the
 * `finally`. That is the first-chart case, otherwise the worst-served path. Two extra undo entries is a real cost, so it is not done
 * when a slide to park on already exists.
 *
 * Best-effort throughout: `setSelectedSlides` needs PowerPointApi 1.5, the host can swallow the scratch add, and it can refuse the
 * selection; each falls back to running `fn` on the live canvas, having put back anything it added. `deselected` tells the caller
 * which happened. `fn` runs ONCE: the fallbacks are for the SETUP failing; a redraw that dies is the caller's to recover from, with
 * the error it threw.
 */
export async function withSlideDeselected<T>(slideIds: string[], fn: (deselected: boolean) => Promise<T>): Promise<T> {
  if (!supports("1.5")) return fn(false);
  let restore: string[] | null = null;
  /** The slide this function parked the view on, so it can tell later whether
   *  the user has since moved away from it. */
  let parkedOn: string | null = null;
  /** A slide this function ADDED purely to have somewhere to look. Removed in
   *  the `finally`; never shown to `fn`, and never the user's own. */
  let scratchId: string | null = null;
  /**
   * Whether the SETUP found nowhere to look, so `fn` has to run on the live canvas. A decision, not a call: `fn(false)` made from
   * inside the setup `try` was caught by that `try`'s own `catch` (which ends in `fn(false)`), so a redraw that died on the live
   * canvas had its error dropped and ran a SECOND time, on a chart the first attempt had already deleted, and `updateChartResilient`
   * never reached its catch. Only a SETUP failure may fall back; `fn`'s own failure belongs to the caller.
   */
  let liveCanvas = false;
  try {
    // Bounded, on the selection budget: this is the first thing an in-place update does, and a host that goes quiet here does not
    // throw: the promise never settles, `runInsert`'s `finally` never runs and the pane's busy counter stays up for the session. The
    // failure is silence, so only a deadline can see it.
    const moved = await boundedRun(
      "looking away from the slide being redrawn",
      async (context) => {
        const presentation = context.presentation as unknown as {
          getSelectedSlides(): { items: { id: string }[]; load(p: string): void };
          setSelectedSlides(ids: string[]): void;
          slides: PowerPoint.SlideCollection;
        };
        const selected = presentation.getSelectedSlides();
        selected.load("items/id");
        const all = context.presentation.slides;
        all.load("items/id");
        await context.sync();
        const deck = all.items.map((s) => s.id);
        // As the deck names them: a selected slide's own id may lack the suffix (see `deckIdForSelectedSlide`).
        const previous = selected.items.map((s) => deckIdForSelectedSlide(s.id, deck) ?? s.id);
        const elsewhere = deck.find((id) => !slideIds.includes(id));
        // Nowhere to look YET. Report the selection anyway: the caller makes a slide to look at and still needs to know where to put
        // the user back.
        if (!elsewhere) return { previous, parkedOn: null };
        presentation.setSelectedSlides([elsewhere]);
        await syncViewMove(context);
        return { previous, parkedOn: elsewhere };
      },
      SELECTION_TIMEOUT_MS,
      // Quiet: a park that does not answer falls back to the live canvas and the redraw goes on; a late answer is recorded, not shown in red.
      true,
    );
    if (moved.parkedOn === null) {
      // Every slide in the deck is one we are about to draw on: make a blank one at the end, look at that, and take it away after. A
      // slide that landed, could not be used and could not be taken back out is left in the deck: said (`noteStrayScratchSlide`).
      scratchId = await addScratchSlide(
        undefined,
        () => noteStrayScratchSlide(false),
        () => noteStrayScratchSlide(false),
      );
      if (!scratchId) {
        // The host swallowed the add: nothing landed, nothing to clean up, and the live canvas is the only surface.
        liveCanvas = true;
      } else if (!(await showSlide(scratchId, SELECTION_TIMEOUT_MS))) {
        // It landed but the host will not look at it: an unusable scratch slide is litter, so take it back out. On the selection
        // budget, like the park and the restore: with none, every update to a chart on a one-slide deck whose host would not move the
        // view waited the 90 s readback budget (office-js#7111).
        await removeScratchSlide(scratchId);
        scratchId = null;
        liveCanvas = true;
      } else {
        trace("host", "parked on a scratch slide", { scratchId });
      }
    }
    if (!liveCanvas) {
      restore = moved.previous;
      parkedOn = moved.parkedOn ?? scratchId;
    }
  } catch {
    // A host that will not tell us what is selected, or will not change it: draw on the live canvas, taking out anything already
    // added.
    if (scratchId) await removeScratchSlide(scratchId);
    liveCanvas = true;
  }
  if (liveCanvas) return fn(false);
  try {
    return await fn(true);
  } finally {
    // Put the user back where they were, unless they have moved themselves: an off-screen redraw can run for tens of seconds, and
    // restoring unconditionally snapped them back and discarded their navigation. Restore only from the slide this function parked
    // them on. Failing to restore is not worth surfacing.
    if (restore?.length) {
      // Bounded too: this sits in a `finally`, so a sync that never settles stops the `finally` completing, and the caller's own
      // `finally` (which decrements the pane's busy counter) never runs.
      // `unwinding`: after a Stop this is the call that must still go, once the view has settled.
      await unwinding(() =>
        boundedRun(
          "putting the view back",
          async (context) => {
            const presentation = context.presentation as unknown as {
              getSelectedSlides(): { items: { id: string }[]; load(p: string): void };
              setSelectedSlides(ids: string[]): void;
            };
            const now = presentation.getSelectedSlides();
            now.load("items/id");
            await context.sync();
            const known = [...new Set([parkedOn ?? "", ...restore])];
            const ids = now.items.map((s) => deckIdForSelectedSlide(s.id, known) ?? s.id);
            // Untouched means: still on the slide we parked on, plus at most the slides they had selected before. The web host
            // left slides 1 AND 2 selected after an Explode (2026-12-23): a view that held the parked slide beside the ones
            // being restored was read as "the user moved", so nothing was put back and they stayed on slide 1.
            const untouched =
              ids.includes(parkedOn ?? "") && ids.every((id) => id === parkedOn || restore.includes(id));
            if (!untouched) return;
            presentation.setSelectedSlides(restore);
            await syncViewMove(context);
          },
          SELECTION_TIMEOUT_MS,
          true, // quiet: a cosmetic restore, below; its late answer is recorded, not shown in red
        ),
      ).catch(() => {
        // Deliberately nothing: failing to restore costs a scroll position, while not returning from this `finally` costs the pane's
        // busy counter. A TIMEOUT is traced by `withTimeout` ("gave up waiting"); a REFUSAL is not, since `ppRun` does not wrap the
        // callback in `step`, so a host that rejects this batch is discarded here and nowhere else. Accepted for a cosmetic restore.
      });
    }
    // Take the scratch slide back out AFTER the restore, never before: deleting the slide the view is on leaves the host to choose
    // where the user lands. Unconditional, even when the restore was skipped: a blank slide left at the end of their deck is litter
    // whether or not anyone is looking at it.
    if (scratchId) {
      await removeScratchSlide(scratchId);
    }
  }
}

/**
 * Take the scratch slide `id` back out, and when that is not CONFIRMED say so (`noteStrayScratchSlide`): the pane tells the user
 * in the note of the action, because a blank slide at the end of their deck is theirs to delete and they cannot know it is there.
 * Whether it is the LAST slide is asked of the deck's own listing (a read on this failure path only, bounded); anything but a
 * listing that answered and ends with this id is "not known", and the note then gives no position. Never deletes anything: the
 * slide it names was added by this call, and a delete that did not take is not retried by another route here.
 */
function removeScratchSlide(id: string): Promise<void> {
  return unwinding(() => removeScratchSlideNow(id));
}

async function removeScratchSlideNow(id: string): Promise<void> {
  if (await deleteSlideById(id)) return;
  let last = false;
  try {
    const ids = await withTimeout(
      slideIds(),
      SELECTION_TIMEOUT_MS,
      "checking where the blank slide is",
      undefined,
      true,
    );
    last = !!ids && ids[ids.length - 1] === id;
  } catch {
    /* the position is simply not known */
  }
  trace("host", "scratch slide could not be removed", { scratchId: id, last });
  console.warn(
    "SSF Charts: could not remove the blank slide used to redraw off-screen — the user is told in the note.",
  );
  noteStrayScratchSlide(last);
}
