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
import { SeveralChartsSelected } from "./several-charts";
import { step } from "./host-run";
import { syncViewMove, unwinding, waitCredit, withoutViewSettle } from "./view-settle";
import { READBACK_TIMEOUT_MS, SELECTION_TIMEOUT_MS } from "./host-timing";
import { addScratchSlide, deleteSlideById, slideIds } from "./deck-slides";
import { noteStrayScratchSlide } from "./scratch-leftover";

/**
 * Put the view ON a slide, and say whether it worked.
 *
 * The exact inverse of `withSlideDeselected`, and it exists for the same
 * reason: what the user is looking at changes how the host behaves. The
 * live-canvas repaint is the add-in's worst case — a real run died on its
 * first batch with "did not respond while drawing shapes 1-10 of 39" — and
 * every guard written for it has only ever been exercised against a fake. The
 * self-test uses this to put a chart genuinely on screen before redrawing it,
 * because a test that quietly redraws off-screen is testing the easy case.
 *
 * Best-effort on the same terms: `setSelectedSlides` is PowerPointApi 1.5.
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
      // Every caller goes on without the move (it answers false), so a late
      // answer is no failure of theirs: see `withTimeout`'s `quiet`.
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
 * Wait for the user to click an SSF chart, and hand back what they clicked.
 *
 * The one path a real user travels that nothing can script. `setSelectedShapes`
 * is Office.js selecting a shape — the same call in theory as a human clicking
 * one, and on PowerPoint on the web demonstrably not the same in practice: it
 * is taken, and the selection subsystem then stops answering. So the battery
 * cannot reach the pane's most-used read by driving it, and reaching it by
 * asking a person to click is not a workaround, it is the only honest version
 * of the test.
 *
 * Nothing here touches `setSelectedShapes`. It listens, which is what the pane
 * itself does, and reads the selection the host volunteers.
 *
 * Reports whether anyone clicked AT ALL, separately from whether a chart came
 * back. "Nobody clicked" and "you clicked and the host would not tell us what"
 * are different findings, and only the first is the person's doing — blaming
 * them for the second is how a report stops being read.
 *
 * The two budgets are also separate, and conflating them was a bug worth
 * naming: `budgetMs` is how long to wait for a HUMAN, `readBudgetMs` is how
 * long to let the host answer once one has acted. Using the first for both did
 * not merely make a wedged host slow — a click at 29 seconds started a read
 * with 30 seconds of rope, the deadline cut it off one second later, and the
 * scenario reported "nobody clicked" about a person who had just clicked.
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
          // The host was asked and did not answer. Recorded rather than
          // swallowed: "you clicked something that is not a chart" and "the
          // host would not tell us what you clicked" are different findings,
          // and only the first is about what the user did.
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
    // A countdown, because a battery that silently waits is indistinguishable
    // from one that has hung — and this one is waiting for a PERSON, who needs
    // to know they are the thing being waited for.
    const tick = setInterval(() => {
      const left = Math.ceil((budgetMs - (Date.now() - startedAt)) / 1000);
      if (left > 0) onWaiting?.(left);
    }, 1_000);
    // A click already being read is not a missed deadline. Let it land first —
    // it is bounded by `readBudgetMs` and cannot extend this indefinitely.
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
      // -1 is not "none". It is "the host answered the sync and then would not
      // say what is selected", which is a third outcome and must not be
      // reported as an empty selection.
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
 * Which selection call, exactly, stops PowerPoint on the web from answering.
 *
 * We have two accounts and they name different culprits. This project measured
 * a run where `setSelectedShapes([id])` — the NON-empty select — was taken
 * happily and every selection call after it went silent for a full 90-second
 * budget. office-js#3698 reports that `setSelectedShapes([])` — the EMPTY
 * clear — "causes the `PowerPoint.run` promise to never resolve". Both can be
 * true, but the add-in cannot be built on "probably both", and another blind
 * round would produce the same ambiguity at the same cost.
 *
 * So: a ladder, run in one context after another, from the least invasive call
 * to the most. **It stops at the first rung that goes silent**, and that is the
 * whole design. Once the subsystem is wedged every later call is silent too, so
 * running the rest would produce four timeouts and name nothing — which is
 * precisely the ambiguity being resolved. One silence, with the call that
 * preceded it, is an answer.
 *
 * The rungs interleave writes with reads deliberately: a write that is *taken*
 * and a subsystem that still *answers* are different facts, and the observed
 * failure has the first without the second.
 */
export async function selectionLadder(slideId: string, shapeId: string, budgetMs: number): Promise<LadderRung[]> {
  // EXEMPT FROM THE VIEW-SETTLE WAIT, on purpose. The ladder asks what this host does with the call that comes straight after
  // a selection call, and its archived answers ("silent at the read after selecting a shape") are about exactly that call.
  // With the wait in, every rung would be an answer to a different question and the claim would be quietly retired. The
  // moves it makes are still recorded, so the first call after the ladder waits like any other (view-settle.ts).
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
      // A refusal is informative and survivable — the host said no and is still
      // talking, so the ladder carries on. Silence is terminal: nothing after
      // it can be attributed to anything.
      return !silent;
    }
  };
  const read = (when: string) =>
    run(`read the selection ${when}`, async () => `${await readSelectionCount(budgetMs)} shape(s)`);

  // Rung 0 is the control, and skipping it would invalidate everything: if the
  // host will not answer a selection read BEFORE anything has touched it, the
  // wedge is not ours to have caused and no later rung means a thing.
  if (!(await read("before anything touches it"))) return rungs;
  // The pane does this on its normal path already, so a silence here would be a
  // far bigger finding than the one being chased.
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
 * Select one shape, so the pane's selection-driven paths can be reached without
 * a human clicking.
 *
 * The setter is on **Slide**, not `Presentation` — which is the whole reason
 * the self-test believed for months that this could not be done at all (see the
 * header of `selftest.ts`). `Presentation` has `getSelectedShapes` and
 * `setSelectedSlides` but no `setSelectedShapes`; the shape half lives one class
 * down.
 *
 * The slide is selected first. A shape on a slide nobody is looking at is not a
 * selection the user could have made, and on some hosts the shape set is
 * ignored unless its slide is current.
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
        // The inner bound has to honour the caller's budget too. It did not,
        // and a caller asking for ten seconds still waited the full ninety
        // here — the outer `boundedRun` cannot cut in while this one holds.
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
 * Drop the shape selection — by moving the SLIDE selection, and ONLY that.
 *
 * This used to ask for the clear first and re-select the slide as a fallback.
 * The empty-array call is now gone entirely, because reading the tracker
 * properly turned up something the earlier comment here did not know:
 * office-js#3698 reports that `slide.setSelectedShapes([])` on the web "does
 * not clear the selection, causes the `PowerPoint.run` promise to never
 * resolve, and produces no error messages."
 *
 * So the call was doing nothing useful and possibly doing the damage. It cannot
 * clear the selection on the web (office-js#3083, the reason the slide
 * re-select existed as a fallback in the first place), and it is a documented
 * candidate for the silence measured here. Keeping it meant paying a full
 * budget to be told nothing, on the exact host it does not work on.
 *
 * Re-selecting the slide drops the shape selection on every host observed, and
 * is what the fallback already did. What is left is the half that works.
 *
 * The reason any of this matters is downstream: on the web a picture cannot be
 * inserted while another shape is selected (office-js#3698 again), so code that
 * leaves a chart selected breaks the NEXT operation rather than its own — the
 * worst kind of failure to diagnose.
 */
export async function clearShapeSelection(slideId: string, budgetMs?: number): Promise<void> {
  if (!canSelectShapes()) return;
  await showSlide(slideId, budgetMs);
}

/**
 * Drop the shape selection without being told which slide it is on.
 *
 * `clearShapeSelection` needs a slide id, and the everyday insert has none: the
 * user selected a shape, the pane read its bounds, and nothing in that flow
 * ever names the slide. So this asks the host which slide is showing and hands
 * that to the same clear.
 *
 * It exists because of two published PowerPoint-on-the-web bugs that both fire
 * on that flow, in opposite ways, from the same cause — a shape being selected
 * while the add-in draws:
 *
 * - **office-js#2775**: adding a text box DELETES the shape that was selected.
 *   Every chart this add-in draws contains text boxes, and the insert path
 *   deliberately leaves the user's shape selected because that is how it learns
 *   where to put the chart. Selecting a picture and inserting a chart beside it
 *   would silently destroy the picture.
 * - **office-js#3698**: a picture cannot be inserted while another shape is
 *   selected — and the same insert path inserts a picture when a chart is too
 *   dense to draw as shapes.
 *
 * Neither is confirmed on the host the owner actually uses; the self-test's
 * "a selected shape survives an insert" is what would confirm the first. This
 * runs anyway, because it costs one selection call the update path already
 * makes twice, and the failure it prevents is the user losing their own
 * content. Best-effort throughout — a host that will not say which slide is
 * showing leaves the selection exactly as it was, which is today's behaviour.
 *
 * The single Insert no longer calls this when its selection read answered with
 * an empty list (`readInsertSelection`): there is nothing to drop, and the drop
 * is 760-876ms. Every other outcome of that read still calls it.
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
    // The SAME budget as the read above. This passed `budgetMs` through bare, so
    // the everyday Insert (which passes nothing) gave the slide move the 90s
    // readback budget, before drawing anything. office-js#7111 is that move
    // never answering, and on 2026-12-15 it did not, eight times in eight.
    // 2026-12-22 narrowed this: the move answers in 0.3-0.6 s and it is the call
    // issued straight AFTER it that gets no answer (`view-settle.ts`), so a read
    // that follows a move now waits out the settle first. The budget stays.
    return await showSlide(slideId, budgetMs ?? SELECTION_TIMEOUT_MS);
  } catch {
    return false;
  }
}

/**
 * Run `fn` with the given slides NOT selected, then put the selection back.
 *
 * The live canvas is the bottleneck, not PowerPoint: the web client repaints as
 * shapes arrive and stops answering somewhere past twenty. Updating a chart in
 * place is therefore the worst case in the whole add-in — a redraw of every
 * shape, onto the one slide guaranteed to be on screen. A real run died on the
 * FIRST batch: "did not respond while drawing shapes 1-10 of 39".
 *
 * Looking away is free. Select any other slide, redraw there, select back. It
 * does NOT buy a bigger batch: until 2026-12-23 this redraw was handed 40 shapes
 * a sync on the strength of the slide being off-screen, and on the real host that
 * never answered (5 of 5 Updates, every Explode). Every slide takes
 * `SHAPES_PER_SYNC`.
 *
 * A one-slide deck has nowhere to look, so this MAKES somewhere: a blank slide
 * appended for the duration and deleted in the `finally`. That case is not the
 * rare one it sounds like — it is a user building their first chart, and it was
 * the worst-served path in the add-in. Every edit ran on the live canvas at
 * batch 10, which is the exact configuration a real run died in ("did not
 * respond while drawing shapes 1-10 of 39"), and the deck with the fewest
 * slides to look away to is the one most likely to have only the chart on it.
 * Two extra undo entries is a real cost and the reason this is not done when a
 * slide to park on already exists; a redraw that kills the tab is a worse one.
 *
 * Entirely best-effort throughout: `setSelectedSlides` needs PowerPointApi 1.5,
 * the host can swallow the scratch add, and it can refuse the selection. Every
 * one of those falls back to running `fn` on the live canvas exactly as before,
 * having first put back anything it managed to add. `deselected` tells the
 * caller which happened, so it knows whether the wait budget it just used was
 * the off-screen one. (No caller needs it today; the batch size is not its business.)
 *
 * `fn` runs ONCE. Those fallbacks are for the SETUP failing; a redraw that dies
 * is the caller's to recover from — with the error it threw — and is never run
 * again here.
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
   * Whether the SETUP found nowhere to look, so `fn` has to run on the live
   * canvas.
   *
   * A decision, not a call. `fn(false)` used to be made from inside the setup
   * `try`, and that `try`'s `catch` ends in `fn(false)` too — so a redraw that
   * died on the live canvas was caught by the setup's own handler, its error
   * dropped, and the redraw run a SECOND time. By then the first attempt had
   * deleted the chart and committed some of its replacement: the second resolved
   * a dead shape id, returned null, and `updateChartResilient` (which is built to
   * receive the first error) never reached
   * its catch — no sweep, no slide swap, no picture floor, no Stop — and the
   * pane told the user the chart was no longer on the slide, over a slide
   * holding half of it. Only a SETUP failure may fall back; `fn`'s own failure
   * belongs to the caller.
   */
  let liveCanvas = false;
  try {
    // Bounded, on the selection budget. This is the FIRST thing an in-place
    // update does, and it was two raw `PowerPoint.run`s sandwiching draw work
    // that is bounded per batch — so the one part of the update that could hang
    // forever was the part before anything was drawn. `showSlide` bounds the
    // identical `setSelectedSlides` call thirty lines away.
    //
    // A host that goes quiet here does not throw: the promise never settles,
    // this function never returns, `doInsert`'s `finally` never runs, and the
    // pane's busy counter stays up for the rest of the session — dead selection
    // banner, frozen status strip, an auto-update timer re-arming forever. The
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
        // Nowhere to look YET. Report the selection anyway — the caller below
        // makes a slide to look at, and it still has to know where to put the
        // user back afterwards. Returning null here (as this did) threw that away.
        if (!elsewhere) return { previous, parkedOn: null };
        presentation.setSelectedSlides([elsewhere]);
        await syncViewMove(context);
        return { previous, parkedOn: elsewhere };
      },
      SELECTION_TIMEOUT_MS,
      // Quiet: a park that does not answer falls back to the live canvas, and
      // the redraw goes on. A late answer is recorded, not shown in red.
      true,
    );
    if (moved.parkedOn === null) {
      // Every slide in the deck is one we are about to draw on. Make a blank
      // one at the end, look at that instead, and take it away again after.
      // A slide that landed, could not be used and could not be taken back out is left in the deck: said (`noteStrayScratchSlide`).
      scratchId = await addScratchSlide(
        undefined,
        () => noteStrayScratchSlide(false),
        () => noteStrayScratchSlide(false),
      );
      if (!scratchId) {
        // The host swallowed the add: nothing landed, nothing to clean up, and
        // the live canvas is still the only surface available.
        liveCanvas = true;
      } else if (!(await showSlide(scratchId, SELECTION_TIMEOUT_MS))) {
        // It landed but the host will not look at it — an unusable scratch
        // slide is litter, so take it back out before falling through.
        // On the selection budget, like the park above and the restore below:
        // with none this waited the 90s readback budget, on every update to a
        // chart on a one-slide deck whose host would not move the view
        // (office-js#7111).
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
    // A host that will not tell us what is selected, or will not change it —
    // draw on the live canvas as before rather than refusing to draw at all.
    // Anything already added has to come back out on the way past.
    if (scratchId) await removeScratchSlide(scratchId);
    liveCanvas = true;
  }
  if (liveCanvas) return fn(false);
  try {
    return await fn(true);
  } finally {
    // Put the user back where they were — unless they have moved themselves.
    //
    // An off-screen redraw can run for tens of seconds, and the user is free
    // to click through the deck while it does. Restoring unconditionally then
    // snapped them back to wherever they happened to be standing when the
    // redraw started, discarding their navigation with no notice. So restore
    // only from the slide this function parked them on: if the view is still
    // there, nobody has touched it and putting them back is right; if it has
    // moved, the move was theirs and it wins.
    //
    // Failing to restore is not worth surfacing: they are one click from it.
    if (restore?.length) {
      // Bounded too, and it matters more here than the comment above suggests.
      // This sits in a `finally`, so a sync that never settles does not merely
      // skip the restore — it stops the `finally` from completing, which means
      // the caller's own `finally` never runs either. The pane's busy counter
      // is decremented in one of those. Failing to restore the view is cheap;
      // never returning from the update that did it is not.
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
        // DELIBERATELY NOTHING, and the paragraph above is the reason: failing to
        // restore the view costs the user a scroll position, while not returning
        // from this `finally` costs them the pane's busy counter.
        //
        // WHAT IS AND IS NOT ON THE RECORD, checked rather than assumed. A
        // TIMEOUT is traced by `withTimeout` ("gave up waiting", with this call's
        // label). A REFUSAL is not: `ppRun` patches `context.sync` for counting
        // and then calls the callback directly — it does not wrap it in `step`,
        // which is the thing that traces an error — so a host that rejects this
        // batch is discarded here and nowhere else. That is accepted on purpose
        // for a cosmetic restore, and it is written down because the honest
        // version of "best effort" names which effort goes unreported.
      });
    }
    // Take the scratch slide back out — AFTER the restore above, never before.
    // Deleting the slide the view is currently on leaves the host to choose
    // where the user lands, which is the one outcome this whole function exists
    // to avoid. Restoring first means the delete happens off-view.
    //
    // Unconditional: it runs even when the restore was skipped because the user
    // navigated away themselves. A blank slide the add-in left at the end of
    // their deck is litter whether or not anyone is looking at it.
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
