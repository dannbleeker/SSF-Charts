import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { failSyncsOn, faults, installHost, makeSlide, trips } from "./helpers/office-host";
import {
  _resetViewSettleForTest,
  _setBatchTimeoutForTest,
  _setReadbackTimeoutForTest,
  _setSelectionTimeoutForTest,
  _setViewSettleForTest,
  selectionLadder,
  showSlide,
  viewSettleStats,
  withoutViewSettle,
} from "../src/render/powerpoint";
import { bareSync, boundedRun, boundedSync, isTimeout } from "../src/render/host-deadline";
import { ppRun } from "../src/render/host-run";
import { isStopped, requestStop, resetStop } from "../src/render/run-stop";
import { syncViewMove } from "../src/render/view-settle";

/**
 * PowerPoint on the web does not answer a call made straight after the view has moved
 * (docs/WHAT-WE-KNOW.md, "A call straight after a view or selection move gets no answer"). The wait that stands between the two lives in one
 * place (`view-settle.ts`, reached through `ppRun`'s patched `context.sync`), and these tests pin each decision it makes against
 * a fake whose `hangWithinMsOfSelectionChange` is the measured failure: a call inside the window never answers.
 *
 * REAL TIMERS AND SMALL REAL NUMBERS, deliberately. The mechanism IS elapsed time, so a faked clock would test the fake. The wait
 * is 200 ms, the hang window 120 ms (the fake stamps a move when its sync STARTS, so any call that waited out the remainder is at
 * least 200 ms past the stamp and cannot land inside 120 on a loaded machine), and the grace 800 ms.
 */
const SETTLE = 200;
const WINDOW = 120;
const GRACE = 800;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

beforeEach(() => {
  installHost([makeSlide("s1"), makeSlide("s2")]);
  _setViewSettleForTest(SETTLE, GRACE);
  _resetViewSettleForTest();
  faults.hangWithinMsOfSelectionChange = WINDOW;
  // A call that hangs must end the test by an ASSERTION, not by vitest's own timeout.
  _setBatchTimeoutForTest(1_500);
  _setSelectionTimeoutForTest(1_500);
  _setReadbackTimeoutForTest(1_500);
});
afterEach(() => {
  _setViewSettleForTest(0, 0);
  _setBatchTimeoutForTest(45_000);
  _setSelectionTimeoutForTest(4_000);
  _setReadbackTimeoutForTest(90_000);
  faults.hangWithinMsOfSelectionChange = null;
  resetStop();
});

const readSlides = () =>
  boundedRun("reading the slides", async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    return slides.items.map((s) => s.id);
  });

describe("the wait after a view move", () => {
  it("makes the next call wait out the remainder, so it is answered where an immediate one is not", async () => {
    expect(await showSlide("s2")).toBe(true);
    const at = Date.now();
    expect(await readSlides()).toEqual(["s1", "s2"]);
    expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE - 40);
    expect(viewSettleStats.waits).toBe(1);
  });

  it("waits only the REMAINDER of the second, not a second in full", async () => {
    await showSlide("s2");
    await sleep(SETTLE - 50);
    const at = Date.now();
    await readSlides();
    const spent = Date.now() - at;
    expect(spent).toBeLessThan(SETTLE - 10);
    expect(viewSettleStats.waitedMs).toBeLessThan(SETTLE);
  });

  it("waits nothing when no call follows, and nothing at all for a run with no move", async () => {
    const at = Date.now();
    await showSlide("s2");
    expect(Date.now() - at, "the move itself, closing sync included, was held up").toBeLessThan(SETTLE - 20);
    expect(viewSettleStats.waits).toBe(0);
    _resetViewSettleForTest();
    await sleep(SETTLE + 20);
    await readSlides();
    expect(viewSettleStats.waits, "a call long after the move was made to wait").toBe(0);
  });

  it("holds a LATER sync in the same context that made the move", async () => {
    const seen = await boundedRun("move, then read in the same context", async (context) => {
      const presentation = context.presentation as unknown as { setSelectedSlides(ids: string[]): void };
      presentation.setSelectedSlides(["s2"]);
      await syncViewMove(context);
      const slides = context.presentation.slides;
      slides.load("items/id");
      await context.sync();
      return slides.items.length;
    });
    expect(seen).toBe(2);
    expect(viewSettleStats.waits).toBe(1);
  });

  it("holds the bounded and the bare sync wrappers too", async () => {
    await showSlide("s2");
    await ppRun(async (context) => {
      context.presentation.slides.load("items/id");
      await boundedSync(context, "reading after a move", 1_000);
      await showSlide("s1");
      context.presentation.slides.load("items/id");
      await bareSync(context, 1_000, "looking after a move");
    });
    expect(viewSettleStats.waits).toBe(2);
  });

  it("counts a move whose sync NEVER ANSWERED, from when it was issued plus the grace", async () => {
    faults.slideSelectNeverAnswers = true;
    faults.hangWithinMsOfSelectionChange = null;
    expect(await showSlide("s2", 100), "a move that never answers cannot be reported as made").toBe(false);
    faults.slideSelectNeverAnswers = false;
    const issued = Date.now() - 100;
    await readSlides();
    expect(Date.now() - issued).toBeGreaterThanOrEqual(GRACE + SETTLE - 60);
  });

  it("counts a move whose sync THREW", async () => {
    await expect(
      boundedRun("a move that is refused", async (context) => {
        const presentation = context.presentation as unknown as { setSelectedSlides(ids: string[]): void };
        presentation.setSelectedSlides(["s2"]);
        // The move's own sync is the next one the fake counts.
        failSyncsOn.add(trips.syncs + 1);
        await syncViewMove(context);
      }),
    ).rejects.toThrow();
    const at = Date.now();
    await readSlides();
    expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE - 40);
  });

  it("does not eat into the next call's deadline", async () => {
    // A budget of 60 ms is shorter than the 200 ms wait: the call is answered only if the wait is on top of it.
    await showSlide("s2");
    const slides = await boundedRun(
      "a short deadline after a move",
      async (context) => {
        context.presentation.slides.load("items/id");
        await context.sync();
        return context.presentation.slides.items.length;
      },
      60,
    );
    expect(slides).toBe(2);
    await showSlide("s1");
    await ppRun(async (context) => {
      context.presentation.slides.load("items/id");
      await boundedSync(context, "a short deadline after a move", 60);
    });
  });

  it("still gives up on a call that does not answer, one budget after the wait", async () => {
    await showSlide("s2");
    faults.wedgeAfterSyncs = 0;
    const at = Date.now();
    const err = await boundedRun(
      "a call the host never answers",
      async (context) => {
        context.presentation.slides.load("items/id");
        await context.sync();
      },
      150,
    ).then(
      () => null,
      (e: unknown) => e,
    );
    faults.wedgeAfterSyncs = null;
    expect(isTimeout(err)).toBe(true);
    expect(Date.now() - at).toBeGreaterThanOrEqual(SETTLE + 150 - 60);
  });

  it("ends a wait the moment Stop is pressed during it, and the call is not sent (view-settle-stop-aborts-the-wait.test.ts)", async () => {
    await showSlide("s2");
    const at = Date.now();
    const read = readSlides().then(
      () => null,
      (e: unknown) => e,
    );
    await sleep(30);
    requestStop();
    expect(isStopped(await read)).toBe(true);
    expect(Date.now() - at).toBeLessThan(SETTLE - 40);
  });

  it("holds no lock: two calls wait together, not one after the other", async () => {
    await showSlide("s2");
    const at = Date.now();
    await Promise.all([readSlides(), readSlides(), readSlides()]);
    expect(Date.now() - at).toBeLessThan(SETTLE * 1.8);
  });

  it("waits for a move that is still in flight when a read arrives, which is when its own selection event arrives", async () => {
    // The event our move raises can come before the move's sync has answered.
    faults.moveRaisesSelectionEvent = true;
    const seen: number[] = [];
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      void readSlides().then((ids) => seen.push(ids.length));
    });
    await showSlide("s2");
    await sleep(SETTLE + 150);
    expect(seen, "the pane's read of the selection our own move changed was not answered").toEqual([2]);
    faults.moveRaisesSelectionEvent = false;
  });
});

describe("a probe that measures the call straight after a move", () => {
  it("can be exempted, and then asks the question it always asked", async () => {
    await showSlide("s2");
    const err = await withoutViewSettle(() =>
      boundedRun(
        "the call straight after",
        async (context) => {
          context.presentation.slides.load("items/id");
          await context.sync();
        },
        150,
      ),
    ).then(
      () => null,
      (e: unknown) => e,
    );
    expect(isTimeout(err), "the exempt call was waited for, so it measured a different thing").toBe(true);
    expect(viewSettleStats.waits).toBe(0);
    // The moves it made were recorded: the first call outside the scope waits.
    await sleep(WINDOW + 20);
    await readSlides();
  });

  it("keeps the selection ladder reading what it read: silent at the call straight after a slide move", async () => {
    const rungs = await selectionLadder("s2", "no-such-shape", 250);
    const silent = rungs.find((r) => r.outcome === "silent");
    expect(silent?.step).toBe("read the selection after selecting the slide");
    expect(viewSettleStats.waits).toBe(0);
  });
});
