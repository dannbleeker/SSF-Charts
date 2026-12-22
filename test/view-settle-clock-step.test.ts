import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import {
  _resetViewSettleForTest,
  _setBatchTimeoutForTest,
  _setReadbackTimeoutForTest,
  _setSelectionTimeoutForTest,
  _setViewSettleForTest,
  showSlide,
} from "../src/render/powerpoint";
import { boundedRun } from "../src/render/host-deadline";
import { viewSettleRemainingMs } from "../src/render/view-settle";

/**
 * The wait after a view move is measured on a clock that cannot be set: a wall clock stepped back (a time sync, a laptop waking)
 * must not make the next call wait as long as the step. Real timers and small real numbers, as in view-settle.test.ts; only
 * `Date` is faked, because that is the clock the step is made on.
 *
 * The fake host judges its hang window on `Date` too, so it is switched off here: this test asks how long the add-in waits,
 * not whether the host would have answered.
 */
const SETTLE = 200;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

beforeEach(() => {
  installHost([makeSlide("s1"), makeSlide("s2")]);
  _setViewSettleForTest(SETTLE, 800);
  _resetViewSettleForTest();
  faults.hangWithinMsOfSelectionChange = null;
  _setBatchTimeoutForTest(1_500);
  _setSelectionTimeoutForTest(1_500);
  _setReadbackTimeoutForTest(1_500);
});
afterEach(() => {
  vi.useRealTimers();
  _setViewSettleForTest(0, 0);
  _setBatchTimeoutForTest(45_000);
  _setSelectionTimeoutForTest(4_000);
  _setReadbackTimeoutForTest(90_000);
});

const readSlides = () =>
  boundedRun("reading the slides", async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    return slides.items.map((s) => s.id);
  });

/** How long a read made straight after a move takes while the wall clock is stepped by `stepMs`; null when it had not answered by `capMs`. */
async function readAfterMoveWithStep(stepMs: number, capMs: number): Promise<number | null> {
  await showSlide("s2");
  vi.useFakeTimers({ toFake: ["Date"], now: Date.now(), shouldAdvanceTime: true });
  vi.setSystemTime(Date.now() + stepMs);
  const at = performance.now();
  const answered = await Promise.race([readSlides().then(() => true), sleep(capMs).then(() => false)]);
  return answered ? performance.now() - at : null;
}

describe("the view-settle wait does not follow the wall clock", () => {
  it("a clock stepped back 5 s does not make the next call wait 5 s", async () => {
    const took = await readAfterMoveWithStep(-5_000, 1_000);
    expect(took, "no answer within 1 s for a 200 ms settle").not.toBeNull();
    expect(took!).toBeLessThan(SETTLE + 250);
  }, 20000);

  it("the remainder never exceeds the settle, whatever the clock says", async () => {
    await showSlide("s2");
    // `now` far before the move, as a clock stepped back reads.
    expect(viewSettleRemainingMs(performance.now() - 60_000)).toBeLessThanOrEqual(SETTLE);
    expect(viewSettleRemainingMs(-1e9)).toBeLessThanOrEqual(SETTLE);
  });

  it("control: with a steady clock the call still waits out the settle", async () => {
    const took = await readAfterMoveWithStep(0, 1_000);
    expect(took).not.toBeNull();
    expect(took!).toBeGreaterThanOrEqual(SETTLE - 60);
  }, 20000);

  it("control: a clock stepped FORWARD 5 s does not skip the wait", async () => {
    const took = await readAfterMoveWithStep(5_000, 1_000);
    expect(took).not.toBeNull();
    expect(took!).toBeGreaterThanOrEqual(SETTLE - 60);
  }, 20000);
});
