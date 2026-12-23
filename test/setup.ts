import { afterAll, beforeEach } from "vitest";
import { cancelPendingTimers, trackTimers } from "./helpers/pending-timers";
import { settleTiming } from "../src/render/draw-first";
import { slideDrawRate } from "../src/render/run-state";
import {
  _setReReadRetryDelayForTest,
  _setCountSettleDelayForTest,
  _setRasterGapForTest,
  _setViewSettleForTest,
  _resetViewSettleForTest,
} from "../src/render/powerpoint";

// Only where there is a page to take away: a preview redraw armed by the last test ran after jsdom was gone and failed a green run.
if (typeof document !== "undefined") {
  trackTimers();
  afterAll(() => void cancelPendingTimers());
}

/**
 * A fake host has no lag to settle, so no suite should pay for one.
 *
 * `REREAD_RETRY_MS` buys two things against the real host: the pre-grouping
 * re-read's second attempt, and the orphan instrument's second shape count. Both
 * exist because PowerPoint on the web answers a question it has already
 * committed the answer to — round 084 reported four slides growing by 23 shapes
 * apiece, measured 1.3 seconds after an `addGroup` that had synced, on slides
 * the deck inventory then showed holding one grouped chart each.
 *
 * In a suite that lag is fiction. The fake answers correctly the first time, so
 * every one of those waits is dead time — and it is per UPDATE, which took four
 * selftest scenarios past their five-second budget the moment the second count
 * landed. Set once here rather than in each test that happens to enable tracing,
 * because the next such test would hit the same wall and the wall has nothing to
 * do with what it is testing.
 *
 * The production default is deliberately NOT changed: 1.5s is sized to a real
 * host that was measured lagging 1.3s.
 */
beforeEach(() => {
  // How fast a slide was seen to draw is kept for the run; a test starts a run, so it starts without a neighbour's measurement.
  slideDrawRate.clear();
  // The patient reads of a draw the host may show late (about 10 s on a real host) are counted in reads and in the fake's syncs,
  // not in seconds: same number of reads, no waiting.
  settleTiming.pauses = [0, 1, 1, 1, 1, 1];
  settleTiming.late = [1, 1, 1];
  settleTiming.none = [1, 1, 1, 1, 1, 1, 1, 1];
  _setReReadRetryDelayForTest(1);
  // The orphan reading owns a separate, longer settle (COUNT_SETTLE_MS, 4s,
  // sized from the archive). Same argument: the fake answers correctly the
  // first time, so every one of those waits is dead time — and it is per
  // UPDATE, which would put four seconds on each of a dozen updates.
  _setCountSettleDelayForTest(1);
  // And the gap before re-rasterising a slide the host has just rasterised
  // (RASTER_GAP_MS, 3s). Same argument, and this one is spent on a fake whose
  // rasteriser cannot hang at all: the wait exists for a real host that answers
  // the first render and then never returns from the second. Four selftest
  // scenarios went over their five-second budget the moment it landed.
  _setRasterGapForTest(0);
  // And the wait the real host needs after the view has moved (VIEW_SETTLE_MS, 1s; view-settle.ts). A fake host has no view to
  // settle, so every move would be dead time, per move, in every suite that updates a chart. A test of the mechanism sets a
  // real, small value for itself, and this resets it so one test's setting cannot leak into the next.
  _setViewSettleForTest(0, 0);
  _resetViewSettleForTest();
});
