// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import { _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { addSlideForChartOutcome } from "../src/render/insert-chart";
import { shapesLeftIn } from "../src/taskpane/failed-draw";
import { faults, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

/** No answer is not a "no": a slide whose add timed out may be in the deck, and one chart's count does not answer for another chart. */
afterEach(() => {
  vi.unstubAllGlobals();
  stallSyncOn.clear();
  faults.deckMasterHasNoBlank = false;
  _setReadbackTimeoutForTest(90_000);
});

/** Adds a slide with sync `k` stalled, and says what came of it, the slides in the deck afterwards, and how long the add took. */
async function addWithStall(k: number, noBlank = false) {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0], () => true);
  faults.deckMasterHasNoBlank = noBlank;
  _setReadbackTimeoutForTest(15);
  stallSyncOn.clear();
  stallSyncOn.add(trips.syncs + k);
  const out = await addSlideForChartOutcome();
  await new Promise((r) => setTimeout(r, 150));
  return { ...out, grew: slides.length > 2 };
}

it.each([false, true])(
  "a new blank slide is never denied (no blank layout: %s)",
  async (noBlank) => {
    const denied: number[] = [];
    let landedUnnamed = 0;
    for (let k = 1; k <= 14; k++) {
      const out = await addWithStall(k, noBlank);
      if (out.grew && !out.slideId) landedUnnamed++;
      if (out.grew && !out.slideId && !out.mayHaveAdded) denied.push(k);
    }
    expect(landedUnnamed).toBeGreaterThan(0);
    expect(denied).toEqual([]);
  },
  60_000,
);

it("over several charts, what is known of one does not hide what is unknown of another", () => {
  const second = shapesLeftIn([{ secondCopy: 2 }, { secondCopyUnknown: true }]);
  expect(second).toMatch(/kept 2 extra shapes/);
  expect(second).toMatch(/did not say whether a second copy/);
  const lists = shapesLeftIn([{ partsUnlisted: true }, { partsUnlistedUnknown: true }]);
  expect(lists).toMatch(/would not save the lists/);
  expect(lists).toMatch(/did not confirm the lists/);
  const pictures = shapesLeftIn([{ pictureLeft: 1 }, { pictureLeftUnknown: true }]);
  expect(pictures).toMatch(/left 1 shape/);
  expect(pictures).toMatch(/did not confirm their shapes were removed/);
});
