// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { setTracing, traceLog } from "../src/core/trace";
import { _setReReadRetryDelayForTest } from "../src/render/group-reread";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { CHART_TAG, insertSceneIntoSlide, listChartsInDeck } from "../src/render/powerpoint";
import { markMayNotMatch, markUntouched, mayNotMatchOf, untouchedOf } from "../src/render/run-state";
import { faults, installHost, makeSlide, stallSyncOn, trips, type FakeShape } from "./helpers/office-host";

/**
 * The LATE grouping sync (a chart the drawing context would not list) that got no answer was taken for a refusal, and the chart
 * for loose. The group could form after that, round the anchor with the only config: a chart nothing finds, and nothing said so.
 * It is looked for like the group of any other unanswered grouping sync.
 */
beforeEach(() => {
  _setBatchTimeoutForTest(25);
  _setReadbackTimeoutForTest(25);
  _setReReadRetryDelayForTest(0);
  faults.groupHidesChildren = true;
  setTracing(true);
});
afterEach(() => {
  faults.groupHidesChildren = false;
  faults.listsEmptyInTheContextThatChangedTheSlide = false;
  stallSyncOn.clear();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
});

const insert = async (stallAt?: number) => {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.listsEmptyInTheContextThatChangedTheSlide = true;
  const cfg = JSON.parse(JSON.stringify(sampleConfig("stacked")));
  const mark = traceLog(0).entries.length;
  stallSyncOn.clear();
  if (stallAt) stallSyncOn.add(trips.syncs + stallAt);
  const target = await insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 40,
  });
  const stalled = traceLog(0)
    .entries.slice(mark)
    .some((e) => /gave up waiting/.test(e.message) && /grouping the chart late/.test(JSON.stringify(e.data)));
  return { slide: slides[0] as { created: FakeShape[] }, target, stalled };
};

describe("a late grouping sync that timed out", () => {
  it("the group that lands after it is the chart: it holds the config and the deck finds it", async () => {
    let seen = 0;
    for (let k = 5; k < 40 && !seen; k++) {
      const { slide, target, stalled } = await insert(k).catch(
        () => ({ stalled: false }) as Awaited<ReturnType<typeof insert>>,
      );
      if (!stalled) continue;
      seen++;
      await new Promise((r) => setTimeout(r, 100));
      const group = slide.created.find((s) => !s.deleted && s.type === "group");
      expect(group, "the late group never formed: the test does not show the case").toBeDefined();
      expect(group!.tagStore.get(CHART_TAG), "the group holds no config").toBeTruthy();
      expect(target?.shapeId).toBe(group!.id);
      expect((await listChartsInDeck()).charts).toHaveLength(1);
    }
    expect(seen, "no sync stalled was the late grouping one").toBe(1);
  }, 60_000);
});

it("a failure says untouched or in doubt, never both: the last mark stands", () => {
  const err = markMayNotMatch(new Error("x"), { slideId: "s", state: "mixed", mayRemain: 0 });
  markUntouched(err, { slideId: "s", mayRemain: 1 });
  expect(untouchedOf(err)?.mayRemain).toBe(1);
  expect(mayNotMatchOf(err)).toBeUndefined();
});
