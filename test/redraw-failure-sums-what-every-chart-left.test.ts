// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { settleTiming } from "../src/render/draw-first";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import {
  insertSceneIntoSlide,
  listChartsInDeck,
  requestStop,
  resetStop,
  untouchedOf,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { faults, failSyncsCarrying, installHost, makeSlide, resetDrawBatchCount } from "./helpers/office-host";

/**
 * A failure that clears SEVERAL charts' new shapes says what ALL of them may have left. `abandonDraw` marks the one error once per
 * chart, so the last chart's `{slideId, mayRemain, stayed}` used to stand alone and the note undercounted by every other chart.
 *
 * The shape here: two charts are drawn, the host never keeps their group, the user presses Stop while the proof waits for it, and the
 * host refuses every delete, so each chart's clearing reports its own shapes as maybe remaining.
 */
beforeEach(() => {
  _setBatchTimeoutForTest(60);
  _setReadbackTimeoutForTest(60);
  settleTiming.pauses = [0, 300, 300];
});

afterEach(() => {
  failSyncsCarrying([]);
  faults.loseDrawBatches = [];
  resetStop();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
});

/** Two charts, on one slide or two; the mayRemain of one chart cleared alone is the baseline the sum is measured against. */
async function stoppedMayRemain(slidesN: number, charts: number): Promise<number | undefined> {
  const slides = [makeSlide("s1"), makeSlide("s2")].slice(0, slidesN);
  installHost(slides, [], slides[0]);
  const cfgs: any[] = [];
  for (let i = 0; i < charts; i++) {
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    cfg.title = `T${i}`;
    cfgs.push(cfg);
    await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: `s${(i % slidesN) + 1}`,
      left: 20 + 300 * Math.floor(i / slidesN),
      top: 40,
    });
  }
  const found = (await listChartsInDeck()).charts.map((c) => c.target);
  const items = cfgs.map((c, i) => {
    const next = { ...c, width: 400 };
    return { scene: buildChart(next), target: found[i], opts: { tagData: JSON.stringify(next) } };
  });
  resetDrawBatchCount();
  faults.loseDrawBatches = [5 * charts + 1];
  failSyncsCarrying(Array.from({ length: 12 }, (_, k) => ({ kind: "delete" as const, nth: k })));
  setTimeout(requestStop, 120);
  let err: unknown;
  await updateChartsInSlides(items).catch((e: unknown) => (err = e));
  return untouchedOf(err)?.mayRemain;
}

describe("a redraw failure that cleared several charts says what all of them left", () => {
  for (const slidesN of [1, 2])
    it(`two charts on ${slidesN} slide(s): the shapes that may remain are the sum, not the last chart's`, async () => {
      const one = await stoppedMayRemain(slidesN, 1);
      resetStop();
      const both = await stoppedMayRemain(slidesN, 2);
      expect(one, "the baseline: one chart's clearing may leave shapes").toBeGreaterThan(0);
      expect(both).toBeGreaterThanOrEqual(2 * (one ?? 0));
    }, 60_000);
});
