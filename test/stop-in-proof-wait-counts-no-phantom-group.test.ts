// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  isStopped,
  listChartsInDeck,
  requestStop,
  resetStop,
  untouchedOf,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { settleTiming } from "../src/render/draw-first";
import { faults, installHost, makeSlide, resetDrawBatchCount, type FakeShape } from "./helpers/office-host";

/**
 * A STOP DURING THE PROOF WAIT OVER A GROUP THAT NEVER LANDED SAID "Up to 1 shape ... may remain" OVER A CLEAN SLIDE.
 *
 * The grouping sync was answered and the group is not on the slide (`faults.loseDrawBatches` on the group's batch). The redraw hands the
 * sweep the group's id up front, so a Stop while the proof waits for it counted a shape nothing on the slide ever held. A group is
 * handed to the sweep once a read listed it, or when no read could say; a whole listing without it takes it back.
 */
const GROUP_BATCH = 6;
beforeEach(() => {
  _setBatchTimeoutForTest(60);
  _setReadbackTimeoutForTest(60);
  settleTiming.pauses = [0, 400, 400, 400];
  faults.groupHidesChildren = true;
});
afterEach(() => {
  faults.loseDrawBatches = [];
  faults.groupHidesChildren = false;
  resetStop();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
  settleTiming.pauses = [0, 500, 1000, 2000, 3000, 4000];
  vi.resetModules();
});

const live = (slide: { created: FakeShape[] }) => slide.created.filter((s) => !s.deleted);

describe("a Stop while the proof waits for a group that never landed", () => {
  it("counts nothing that may remain, and leaves the old chart as it was", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 40 });
    const target = (await listChartsInDeck()).charts[0].target;
    const next = { ...cfg, title: `${cfg.title ?? "T"}!`, width: (cfg.width ?? 480) - 40 };
    const before = live(slides[0]).length;
    const old = live(slides[0]).filter((s) => s.tagStore.has(CHART_TAG));
    resetDrawBatchCount();
    faults.loseDrawBatches = [GROUP_BATCH];
    setTimeout(() => requestStop(), 150);
    const err: any = await updateChartsInSlides([
      { scene: buildChart(next), target, opts: { tagData: JSON.stringify(next) } },
    ]).catch((e) => e);
    expect(isStopped(err)).toBe(true);
    expect(live(slides[0]).length, "the slide holds something besides the old chart").toBe(before);
    expect(live(slides[0]).filter((s) => s.tagStore.has(CHART_TAG))).toEqual(old);
    expect(untouchedOf(err)?.mayRemain, "a shape nothing on the slide holds is counted as remaining").toBe(0);
  }, 60000);
});
