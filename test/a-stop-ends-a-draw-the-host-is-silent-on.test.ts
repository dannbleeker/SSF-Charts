// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, isStopped, requestStop, resetStop, updateChartInSlide } from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setStopGraceForTest } from "../src/render/host-timing";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/** Stop pressed while PowerPoint says nothing about a batch of shapes ends the draw after the grace, not the batch's budget. */
afterEach(() => {
  faults.hostCrashesInDraw = false;
  faults.strictShapeReads = false;
  _setBatchTimeoutForTest(45_000);
  _setStopGraceForTest(10_000);
  resetStop();
  vi.unstubAllGlobals();
});

describe("a Stop during a draw the host is silent on", () => {
  it("ends it soon", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const cfg = sampleConfig("stacked");
    faults.hostCrashesInDraw = "kept";
    _setBatchTimeoutForTest(20_000);
    _setStopGraceForTest(60);
    const stopper = setTimeout(requestStop, 100);
    const started = Date.now();
    let thrown: unknown;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" }).catch((e) => {
      thrown = e;
    });
    clearTimeout(stopper);
    expect(isStopped(thrown), "the Stop did not end the draw").toBe(true);
    expect(Date.now() - started, "the Stop waited for the batch's deadline").toBeLessThan(8_000);
  }, 40_000);

  it("takes away the shapes of a redraw it stopped on", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, () => true);
    const cfg = sampleConfig("stacked");
    const target = (await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" }))!;
    const live = () => slide.created.filter((x) => !x.deleted).length;
    const before = live();
    const next = { ...cfg, kind: "clustered" as const };
    faults.landsUnansweredNextDrawBatch = true;
    // A shape of a batch that was never answered has told nobody its id.
    faults.strictShapeReads = true;
    _setBatchTimeoutForTest(20_000);
    _setStopGraceForTest(60);
    const stopper = setTimeout(requestStop, 2_000);
    await expect(updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) })).rejects.toThrow();
    clearTimeout(stopper);
    expect(live()).toBe(before);
  }, 40_000);
});
