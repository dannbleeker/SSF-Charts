// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, isStopped, requestStop, resetStop } from "../src/render/powerpoint";
import { _setBatchTimeoutForTest, _setStopGraceForTest } from "../src/render/host-timing";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/** Stop pressed while PowerPoint says nothing about a batch of shapes ends the draw after the grace, not the batch's budget. */
afterEach(() => {
  faults.hostCrashesInDraw = false;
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
});
