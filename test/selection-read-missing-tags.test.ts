// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, loadChartFromSelection } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A SELECTED SHAPE THE HOST GIVES NO TAGS FOR NAMED NO CAUSE.
 *
 * `faults.tagsUndefinedOn` is a shape whose `tags` is undefined. Explode and Edit selected chart read the selection
 * through `chartTagsOf`, which threw the engine's own TypeError ("Cannot read properties of undefined (reading
 * 'getItemOrNullObject')") to the pane. The read now says what happened and what to do.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.tagsUndefinedOn = 0;
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "P", width: 480, height: 300 };

describe("reading the selected chart when the host gives no tags", () => {
  it("fails in words, not with a TypeError", async () => {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide], [], slide);
    const t = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    ctx.presentation.setSelectedSlides(["s1"]);
    slide.setSelectedShapes([t!.shapeId]);
    faults.tagsUndefinedOn = 1;
    const err = await loadChartFromSelection().then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.tagsUndefinedOn = 0;
    expect(err).toBeInstanceOf(Error);
    expect(err).not.toBeInstanceOf(TypeError);
    expect((err as Error).message).toMatch(/^Could not read the selected chart's settings/);
    expect((err as Error).message).not.toContain("getItemOrNullObject");
    // And the next read, with the host answering, is the chart again.
    expect((await loadChartFromSelection())?.target.shapeId).toBe(t!.shapeId);
  });
});
