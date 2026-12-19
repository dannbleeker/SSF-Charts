// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A FAILED DRAW ON A SLIDE THAT LISTS NOTHING SAID NOTHING ABOUT THE SHAPES IT LEFT.
 *
 * The sweep of a failed draw diffs the slide's listing against the one taken before the draw. A host that lists
 * the slide as empty both times (`slideReadsEmpty`) gives a diff of nothing, so ten committed shapes the host
 * would not name (`refuseShapeIdLoads`) were left and the error was the host's bare "InvalidParam passed to
 * GetItem(id)". A listing that shows less than the draw committed cannot clear the rest: they are counted as
 * "up to N", the number of shapes in committed batches whose ids never came back, and none is deleted.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  faults.slideReadsEmpty = null;
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "A", width: 480, height: 300 };
const live = (s: { deleted?: boolean; type?: string }) => !s.deleted && s.type !== "group";

describe("a failed insert on a slide whose listing reads empty", () => {
  it("says up to N shapes remain, N being what committed batches queued", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    faults.slideReadsEmpty = "now";
    const err = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    }).then(
      () => undefined,
      (e: unknown) => e as Error,
    );
    faults.refuseShapeIdLoads = 0;
    faults.slideReadsEmpty = null;
    const left = slide.created.filter(live).length;
    expect(err, "the draw was meant to fail").toBeTruthy();
    expect(left, "the fault was meant to commit shapes the host will not name").toBeGreaterThan(0);
    expect(err!.message).toContain(`Up to ${left} shapes from the failed draw remain on the slide`);
    expect(slide.created.filter(live).length, "nothing is deleted on a count alone").toBe(left);
  });

  it("a slide that lists normally is unchanged: the committed shapes are named and swept", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    const err = await insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    }).then(
      () => undefined,
      (e: unknown) => e as Error,
    );
    faults.refuseShapeIdLoads = 0;
    expect(err).toBeTruthy();
    expect(slide.created.filter(live).length).toBe(0);
    expect(err!.message).not.toContain("Up to");
  });
});
