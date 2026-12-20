// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A redraw that fails after it deleted the chart must say which of the OLD chart's shapes stay on the slide, on every
 * way out: the picture fallback that replaced the chart (the pane's note), and the wreckage of a grouped chart that had
 * loose shapes the group never held.
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

const live = (s: FakeShape) => !s.deleted;

/** An ungrouped chart with no list of parts (its anchor is all an Update can delete), found through the pane's own listing. */
async function ungroupedChartWithoutAList() {
  const slides = [makeSlide("s1")];
  installHost(slides);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  faults.refuseGroups = 0;
  slides[0].created.push(makeShape("geometric", "rect", { left: 600, top: 400, width: 50, height: 50 }) as never);
  await bootPane();
  for (const sh of slides[0].created as FakeShape[]) sh.tagStore?.delete("POWERCHART_PARTS");
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(JSON.stringify(cfg));
  next.title = "B";
  next.width = (cfg.width ?? 480) - 20;
  return { slides, target: found.target, next };
}

describe("a failed redraw says which of the old chart's shapes stay", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    faults.readsMissing = 0;
    faults.refuseShapeAdds = false;
    faults.refuseShapeAddsTimes = 0;
  });

  for (const times of [1, 3])
    it(`the picture that replaces a stalled redraw is not said to have cleared the slide (stalls: ${times})`, async () => {
      const { slides, target, next } = await ungroupedChartWithoutAList();
      const old = new Set(slides[0].created.filter(live).map((s) => s.id));
      const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
      faults.refuseShapeAddsTimes = times;
      await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
      await sleep(50);
      const stillThere = slides[0].created.filter((s) => live(s) && old.has(s.id)).length;
      expect(stillThere, "precondition: the old shapes are under the picture").toBeGreaterThan(10);
      expect($("host-note").textContent ?? "").toMatch(/other 23 shapes/);
    }, 60000);

  it("a grouped chart's loose shapes are on the wreckage of a redraw that failed after the delete", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const R = await import("../src/render/powerpoint");
    const cfg = { ...sampleConfig("clustered"), title: "P", width: 480, height: 300 };
    faults.readsMissing = 3;
    const first = await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    faults.readsMissing = 0;
    expect(first?.looseShapes, "precondition").toBe(3);
    const next = { ...sampleConfig("stacked"), title: "Q", width: 480, height: 300 };
    faults.refuseShapeAdds = true;
    let thrown: unknown;
    await R.updateChartInSlide(buildChart(next), first!, { tagData: JSON.stringify(next) }).catch(
      (e: unknown) => (thrown = e),
    );
    faults.refuseShapeAdds = false;
    const loose = slide.created.filter((x) => !x.deleted && x.type !== "group").length;
    expect(loose, "precondition: the loose shapes are still on the slide").toBeGreaterThanOrEqual(3);
    expect(R.wreckageOf(thrown)?.leftBehind).toBe(3);
    const { sayChartRemoved } = await import("../src/taskpane/failed-draw");
    sayChartRemoved(thrown, R.wreckageOf(thrown));
    expect((thrown as Error).message).toMatch(/other 3 shapes/);
  }, 60000);
});
