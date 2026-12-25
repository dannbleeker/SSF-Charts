// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A redraw that deletes the old chart must say which of the OLD chart's shapes stay on the slide, on every way out: the chart an
 * Update leaves when the delete took only its anchor, and the loose shapes a grouped chart had that its group never held.
 *
 * The new chart is drawn beside the old one and the old one is deleted last, so a redraw that FAILS deletes nothing: every old shape is
 * still on the slide, no picture replaces it, and the note says nothing was changed (no count of "other shapes", which would be false).
 * What stays is said by the redraw that finishes, once the delete has taken the anchor (or the group) and not the rest.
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
    it(`a redraw whose draw is refused ${times} time(s) leaves every old shape and replaces nothing (stalls: ${times})`, async () => {
      const { slides, target, next } = await ungroupedChartWithoutAList();
      const old = new Set(slides[0].created.filter(live).map((s) => s.id));
      const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
      faults.refuseShapeAddsTimes = times;
      await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
      await sleep(50);
      const stillThere = slides[0].created.filter((s) => live(s) && old.has(s.id)).length;
      expect(stillThere, "every old shape is still on the slide").toBe(old.size);
      expect(slides[0].created.filter(live).length, "and nothing, no picture, was put beside them").toBeLessThanOrEqual(
        old.size + 10,
      );
      const said = $("host-note").textContent ?? "";
      expect(said).toMatch(/Nothing was changed: the chart on the slide is as it was\./);
      expect(said, "nothing was deleted, so no old shape is said to be left behind").not.toMatch(
        /\d+ other old shapes/,
      );
    }, 60000);

  it("an ungrouped chart with no list: the redraw that finishes says how many of the old chart's other shapes stay", async () => {
    const { slides, target, next } = await ungroupedChartWithoutAList();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide(next, target, { width: 480, height: 300 });
    await sleep(50);
    expect($("host-note").textContent ?? "").toMatch(/23 other old shapes/);
    expect(slides[0].created.filter(live).length, "they are still on the slide").toBeGreaterThan(23);
  }, 60000);

  it("a grouped chart's loose shapes stay on the slide when its group is deleted, and are said", async () => {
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
    // A redraw that fails touches none of it: the group and its three loose shapes are all still there, and nothing is wreckage.
    const before = slide.created.filter((x) => !x.deleted).length;
    faults.refuseShapeAdds = true;
    let thrown: unknown;
    await R.updateChartInSlide(buildChart(next), first!, { tagData: JSON.stringify(next) }).catch(
      (e: unknown) => (thrown = e),
    );
    faults.refuseShapeAdds = false;
    expect(R.wreckageOf(thrown), "nothing was deleted, so nothing is wreckage").toBeUndefined();
    expect(slide.created.filter((x) => !x.deleted).length).toBe(before);
    // The redraw that finishes deletes the group; its three loose shapes are not the group's, and stay, and are said.
    const done = await R.updateChartInSlide(buildChart(next), first!, { tagData: JSON.stringify(next) });
    const loose = slide.created.filter((x) => !x.deleted && x.type !== "group").length;
    expect(loose, "the old loose shapes are still on the slide").toBeGreaterThanOrEqual(3);
    const { shapesLeftSentences } = await import("../src/taskpane/failed-draw");
    expect(shapesLeftSentences(done!).join(" ")).toMatch(/3 other old shapes/);
  }, 60000);
});
