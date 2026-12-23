// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  untouchedOf,
  updateChartInSlide,
  wreckageOf,
} from "../src/render/powerpoint";
import { sweepWreckage } from "../src/taskpane/failed-draw";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";

/**
 * A DRAW THE HOST FAILS AFTER COMMITTING SHAPES IT WILL NOT NAME LEFT THEM ON THE SLIDE, SILENTLY.
 *
 * With `faults.refuseShapeIdLoads = 1` the host answers `InvalidParam passed to GetItem(id)` (5010)
 * to the first batch's id read. The batch's ten shapes are on the slide and the draw has no id for any
 * of them, so the sweep of a failed Insert (`if (!ids.length) return`) returned at once: ten loose
 * shapes and an error that said nothing about them. An Update, which had already deleted the old chart,
 * reported `strayIds: []` for a slide holding ten, and the pane said "removed and not redrawn" over them.
 *
 * The sweep now names the shapes the draw added by the slide's own listing against what it held before
 * the draw, and says so when it still cannot.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  failSyncsOn.clear();
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
const live = (slide: ReturnType<typeof makeSlide>) => slide.created.filter((s) => !s.deleted);
const message = (err: unknown) => (err as Error).message;

describe("a failed draw whose shapes the host will not name", () => {
  it("Insert takes the committed shapes back by the slide's own listing", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    const err = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    expect(err, "the draw was meant to fail").toBeTruthy();
    expect(live(slide).length, "a failed Insert left the first batch's shapes on the slide").toBe(0);
  });

  it("Insert never sweeps a shape the slide held before the draw", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const keep = await insertSceneIntoSlide(buildChart({ ...cfg, title: "kept" }), {
      tagData: "{}",
      left: 400,
      top: 300,
    });
    const before = live(slide).length;
    faults.refuseShapeIdLoads = 1;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).catch(
      () => undefined,
    );
    faults.refuseShapeIdLoads = 0;
    expect(keep).toBeTruthy();
    expect(live(slide).length, "the earlier chart's shapes are all still there, and nothing of the failed one").toBe(
      before,
    );
  });

  it("Insert says how many shapes remain when it could not tell which they were", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    // The listing taken before the draw is the first sync of the run: refuse it, and the sweep has
    // neither a baseline nor an id to go by.
    failSyncsOn.add(trips.syncs + 1);
    const err = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    failSyncsOn.clear();
    expect(live(slide).length, "the first batch is still on the slide in this scenario").toBeGreaterThan(0);
    expect(message(err), "shapes remain and the error says nothing").toMatch(
      /\d+ shapes? from the failed draw remains? on the slide/,
    );
  });

  // CHANGED (draw first, delete after): an Update draws the new chart BESIDE the old one and removes the old one last, so a draw whose
  // shapes the host will not name no longer destroys anything. The failed draw's shapes are found by the slide's own listing and swept
  // by the renderer itself, the old chart is still there whole, and the error says it is untouched instead of carrying wreckage.
  it("Update's failed redraw sweeps the shapes the host will not name and leaves the old chart whole", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const found = (await listChartsInDeck()).charts[0];
    const before = live(slide).map((s) => s.id);
    const c2: ChartConfig = { ...cfg, title: "t1", width: 600 };
    faults.refuseShapeIdLoads = 1;
    const err = await updateChartInSlide(buildChart(c2), found.target, { tagData: JSON.stringify(c2) }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    expect(err, "the redraw was meant to fail").toBeTruthy();
    expect(wreckageOf(err), "nothing was deleted, so there is no wreckage").toBeUndefined();
    expect(untouchedOf(err), "the error does not say the chart is untouched").toBeTruthy();
    expect(
      live(slide).map((s) => s.id),
      "the slide holds exactly the old chart: none of the failed redraw is left, none of the old chart is gone",
    ).toEqual(before);
    expect(live(slide).some((s) => s.tagStore.has(CHART_TAG))).toBe(true);
  });

  it("the pane's sweep removes what the wreckage names and says what it could not name", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const strayIds = live(slide).map((s) => s.id);
    expect(strayIds.length, "set-up: nothing on the slide").toBeGreaterThan(0);
    const err = new Error("stalled");
    await sweepWreckage(err, { slideId: "s1", at: { left: 0, top: 0 }, strayIds });
    expect(live(slide).length, "the pane's sweep left the wreckage on the slide").toBe(0);
    const stub = new Error("host refused");
    await sweepWreckage(stub, { slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], unidentified: 7 });
    expect(stub.message).toMatch(/Up to 7 shapes from the failed draw remain on the slide/);
  });
});
